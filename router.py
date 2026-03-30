from fastapi import (
    UploadFile,
    File,
    HTTPException,
    APIRouter,
    WebSocket,
    WebSocketDisconnect,
    UploadFile,
    Form
)
from fastapi.responses import FileResponse, HTMLResponse
import uuid
import os
import logging
from docx import Document
from sqs_queue.sqs_producer import SQSProducer
from utils.db_manager import db_manager
from utils.ws_manager import ws_manager
from services.translate_doc import translator, convert_docx_to_html
from pathlib import Path
from services.generate_qrd import PILToQRDConverter

from typing import Dict, List, Tuple
import shutil

import requests
from fastapi.responses import StreamingResponse
from io import BytesIO

import boto3
from botocore.exceptions import ClientError
from dotenv import load_dotenv

load_dotenv()

AWS_REGION = os.getenv('AWS_REGION')
S3_BUCKET_NAME = os.getenv('S3_BUCKET_NAME')

# Create directory for temporary files
TEMP_DIR = Path("temp_uploads")
TEMP_DIR.mkdir(exist_ok=True)

logging.basicConfig(
    level=logging.INFO, format="%(asctime)s - %(name)s - %(levelname)s - %(message)s"
)
logger = logging.getLogger(__name__)

router = APIRouter()

UPLOAD_DIR = "uploads"
OUTPUT_DIR = "converted"
BATCH_MAX_CHARS = 15000

# Ensure directories exist
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

from utils.shared_state import processing_info

producer = SQSProducer()

s3_client = boto3.client('s3', region_name=AWS_REGION, endpoint_url=os.getenv("AWS_ENDPOINT_URL"))


@router.post("/upload")
async def upload_document(file: UploadFile = File(...), user_name: str = Form(None)):
    """
    Upload document to S3 and queue processing task.
    """
    processing_id = str(uuid.uuid4())
    print("processing_id  == " + processing_id)
    try:
        # Reset file pointer to beginning
        await file.seek(0)

        # Upload file and queue message
        result = producer.upload_and_queue(
            file_obj=file.file,
            task_type="process_document",
            additional_data={
                "original_filename": file.filename,
                "content_type": file.content_type,
                "processing_id": processing_id
            },
            use_presigned_url=True,  # Consumer will use presigned URL
            url_expiration=28800,  # 8 hours expiration
        )

        try:
            db_manager.create_job(
                processing_id=processing_id,
                original_filename=file.filename,
                s3_bucket=os.getenv("S3_BUCKET_NAME"),
                s3_input_key=result["s3_info"]["s3_key"],
                user_id=user_name,
                sqs_message_id=result["message_id"],
            )
        except Exception as db_err:
            logger.warning(f"DB job creation failed (non-fatal): {db_err}")

        return {
            "status": "success",
            "message": "Document submitted for processing",
            "message_id": result["message_id"],
            "s3_key": result["s3_info"]["s3_key"],
            "s3_url": result["s3_info"]["s3_url"],
            "processing_id": processing_id,
            "websocket_url": f"/ws/{processing_id}",
        }

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

    finally:
        await file.close()


@router.get("/status/{processing_id}")
async def check_status(processing_id: str):
    status = db_manager.get_job_status(processing_id)
    if not status:
        raise HTTPException(status_code=404, detail="Job not found")
    return status


@router.websocket("/ws/{processing_id}")
async def websocket_endpoint(websocket: WebSocket, processing_id: str):
    """
    WebSocket endpoint for real-time progress updates.

    Usage:
        const ws = new WebSocket('ws://localhost:8000/ws/{processing_id}');
    """
    # Get client info
    client_info = {
        "client_ip": websocket.client.host if websocket.client else None,
        "headers": dict(websocket.headers) if websocket.headers else {},
    }

    await ws_manager.connect(websocket, processing_id, client_info)

    try:
        # Check if job exists
        job_status = db_manager.get_job_status(processing_id)

        if job_status:
            # Send current status immediately
            await ws_manager.send_to_connection(
                websocket,
                {
                    "type": "status_update",
                    "processing_id": processing_id,
                    "status": job_status["status"],
                    "progress": job_status["progress"],
                    "message": job_status["message"]
                    or f"Current status: {job_status['status']}",
                    "current_step": job_status.get("current_step"),
                },
            )
        else:
            # Job not in DB (DB may be disabled) - send a connected acknowledgement
            # and wait for SQS consumer to send progress updates
            await ws_manager.send_to_connection(
                websocket,
                {
                    "type": "connected",
                    "processing_id": processing_id,
                    "message": "Connected. Waiting for processing to start...",
                },
            )

        # Keep connection alive and handle incoming messages
        while True:
            data = await websocket.receive_text()
            logger.debug(f"Received from client {processing_id}: {data}")

            # Handle client messages
            if data == "ping":
                await websocket.send_json({"type": "pong"})

            elif data == "status":
                # Send current status on demand
                job_status = db_manager.get_job_status(processing_id)
                if job_status:
                    await websocket.send_json({"type": "status_response", **job_status})

            elif data == "disconnect":
                break

    except WebSocketDisconnect:
        logger.info(f"Client {processing_id} disconnected normally")

    except Exception as e:
        logger.error(f"WebSocket error for {processing_id}: {e}", exc_info=True)

    finally:
        await ws_manager.disconnect(websocket, processing_id)


@router.post("/translate")
async def translate_document_endpoint(
    file: UploadFile = File(...), 
    languages: str = Form(...)  # Receive as JSON string from frontend
):
    """Translate uploaded DOCX file to multiple languages and return list of translated files"""

    # Validate file type
    if not file.filename.endswith(".docx"):
        raise HTTPException(status_code=400, detail="Only DOCX files are supported")

    # Generate unique filenames
    unique_id = str(uuid.uuid4())[:8]
    input_filename = f"{unique_id}_input.docx"
    input_path = TEMP_DIR / input_filename

    try:
        # Save uploaded file
        with open(input_path, "wb") as f:
            content = await file.read()
            f.write(content)
        
        # Parse languages from JSON string to list
        import json
        try:
            language_list = json.loads(languages)
            if not isinstance(language_list, list):
                language_list = [languages]  # Fallback to single language
        except json.JSONDecodeError:
            # If not JSON, treat as comma-separated string
            language_list = [lang.strip() for lang in languages.split(',')]
        
        output_files = []

        # Translate to each selected language
        for lang in language_list:
            # Create output filename with language prefix
            output_filename = f"{lang.replace(' ', '_')}_{unique_id}_translated.docx"
            output_path = TEMP_DIR / output_filename

            print(f"Translating to {lang}: {output_path}")
            
            # Perform translation
            translator.translate_document(
                input_path=str(input_path),
                output_path=str(output_path),
                target_language=lang,  # Use individual language, not the whole list
            )

            output_files.append({
                "language": lang,
                "filename": output_filename,
                "download_url": f"/download/{output_filename}"
            })

        # Return success response with all translated files
        return {
            "status": "success",
            "data": output_files,
            "metadata": {
                "source_file": file.filename,
                "total_languages": len(language_list),
                "languages": language_list
            }
        }

    except Exception as e:
        print(f"Translation error: {str(e)}")
        raise HTTPException(status_code=500, detail=f"Translation failed: {str(e)}")
    finally:
        # Clean up input file
        if input_path.exists():
            input_path.unlink()


@router.get("/download/{filename}")
async def download_file(filename: str):
    """Download the translated DOCX file"""
    file_path = TEMP_DIR / filename

    if not file_path.exists():
        raise HTTPException(status_code=404, detail="File not found")

    return FileResponse(
        path=file_path,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=f"translated_{filename}",
        headers={"Content-Disposition": f"attachment; filename=translated_{filename}"},
    )

@router.post("/generate_qrd")
async def generate_qrd(file: UploadFile = File(...)):
    # Validate file type
    if not file.filename.endswith(".pdf"):
        raise HTTPException(status_code=400, detail="Only DOCX files are supported")

    # Generate unique filenames
    unique_id = str(uuid.uuid4())[:8]
    input_filename = f"{unique_id}_input.pdf"
    output_filename = f"{unique_id}_translated.docx"

    input_path = TEMP_DIR / input_filename
    output_path = TEMP_DIR / output_filename

    with open(input_path, "wb") as f:
            content = await file.read()
            f.write(content)

    converter = PILToQRDConverter(
        pil_pdf_path=input_path,
    )
    
    # Convert and generate QRD DOCX
    result = converter.convert(
        output_docx_path=output_path
    )

    return result

def generate_presigned_url(bucket_name: str, object_key: str, expiration=3600):
    try:
        response = s3_client.generate_presigned_url(
            'get_object',
            Params={'Bucket': bucket_name, 'Key': object_key},
            ExpiresIn=expiration
        )
    except ClientError as e:
        print(e)
        return None
    return response


@router.get("/download_from_s3/{object_key:path}")
async def download_file_from_s3(object_key: str):
    presigned_url = generate_presigned_url(S3_BUCKET_NAME, object_key)
    if not presigned_url:
        raise HTTPException(status_code=404, detail="File not found or cannot generate URL")

    # Download file content via the presigned URL
    try:
        response = requests.get(presigned_url, stream=True)
        response.raise_for_status()
    except requests.RequestException as e:
        raise HTTPException(status_code=500, detail=f"Error fetching file: {str(e)}")

    file_stream = BytesIO()
    for chunk in response.iter_content(chunk_size=1024 * 1024):
        file_stream.write(chunk)
    file_stream.seek(0)

    # You may set filename in headers if known or parse from object_key
    filename = object_key.split('/')[-1]

    return StreamingResponse(
        file_stream,
        media_type="application/octet-stream",
        headers={"Content-Disposition": f"attachment; filename={filename}"}
    )

