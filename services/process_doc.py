import os
from openai import AzureOpenAI
from docx import Document
from docx.shared import RGBColor
from docx.enum.text import WD_COLOR_INDEX
import json
import html
import mammoth
from bs4 import BeautifulSoup
import re
from concurrent.futures import ThreadPoolExecutor

import boto3
import json
import logging
import shutil
from pathlib import Path
from typing import Dict, List, Tuple
from botocore.exceptions import ClientError
from utils.logging_service import log_batch_corrections, reset_log
from utils.db_manager import JobStatus
from dotenv import load_dotenv
from services.docx_processor import sanitize_docx_images

load_dotenv()

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

from utils.shared_state import processing_info


BATCH_MAX_CHARS = 15000

SYSTEM_PROMPT = """
You are a precise grammar and formatting corrector.

INPUT: You will receive a JSON object with an array "items". Each item has:
- "id": a unique id for the paragraph scope.
- "text": the exact paragraph text extracted from a DOCX.

TASK:
1) For each item, if NO correction is needed, OMIT it from the result.
2) If corrections are needed, return for that item a list of minimal replacements.
   Each replacement MUST have:
   - "old": a substring that appears VERBATIM in "text".
   - "new": the corrected substring.
   - Replace ALL occurrences of "old" in that item's text.
3) DO NOT rewrite the entire paragraph—return only pairs needed.
4) DO NOT include explanatory text, labels, or examples in output.

STRICT OUTPUT: Respond ONLY with a JSON object:
{
  "corrections": [
    { "id": "id1", "replacements": [ { "old": "...", "new": "..." }, ... ] },
    ...
  ]
}
If no corrections for any item, return: { "corrections": [] }
"""

from urllib.parse import urlparse as _urlparse


# ── Universal format → DOCX converter ──────────────────────────────────────

def convert_to_docx(src_path: str, dst_path: str, ext: str) -> None:
    """Convert any supported format to DOCX at dst_path."""
    from docx import Document as _Document
    from docx.shared import Pt

    ext = ext.lower()

    if ext == ".pdf":
        from pdf2docx import Converter as _PdfConverter
        cv = _PdfConverter(src_path)
        cv.convert(dst_path, start=0, end=None)
        cv.close()
        return

    # For all text-extractable formats, build a plain DOCX
    doc = _Document()

    if ext in (".txt", ".md"):
        with open(src_path, "r", encoding="utf-8", errors="replace") as f:
            text = f.read()
        for line in text.splitlines():
            doc.add_paragraph(line)

    elif ext == ".rtf":
        try:
            from striprtf.striprtf import rtf_to_text
            with open(src_path, "r", encoding="utf-8", errors="replace") as f:
                rtf_content = f.read()
            text = rtf_to_text(rtf_content)
        except ImportError:
            # Fallback: strip RTF tags with regex
            with open(src_path, "r", encoding="utf-8", errors="replace") as f:
                rtf_content = f.read()
            text = re.sub(r'\\[a-z]+\d* ?', ' ', rtf_content)
            text = re.sub(r'[{}]', '', text)
        for line in text.splitlines():
            if line.strip():
                doc.add_paragraph(line)

    elif ext in (".html", ".htm"):
        from bs4 import BeautifulSoup as _BS
        with open(src_path, "r", encoding="utf-8", errors="replace") as f:
            soup = _BS(f.read(), "html.parser")
        for elem in soup.find_all(["h1", "h2", "h3", "h4", "p", "li"]):
            text = elem.get_text(strip=True)
            if text:
                para = doc.add_paragraph(text)
                if elem.name in ("h1", "h2", "h3"):
                    para.runs[0].bold = True

    elif ext == ".odt":
        try:
            from odf.opendocument import load as _odf_load
            from odf.text import P as _OdfP
            odt_doc = _odf_load(src_path)
            for elem in odt_doc.body.getElementsByType(_OdfP):
                text = "".join(n.data for n in elem.childNodes if hasattr(n, "data"))
                if text.strip():
                    doc.add_paragraph(text)
        except ImportError:
            raise RuntimeError("odfpy not installed. Run: pip install odfpy")

    elif ext == ".pptx":
        from pptx import Presentation as _Prs
        prs = _Prs(src_path)
        for slide_num, slide in enumerate(prs.slides, 1):
            doc.add_paragraph(f"--- Slide {slide_num} ---").runs[0].__setattr__("bold", True)
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for paragraph in shape.text_frame.paragraphs:
                        text = paragraph.text.strip()
                        if text:
                            doc.add_paragraph(text)

    elif ext == ".xlsx":
        try:
            import openpyxl as _xl
            wb = _xl.load_workbook(src_path, read_only=True, data_only=True)
            for sheet in wb.worksheets:
                doc.add_paragraph(f"--- Sheet: {sheet.title} ---").runs[0].__setattr__("bold", True)
                for row in sheet.iter_rows(values_only=True):
                    row_text = "\t".join(str(c) if c is not None else "" for c in row)
                    if row_text.strip():
                        doc.add_paragraph(row_text)
        except ImportError:
            raise RuntimeError("openpyxl not installed. Run: pip install openpyxl")

    elif ext == ".doc":
        # .doc (old Word binary) — try antiword/textract fallback
        try:
            import subprocess
            result = subprocess.run(
                ["antiword", src_path], capture_output=True, text=True, timeout=30
            )
            text = result.stdout if result.returncode == 0 else ""
        except Exception:
            text = ""
        if not text:
            try:
                import textract
                text = textract.process(src_path).decode("utf-8", errors="replace")
            except Exception:
                raise RuntimeError(
                    "Cannot read .doc file. Install antiword or textract, "
                    "or convert to .docx first."
                )
        for line in text.splitlines():
            if line.strip():
                doc.add_paragraph(line)

    else:
        raise ValueError(f"No converter available for extension: {ext}")

    doc.save(dst_path)

def _extract_base_url(raw: str) -> str:
    """Extract base URL (scheme+host) from a possibly full endpoint URL."""
    if not raw:
        return raw
    p = _urlparse(raw)
    return f"{p.scheme}://{p.netloc}" if p.netloc else raw

# ── AI Client setup: try GPT5 endpoint first, fall back to main OPEN_AI endpoint ──

GPT5_OPEN_AI_KEY     = os.getenv("GPT5_OPEN_AI_KEY", "")
GPT5_OPEN_AI_VERSION = os.getenv("GPT5_OPEN_AI_VERSION", "2025-01-01-preview")
GPT5_OPEN_AI_MODEL   = os.getenv("GPT5_OPEN_AI_MODEL", "docai-gpt-5")
GPT5_OPEN_AI_ENDPOINT = _extract_base_url(os.getenv("GPT5_OPEN_AI_ENDPOINT", ""))

OPEN_AI_KEY      = os.getenv("OPEN_AI_KEY", "")
OPEN_AI_VERSION  = os.getenv("OPEN_AI_VERSION", "2023-07-01-preview")
OPEN_AI_MODEL    = os.getenv("OPEN_AI_MODEL", "GPT4o")
OPEN_AI_ENDPOINT = _extract_base_url(os.getenv("OPEN_AI_ENDPOINT", ""))

# Build both clients (one may fail at init if credentials are empty)
_clients: list = []   # each entry: (AzureOpenAI instance, model_name, label)

if GPT5_OPEN_AI_KEY and GPT5_OPEN_AI_ENDPOINT:
    try:
        _c1 = AzureOpenAI(
            api_version=GPT5_OPEN_AI_VERSION,
            azure_endpoint=GPT5_OPEN_AI_ENDPOINT,
            api_key=GPT5_OPEN_AI_KEY,
        )
        _clients.append((_c1, GPT5_OPEN_AI_MODEL, f"GPT5@{GPT5_OPEN_AI_ENDPOINT}"))
        logger.info(f"[AI] Client 1 ready: {GPT5_OPEN_AI_ENDPOINT} model={GPT5_OPEN_AI_MODEL}")
    except Exception as _e:
        logger.warning(f"[AI] Client 1 init failed: {_e}")

if OPEN_AI_KEY and OPEN_AI_ENDPOINT:
    try:
        _c2 = AzureOpenAI(
            api_version=OPEN_AI_VERSION,
            azure_endpoint=OPEN_AI_ENDPOINT,
            api_key=OPEN_AI_KEY,
        )
        _clients.append((_c2, OPEN_AI_MODEL, f"OPEN_AI@{OPEN_AI_ENDPOINT}"))
        logger.info(f"[AI] Client 2 ready: {OPEN_AI_ENDPOINT} model={OPEN_AI_MODEL}")
    except Exception as _e:
        logger.warning(f"[AI] Client 2 init failed: {_e}")

if not _clients:
    logger.error("[AI] WARNING: No AI clients configured — document corrections will be empty!")

# Keep a backward-compat reference for any other code that uses `client`
client = _clients[0][0] if _clients else None


class DocumentProcessor:
    """Optimized document processor for SQS consumer."""

    def __init__(self, s3_bucket, region_name, websocket_manager=None, db_manager=None):
        endpoint_url = os.getenv("AWS_ENDPOINT_URL")
        self.s3_client = boto3.client("s3", region_name=region_name, endpoint_url=endpoint_url)
        self.s3_bucket = s3_bucket
        self.ws_manager = websocket_manager
        self.db_manager = db_manager

        # Setup directories
        self.upload_dir = Path("temp_uploads")
        self.output_dir = Path("converted")
        self.upload_dir.mkdir(exist_ok=True)
        self.output_dir.mkdir(exist_ok=True)

        # In-memory processing info (use Redis/DynamoDB for production)
        # Use global shared processing info
        self.processing_info = processing_info

    def send_progress(self, processing_id: str, status: str, progress: int, 
                     message: str, data: dict = None):
        """
        Send progress update via WebSocket and database.
        """
        # Update database
        if self.db_manager:
            try:
                self.db_manager.update_job_progress(
                    processing_id=processing_id,
                    status=JobStatus(status),
                    progress=progress,
                    message=message,
                    current_step=data.get('current_step') if data else None
                )
            except Exception as e:
                logger.error(f"Failed to update database: {e}")
        
        # Send WebSocket update
        if self.ws_manager:
            try:
                update = {
                    "type": "progress_update",
                    "processing_id": processing_id,
                    "status": status,
                    "progress": progress,
                    "message": message
                }
                if data:
                    update.update(data)
                
                self.ws_manager.send_progress_sync(processing_id, update)
            except Exception as e:
                logger.error(f"Failed to send WebSocket update: {e}")
    

    def download_from_s3(self, s3_key: str, local_path: str) -> bool:
        """
        Download file from S3 to local path.
        """
        try:
            logger.info(f"Downloading s3://{self.s3_bucket}/{s3_key}")
            self.s3_client.download_file(self.s3_bucket, s3_key, local_path)
            logger.info(f"Downloaded to {local_path}")
            return True
        except ClientError as e:
            logger.error(f"Failed to download from S3: {e}")
            return False

    def upload_to_s3(self, local_path: str, s3_key: str) -> str:
        """
        Upload processed file back to S3 and return URL.
        """
        try:
            self.s3_client.upload_file(local_path, self.s3_bucket, s3_key)
            s3_url = f"https://{self.s3_bucket}.s3.amazonaws.com/{s3_key}"
            logger.info(f"Uploaded to {s3_url}")
            return s3_url
        except ClientError as e:
            logger.error(f"Failed to upload to S3: {e}")
            raise

    def process_docx_from_s3(self, s3_key: str, original_filename: str, processing_id) -> Dict:
        """
        Download DOCX from S3, process it, and upload results back to S3.
        Optimized for SQS consumer processing.
        """
        # Reset corrections log for new document
        reset_log()

        # Determine file extension and set correct temp path
        orig_lower = original_filename.lower()
        _ext = os.path.splitext(orig_lower)[1]  # e.g. ".pdf", ".docx", ".txt"

        SUPPORTED_EXTENSIONS = {
            ".pdf", ".docx", ".doc", ".txt", ".rtf",
            ".html", ".htm", ".md", ".odt", ".pptx", ".xlsx"
        }
        if _ext not in SUPPORTED_EXTENSIONS:
            return {"status": "error", "message": f"Unsupported file type: {_ext}. Supported: {', '.join(sorted(SUPPORTED_EXTENSIONS))}"}

        temp_input_path = self.upload_dir / f"temp_{processing_id}{_ext}"

        self.send_progress(processing_id, "processing", 5, "Downloading file from S3")
        try:
            # Download file from S3
            if not self.download_from_s3(s3_key, str(temp_input_path)):
                self.send_progress(processing_id, "failed", 5, "Failed to download file from S3")
                return {"status": "error", "message": "Failed to download file from S3"}

            # Convert non-DOCX formats to DOCX
            if _ext != ".docx":
                self.send_progress(processing_id, "processing", 8, f"Converting {_ext.upper()} to DOCX")
                docx_path = self.upload_dir / f"temp_{processing_id}.docx"
                try:
                    convert_to_docx(str(temp_input_path), str(docx_path), _ext)
                except Exception as conv_err:
                    return {"status": "error", "message": f"{_ext.upper()} to DOCX conversion failed: {str(conv_err)}"}
                finally:
                    if temp_input_path.exists():
                        temp_input_path.unlink()
                temp_input_path = docx_path
                original_filename = os.path.splitext(original_filename)[0] + ".docx"

            # Load document
            sanitized_docx_path = sanitize_docx_images(str(temp_input_path))
            sanitized_temp_dir = None
            if sanitized_docx_path != str(temp_input_path):
                sanitized_temp_dir = os.path.dirname(sanitized_docx_path)
            
            doc = Document(sanitized_docx_path)

            # Save original file
            original_filename_stored = f"original_{processing_id}_{original_filename}"
            original_path = self.output_dir / original_filename_stored
            shutil.copy2(sanitized_docx_path, original_path)

            # Collect paragraphs - OPTIMIZATION: single pass iteration
            id_to_para = {}
            items = []
            self.send_progress(processing_id, "processing", 10, "Extracting content")
            for para, pid in self.iter_all_paragraphs(doc):
                text = para.text
                if text and text.strip():
                    id_to_para[pid] = para
                    items.append({"id": pid, "text": text})

            logger.info(f"Processing {len(items)} paragraphs for {processing_id}")
            self.send_progress(processing_id, "processing", 15, "Processing it with AI")
            # Process corrections in batches - OPTIMIZATION: parallel processing
            id_to_corrections = self.process_corrections_optimized(items, processing_id)

            # Log to corrections_data.json
            log_entries = []
            for pid, pairs in id_to_corrections.items():
                para_text = next((it["text"] for it in items if it["id"] == pid), "")
                for old, new in pairs:
                    # Smart category inference
                    category = "grammar"
                    
                    # 1. Check for single word changes (potential spelling)
                    if len(old.split()) == 1 and len(new.split()) == 1:
                        # If words are identical ignoring case, it's format (capitalization)
                        if old.lower() == new.lower():
                            category = "format"
                        else:
                            category = "spelling"
                    
                    # 2. Check for Punctuation/Symbol/Format changes
                    # Remove all alphanumeric characters/spaces to see if only punctuation changed
                    import re
                    old_clean = re.sub(r'[\w\s]', '', old)
                    new_clean = re.sub(r'[\w\s]', '', new)
                    
                    # If words are same but punctuation differs
                    if old.replace(' ', '').replace('&', 'and') == new.replace(' ', '').replace('&', 'and'):
                         category = "format"
                    
                    # Specific check for symbols like & -> and
                    if '&' in old and 'and' in new and old.replace('&', 'and') == new:
                        category = "format"
                        
                    # Space changes
                    if old.replace(' ', '') == new.replace(' ', '') and old != new:
                        category = "format"

                    # Explicit punctuation chars
                    if any(char in ':,;' for char in old) or any(char in ':,;' for char in new):
                        # If content matches otherwise
                         if old.replace(':', '').replace(' ', '') == new.replace(':', '').replace(' ', ''):
                             category = "format"

                    char_index = para_text.find(old)
                    log_entries.append({
                        "category": category,
                        "mistake": old,
                        "position": f"{pid} (char:{char_index})",
                        "corrected_text": new,
                        "color": "red" if category in ["grammar", "spelling"] else "blue"
                    })
            if log_entries:
                log_batch_corrections(log_entries)

            self.send_progress(processing_id, "processing", 75, "Regenerating Document")
            # Generate corrections summary
            corrections_summary = self.generate_corrections_summary(
                items, id_to_corrections
            )

            # Apply corrections - OPTIMIZATION: reuse document instead of reloading
            any_changes = bool(id_to_corrections)

            # 1) Clean corrected version
            clean_doc = Document(sanitized_docx_path)
            clean_id_to_para = {
                pid: para for para, pid in self.iter_all_paragraphs(clean_doc)
            }

            for pid, pairs in id_to_corrections.items():
                para = clean_id_to_para.get(pid)
                if para:
                    self.apply_clean_corrections_to_paragraph(para, pairs)

            clean_docx_filename = f"corrected_{processing_id}_{original_filename}"
            clean_docx_path = self.output_dir / clean_docx_filename
            clean_doc.save(str(clean_docx_path))

            # 2) Highlighted version
            for pid, para_data in corrections_summary["corrections_by_paragraph"].items():
                para = id_to_para.get(pid)
                if para:
                    self.apply_highlighted_corrections_to_paragraph(para, para_data["corrections"])

            highlighted_docx_filename = (
                f"highlighted_{processing_id}_{original_filename}"
            )
            highlighted_docx_path = self.output_dir / highlighted_docx_filename
            doc.save(str(highlighted_docx_path))

            # 3) Convert to HTML
            html_filename = f"corrections_{processing_id}_{original_filename.replace('.docx', '.html')}"
            html_path = self.output_dir / html_filename
            conversion_success, conversion_message, basic_html = (
                self.convert_highlighted_docx_to_html(
                    str(highlighted_docx_path),
                    str(html_path),
                    processing_id,
                    original_filename,
                    corrections_summary
                )
            )

            # Upload processed files back to S3
            results_s3_keys = {}
            try:
                # Upload all processed files
                results_s3_keys["original"] = self.upload_to_s3(
                    str(original_path),
                    f"processed/{processing_id}/original_{original_filename}",
                )
                results_s3_keys["corrected"] = self.upload_to_s3(
                    str(clean_docx_path),
                    f"processed/{processing_id}/corrected_{original_filename}",
                )
                results_s3_keys["highlighted"] = self.upload_to_s3(
                    str(highlighted_docx_path),
                    f"processed/{processing_id}/highlighted_{original_filename}",
                )
                if conversion_success:
                    results_s3_keys["html"] = self.upload_to_s3(
                        str(html_path), f"processed/{processing_id}/{html_filename}"
                    )
            except Exception as e:
                logger.error(f"Failed to upload results to S3: {e}")

            # Store processing info in the shared global state
            self.processing_info[processing_id] = {
                "original_filename": original_filename_stored,
                "original_path": str(original_path),
                "clean_docx_filename": clean_docx_filename,
                "clean_docx_path": str(clean_docx_path),
                "highlighted_docx_filename": highlighted_docx_filename,
                "highlighted_docx_path": str(highlighted_docx_path),
                "html_filename": html_filename,
                "html_path": str(html_path),
                "source_filename": original_filename,
                "conversion_success": conversion_success,
                "conversion_message": conversion_message,
                "id_to_corrections": id_to_corrections,
                "s3_keys": results_s3_keys
            }
            self.send_progress(processing_id, "processing", 99, "Finalizing results...")

            return {
                "status": "success",
                "processing_id": processing_id,
                "corrections": corrections_summary,
                "html_results": basic_html,
                "s3_results": results_s3_keys,
                "html_available": conversion_success,
                "message": f"Processed with {corrections_summary['total_corrections']} corrections",
            }

        except Exception as e:
            logger.error(
                f"Error processing document {processing_id}: {e}", exc_info=True
            )
            self.send_progress(processing_id, "failed", 0, f"Error: {str(e)}")
            return {
                "status": "error",
                "processing_id": processing_id,
                "message": str(e),
            }

        finally:
            # Cleanup temporary files - OPTIMIZATION: always cleanup
            self.cleanup_temp_files(temp_input_path, processing_id)
            if 'sanitized_temp_dir' in locals() and sanitized_temp_dir and os.path.exists(sanitized_temp_dir):
                try:
                    shutil.rmtree(sanitized_temp_dir)
                except:
                    pass

    def process_corrections_optimized(self, items: List[Dict], processing_id: str = None) -> Dict:
        """
        Process corrections with optimized batching and concurrent requests.
        """
        id_to_corrections = {}
        batches = list(self.build_batches(items))
        total_batches = len(batches)
        completed_batches = 0
        
        # Parallelize AI requests using ThreadPoolExecutor
        with ThreadPoolExecutor(max_workers=5) as executor:
            # Map batch processing to threads
            future_to_batch = {executor.submit(self.ask_model_for_corrections, batch): batch for batch in batches}
            
            for future in future_to_batch:
                batch = future_to_batch[future]
                try:
                    batch_corrs = future.result()
                    for pid, pairs in batch_corrs.items():
                        para_text = next(
                            (it["text"] for it in batch if it["id"] == pid), ""
                        )
                        clean_pairs = self.sanitize_corrections_for_paragraph(
                            para_text, pairs
                        )
                        if clean_pairs:
                            id_to_corrections[pid] = clean_pairs
                    
                    completed_batches += 1
                    if processing_id:
                        # Calculation: Base (15) + (completed / total) * (Range: 60)
                        # This covers the AI intensive phase from 15% to 75%
                        progress = int(15 + (completed_batches / total_batches) * 60)
                        self.send_progress(processing_id, "processing", progress, "Processing it with AI")
                        
                except Exception as e:
                    logger.error(f"[AI] Batch processing FAILED: {e}", exc_info=True)
                    completed_batches += 1
                    continue
                    
        return id_to_corrections

    def generate_corrections_summary(
        self, items: List[Dict], id_to_corrections: Dict
    ) -> Dict:
        """Generate corrections summary efficiently with IDs and categories."""
        corrections_summary = {
            "total_paragraphs": len(items),
            "corrected_paragraphs": len(id_to_corrections),
            "total_corrections": sum(
                len(pairs) for pairs in id_to_corrections.values()
            ),
            "corrections_by_paragraph": {},
        }

        counter = 0
        for pid, pairs in id_to_corrections.items():
            para_text = next((it["text"] for it in items if it["id"] == pid), "")
            para_corrs = []
            for i, (old, new) in enumerate(pairs):
                category = "grammar"
                
                # Logic mirroring the logging service for consistency
                # 1. Check for single word changes (potential spelling)
                if len(old.split()) == 1 and len(new.split()) == 1:
                    # If words are identical ignoring case, it's format (capitalization)
                    if old.lower() == new.lower():
                        category = "format"
                    else:
                        category = "spelling"
                
                # 2. Check for Punctuation/Symbol/Format changes
                # If words are same but punctuation differs or spacing differs
                if old.replace(' ', '').replace('&', 'and') == new.replace(' ', '').replace('&', 'and'):
                        category = "format"
                
                # Specific check for symbols like & -> and
                if '&' in old and 'and' in new and old.replace('&', 'and') == new:
                    category = "format"
                    
                # Space changes
                if old.replace(' ', '') == new.replace(' ', '') and old != new:
                    category = "format"

                # Explicit punctuation chars
                if any(char in ':,;' for char in old) or any(char in ':,;' for char in new):
                    # If content matches otherwise
                        if old.replace(':', '').replace(' ', '') == new.replace(':', '').replace(' ', ''):
                            category = "format"
                
                para_corrs.append({
                    "id": f"{pid}_{i}",
                    "old": old,
                    "new": new,
                    "category": category
                })
                counter += 1
                
            corrections_summary["corrections_by_paragraph"][pid] = {
                "original_text": para_text,
                "corrections": para_corrs,
            }

        return corrections_summary

    def cleanup_temp_files(self, temp_input_path: Path, processing_id: str):
        """
        Cleanup temporary files to free disk space.
        """
        try:
            if temp_input_path.exists():
                temp_input_path.unlink()

            # Optionally cleanup output files after uploading to S3
            # for file in self.output_dir.glob(f"*{processing_id}*"):
            #    file.unlink()

            logger.info(f"Cleaned up temporary files for {processing_id}")
        except Exception as e:
            logger.error(f"Error cleaning up files: {e}")

    # Placeholder methods - implement these based on your existing code
    def iter_all_paragraphs(self, doc: Document):
        """
        Yield every paragraph in the DOCX, including body, tables, headers, and footers.
        Yields tuples: (para, para_id)
        """
        # Body paragraphs
        idx = 0
        for p in doc.paragraphs:
            yield p, f"body:{idx}"
            idx += 1

        # Body tables
        for ti, table in enumerate(doc.tables):
            for ri, row in enumerate(table.rows):
                for ci, cell in enumerate(row.cells):
                    for pi, p in enumerate(cell.paragraphs):
                        yield p, f"table:{ti}:{ri}:{ci}:{pi}"

        # Headers & Footers (+ their tables)
        for si, section in enumerate(doc.sections):
            # Header
            header = section.header
            for pi, p in enumerate(header.paragraphs):
                yield p, f"header:{si}:{pi}"
            for ti, table in enumerate(header.tables):
                for ri, row in enumerate(table.rows):
                    for ci, cell in enumerate(row.cells):
                        for pi, p in enumerate(cell.paragraphs):
                            yield p, f"header_table:{si}:{ti}:{ri}:{ci}:{pi}"

            # Footer
            footer = section.footer
            for pi, p in enumerate(footer.paragraphs):
                yield p, f"footer:{si}:{pi}"
            for ti, table in enumerate(footer.tables):
                for ri, row in enumerate(table.rows):
                    for ci, cell in enumerate(row.cells):
                        for pi, p in enumerate(cell.paragraphs):
                            yield p, f"footer_table:{si}:{ti}:{ri}:{ci}:{pi}"

    def build_batches(self, items: List[Dict[str, str]], max_chars=BATCH_MAX_CHARS):
        """
        Pack items [{'id':..., 'text':...}] into batches by char count to reduce token usage.
        """
        batch = []
        size = 0
        for it in items:
            t = it["text"]
            add = len(t) + len(it["id"]) + 16
            if batch and (size + add) > max_chars:
                yield batch
                batch = []
                size = 0
            batch.append(it)
            size += add
        if batch:
            yield batch

    def ask_model_for_corrections(
            self, batch_items: List[Dict[str, str]],
    ) -> Dict[str, List[Tuple[str, str]]]:
        """
        Calls Azure OpenAI once for a batch, trying each configured client in order.
        Returns: { id: [(old, new), ...], ... }
        """
        if not _clients:
            logger.error("[AI] No AI clients available — returning empty corrections")
            return {}

        payload = {"items": batch_items}
        messages = [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": json.dumps(payload, ensure_ascii=False)},
        ]

        last_error = None
        content = None

        for ai_client, model_name, label in _clients:
            try:
                logger.info(f"[AI] Calling {label} ...")
                response = ai_client.chat.completions.create(
                    model=model_name,
                    messages=messages,
                    response_format={"type": "json_object"},
                )
                content = response.choices[0].message.content.strip()
                logger.info(f"[AI] {label} succeeded. Response preview: {content[:200]}")
                break  # success — stop trying further clients
            except Exception as e:
                logger.warning(f"[AI] {label} FAILED: {e}")
                last_error = e
                continue

        if content is None:
            logger.error(f"[AI] All clients failed. Last error: {last_error}")
            raise RuntimeError(f"All AI clients failed: {last_error}")

        try:
            data = json.loads(content)
            out: Dict[str, List[Tuple[str, str]]] = {}
            for entry in data.get("corrections", []):
                pid = entry.get("id")
                reps = entry.get("replacements", []) or []
                pairs = []
                for rep in reps:
                    old = (rep.get("old") or "").strip()
                    new = (rep.get("new") or "").strip()
                    if old and new:
                        pairs.append((old, new))
                if pid and pairs:
                    out[pid] = pairs
            logger.info(f"[AI] Parsed {len(out)} paragraph(s) with corrections")
            return out
        except Exception as parse_err:
            logger.error(f"[AI] Failed to parse AI response: {parse_err}. Raw: {content[:500]}")
            return {}

    def sanitize_corrections_for_paragraph(
        self, para_text: str, corr_pairs: List[Tuple[str, str]]
    ) -> List[Tuple[str, str]]:
        """
        - Keep only pairs where old appears verbatim in paragraph.
        - Drop no-op pairs (old == new).
        - De-duplicate identical pairs.
        - Sort by old length descending to avoid overlapping substrings.    - Defend against malformed outputs like 'new: old' or duplication.
        """
        seen = set()
        cleaned = []
        for old, new in corr_pairs:
            if not old or not new:
                continue
            if old == new:
                continue
            if old not in para_text:
                continue

            # Strip possible model artifacts (very common issues)
            new_clean = new.strip()
            if new_clean.endswith(old) and len(new_clean) > len(old):
                tail = new_clean[: -len(old)].rstrip(" :.")
                if tail:
                    new_clean = tail

            key = (old, new_clean)
            if key in seen:
                continue
            seen.add(key)
            cleaned.append((old, new_clean))

        # Sort by length of old desc to avoid nested partial-overwrites
        cleaned.sort(key=lambda x: len(x[0]), reverse=True)
        return cleaned

    def _get_para_font_info(self, paragraph):
        """Helper to get font info from the first valid run in a paragraph."""
        font_name = None
        font_size = None
        font_bold = None
        font_italic = None
        if paragraph.runs:
            for run in paragraph.runs:
                font_name = run.font.name
                font_size = run.font.size
                font_bold = run.bold
                font_italic = run.italic
                break
        return font_name, font_size, font_bold, font_italic

    def _apply_font_info(self, run, font_name, font_size, font_bold, font_italic):
        """Helper to apply font info to a run."""
        if font_name:
            run.font.name = font_name
        if font_size:
            run.font.size = font_size
        if font_bold is not None:
            run.bold = font_bold
        if font_italic is not None:
            run.italic = font_italic

    def apply_clean_corrections_to_paragraph(self, paragraph, corrections):
        """
        Apply corrections without visual highlighting—clean replacements to the paragraph text.
        This uses paragraph.text replacement, which rewrites runs but keeps paragraph-level styling;
        suitable for producing a clean corrected DOCX without markup.
        """
        if not corrections:
            return False

        # Capture font info before overwriting runs
        font_name, font_size, font_bold, font_italic = self._get_para_font_info(paragraph)

        original_text = paragraph.text
        corrected_text = original_text
        for old_text, new_text in corrections:
            corrected_text = corrected_text.replace(old_text, new_text)

        if corrected_text == original_text:
            return False

        # Overwrite paragraph text (this resets runs but keeps paragraph-level style)
        paragraph.text = corrected_text

        # Re-apply font info to new runs
        if font_name or font_size:
            for run in paragraph.runs:
                self._apply_font_info(run, font_name, font_size, font_bold, font_italic)

        return True

    def apply_highlighted_corrections_to_paragraph(self, paragraph, corrections):
        """
        Apply highlighting to original text only (no strike/new text).
        """
        if not corrections:
            return False

        # Capture font info before modifying
        font_name, font_size, font_bold, font_italic = self._get_para_font_info(paragraph)

        original_text = paragraph.text
        paragraph.clear()

        current_text = original_text
        text_parts = []

        sorted_corrections = []
        for corr in corrections:
            old_text = corr["old"]
            pos = current_text.find(old_text)
            if pos != -1:
                sorted_corrections.append((pos, corr))

        sorted_corrections.sort(key=lambda x: x[0], reverse=True)
        last_end = len(original_text)

        for pos, corr in sorted_corrections:
            old_text = corr["old"]
            end_pos = pos + len(old_text)
            if last_end > end_pos:
                text_parts.append(
                    {"text": original_text[end_pos:last_end], "type": "normal"}
                )
            text_parts.append({
                "text": old_text, 
                "type": "highlight", 
                "id": corr["id"],
                "category": corr["category"]
            })
            last_end = pos

        if last_end > 0:
            text_parts.append({"text": original_text[:last_end], "type": "normal"})

        text_parts.reverse()

        for part in text_parts:
            if not part["text"]:
                continue
            
            text_content = part["text"]
            if part["type"] == "highlight":
                # Wrap in markers for robust extraction after HTML conversion
                text_content = f"[[AI:{part['id']}:{part['category']}]]" + text_content + "[[/AI]]"

            run = paragraph.add_run(text_content)
            
            # Re-apply font info to new run
            if font_name or font_size:
                self._apply_font_info(run, font_name, font_size, font_bold, font_italic)

            if part["type"] == "highlight":
                # Category-specific highlighting (visual only, for DOCX viewer)
                if part["category"] == "grammar":
                    run.font.highlight_color = WD_COLOR_INDEX.RED
                elif part["category"] == "format":
                    run.font.highlight_color = WD_COLOR_INDEX.BLUE
                else: # spelling or others
                    run.font.highlight_color = WD_COLOR_INDEX.YELLOW
        return True

    def generate_basic_html_from_highlighted_docx(
        self, doc, processing_id, original_filename, corrections_summary
    ):
        html_content = f"""
        <!DOCTYPE html>
        <html lang="en">
        <head>
            <meta charset="UTF-8">
            <meta name="viewport" content="width=device-width, initial-scale=1.0">
            <title>{html.escape(original_filename)} - Corrections</title>
            <style>
                .document {{
                    background: white;
                    padding: 40px 50px;
                    border-radius: 4px;
                    box-shadow: 0 2px 8px rgba(0, 0, 0, 0.1);
                    margin: 20px auto;
                    max-width: 700px;
                    min-height: 800px;
                }}
                
                .document::before {{
                    content: '';
                    position: absolute;
                    top: 0;
                    left: 0;
                    right: 0;
                    height: 5px;
                }}
                
                .header {{
                    padding-bottom: 20pt;
                    margin-bottom: 25pt;
                    text-align: center;
                    margin: -1in -1in 25pt -1in;
                    padding: 30pt 1in 20pt 1in;
                    color: white;
                }}
                
                .title {{
                    font-size: 22pt;
                    font-weight: bold;
                    margin-bottom: 10pt;
                }}
                
                .info {{
                    font-size: 14pt;
                    opacity: 0.9;
                }}
                
                p {{
                    margin: 0 0 15pt 0;
                    transition: all 0.3s ease;
                    line-height: 1.4;
                }}
                
                .deleted {{
                    color: #8b0000; /* Dark red text */
                    background-color: #ffcdd2 !important; /* Light red background */
                    text-decoration: line-through;
                    text-decoration-color: #d32f2f; /* Red strikethrough line */
                    padding: 4px 8px;
                    border-radius: 6px;
                    border: 2px solid #f44336;
                    animation: highlight-old 0.5s ease-in-out;
                    font-size: 1.05em;
                    box-shadow: 0 2px 4px rgba(244, 67, 54, 0.3); /* Subtle red shadow */
                }}
                
                .inserted {{
                    color: #1a5f0a; /* Darker green text for better contrast */
                    background-color: #c8e6c9 !important; /* Light green background */
                    font-weight: bold;
                    padding: 4px 8px;
                    border-radius: 6px;
                    border: 2px solid #4caf50;
                    animation: highlight-new 0.5s ease-in-out;
                    font-size: 1.05em;
                    box-shadow: 0 2px 4px rgba(76, 175, 80, 0.3); /* Subtle green shadow */
                }}
                
                @keyframes highlight-new {{
                    0% {{ 
                        background-color: #ffff99 !important; 
                        transform: scale(1.05); 
                    }}
                    100% {{ 
                        background-color: #c8e6c9 !important; 
                        transform: scale(1); 
                    }}
                }}
                
                @keyframes highlight-old {{
                    0% {{ 
                        background-color: #ff9999 !important; 
                        transform: scale(1.05); 
                    }}
                    100% {{ 
                        background-color: #ffcdd2 !important; 
                        transform: scale(1); 
                    }}
                }}
                
                img {{
                    max-width: 100%;
                    height: auto;
                    margin: 15pt auto;
                    display: block;
                    border-radius: 8px;
                }}
                
                table {{
                    border-collapse: collapse;
                    width: 100%;
                    margin: 15pt 0;
                    border-radius: 8px;
                    overflow: hidden;
                    font-size: 14pt !important;
                }}
                
                td, th {{
                    border: 1px solid #e0e0e0;
                    padding: 12pt;
                    text-align: left;
                    vertical-align: top;
                }}
                
                th {{
                    color: black;
                    font-weight: bold;
                    font-size: 14pt !important;
                }}
                
                /* Print styles for backgrounds */
                @media print {{
                    .inserted {{
                        background-color: #e8f5e8 !important;
                        -webkit-print-color-adjust: exact;
                        color-adjust: exact;
                    }}
                    
                    .deleted {{
                        background-color: #ffeaea !important;
                        -webkit-print-color-adjust: exact;
                        color-adjust: exact;
                    }}
                }}
                
                /* Responsive font sizing for mobile */
                @media screen and (max-width: 768px) {{
                    .title {{
                        font-size: 24pt;
                    }}
                    
                    .info {{
                        font-size: 14pt;
                    }}
                    
                    /* Adjust padding for mobile */
                    .inserted, .deleted {{
                        padding: 3px 6px;
                    }}
                }}
            </style>
        </head>
        <body>
            <div class="document">
        """

        heading_count = 0
        for paragraph, pid in self.iter_all_paragraphs(doc):
            if paragraph.text.strip():
                tag = "p"
                # Safely get style name
                style_name = ""
                if paragraph.style and paragraph.style.name:
                    style_name = paragraph.style.name.lower()
                
                if "heading 1" in style_name: tag = "h1"
                elif "heading 2" in style_name: tag = "h2"
                elif "heading 3" in style_name: tag = "h3"
                elif "heading 4" in style_name: tag = "h4"
                elif "heading 5" in style_name: tag = "h5"
                elif "heading 6" in style_name: tag = "h6"

                id_attr = ""
                if tag.startswith("h"):
                    id_attr = f' id="section-{heading_count}"'
                    heading_count += 1

                para_html = f"<{tag}{id_attr}>"
                for run in paragraph.runs:
                    run_text = html.escape(run.text)
                    if run.font.strike:
                        run_text = f'<span class="deleted">{run_text}</span>'
                    elif run.bold:
                        run_text = f'<span class="inserted">{run_text}</span>'
                    elif run.italic:
                        run_text = f"<em>{run_text}</em>"
                    para_html += run_text
                para_html += f"</{tag}>"
                
                # Convert markers to spans in the generated HTML
                pattern = r"\[\[AI:(.+?):([^:]+?)]](.*?)\[\[/AI]]"
                para_html = re.sub(
                    pattern, 
                    r'<span class="issue-highlight issue-highlight-\2" data-id="\1">\3</span>', 
                    para_html,
                    flags=re.DOTALL
                )
                
                html_content += para_html

        html_content += """
            </div>
        </body>
        </html>
        """
        return html_content

    def convert_highlighted_docx_to_html(
            self, docx_path, html_path, processing_id, original_filename, corrections_summary
    ):
        """
        Convert highlighted DOCX to HTML with span-enriched highlights (IDs and Categories).
        """
        try:
            with open(docx_path, "rb") as docx_file:
                result = mammoth.convert_to_html(docx_file)
                html_content = result.value
                
                # TRANSFORM MARKERS TO SPANS
                # Regex to find [[AI:id:cat]]text[[/AI]] and convert to <span data-id="id" class="issue-highlight issue-highlight-cat">text</span>
                # We handle both literal [[ and escaped &#91;&#91; or &#x5B;&#x5B;
                pattern = r"(?:\[\[|&#91;&#91;|&#x5B;&#x5B;)AI:(.+?):([^:]+?)(?:\]\]|&#93;&#93;|&#x5D;&#x5D;)(.*?)(?:\[\[|&#91;&#91;|&#x5B;&#x5B;)/AI(?:\]\]|&#93;&#93;|&#x5D;&#x5D;)"
                html_content = re.sub(
                    pattern, 
                    r'<span class="issue-highlight issue-highlight-\2" data-id="\1">\3</span>', 
                    html_content,
                    flags=re.DOTALL
                )

                # Add IDs to headings using BeautifulSoup
                soup = BeautifulSoup(html_content, 'html.parser')
                
                # 1. Add IDs to headings
                headings = soup.find_all(['h1', 'h2', 'h3', 'h4', 'h5', 'h6'])
                for i, heading in enumerate(headings):
                    if not heading.get('id'):
                        heading['id'] = f'section-{i}'

                html_content = str(soup)
                enhanced_html = f"""
                <!DOCTYPE html>
                <html lang="en">
                <head>
                    <meta charset="UTF-8">
                    <meta name="viewport" content="width=device-width, initial-scale=1.0">
                    <title>{html.escape(original_filename)} - Corrections</title>
                    <style>                    
                        .document-container {{
                            margin: 20px;
                            background: white;
                            padding: 20px;
                            border-radius: 5px;
                            min-height: 11in;
                            position: relative;
                            overflow: hidden;
                        }}
                        
                        .document-container::before {{
                            content: '';
                            position: absolute;
                            top: 0;
                            left: 0;
                            right: 0;
                            height: 5px;
                        }}
                        
                        .document-header {{
                            padding-bottom: 20pt;
                            margin-bottom: 25pt;
                            text-align: center;
                            margin: -1in -1in 25pt -1in;
                            padding: 30pt 1in 20pt 1in;
                            color: white;
                        }}
                        
                        .document-title {{
                            font-size: 22pt;
                            font-weight: bold;
                            margin-bottom: 10pt;
                            color: #000000;
                        }}
                        
                        .document-info {{
                            font-size: 14pt;
                            line-height: 1.4;
                            opacity: 0.9;
                        }}
                        
                        /* Enhanced colorful highlights with background colors */
                        span[style*="background-color: rgb(0, 255, 0)"],
                        span[style*="background-color: #00ff00"],
                        .inserted {{
                            color: #1a5f0a !important; /* Darker green text for better contrast */
                            background-color: #c8e6c9 !important; /* Light green background */
                            padding: 4px 8px;
                            border-radius: 6px;
                            font-weight: bold;
                            border: 2px solid #4caf50;
                            position: relative;
                            animation: highlight-new 0.5s ease-in-out;
                            font-size: 1.05em;
                            box-shadow: 0 2px 4px rgba(76, 175, 80, 0.3); /* Subtle green shadow */
                        }}
                        
                        span[style*="background-color: rgb(255, 192, 203)"],
                        span[style*="background-color: #ffc0cb"],
                        .deleted {{
                            color: #8b0000 !important; /* Dark red text */
                            background-color: #ffcdd2 !important; /* Light red background */
                            padding: 4px 8px;
                            border-radius: 6px;
                            text-decoration: line-through;
                            text-decoration-color: #d32f2f; /* Red strikethrough line */
                            border: 2px solid #f44336;
                            position: relative;
                            animation: highlight-old 0.5s ease-in-out;
                            font-size: 1.05em;
                            box-shadow: 0 2px 4px rgba(244, 67, 54, 0.3); /* Subtle red shadow */
                        }}
                        
                        @keyframes highlight-new {{
                            0% {{ 
                                background-color: #ffff99 !important; 
                                transform: scale(1.05); 
                            }}
                            100% {{ 
                                background-color: #c8e6c9 !important; 
                                transform: scale(1); 
                            }}
                        }}
                        
                        @keyframes highlight-old {{
                            0% {{ 
                                background-color: #ff9999 !important; 
                                transform: scale(1.05); 
                            }}
                            100% {{ 
                                background-color: #ffcdd2 !important; 
                                transform: scale(1); 
                            }}
                        }}
                        
                        /* Images responsive sizing */
                        img {{
                            max-width: 100%;
                            height: auto;
                            display: block;
                            margin: 15pt auto;
                            border-radius: 8px;
                        }}
                        
                        /* Enhanced table styling */
                        table {{
                            border-collapse: collapse;
                            width: 100%;
                            margin: 15pt 0;
                            border-radius: 8px;
                            overflow: hidden;
                            font-size: 14pt !important;
                        }}
                        
                        td, th {{
                            border: 1px solid #e0e0e0;
                            padding: 12pt;
                            text-align: left;
                            vertical-align: top;
                            transition: background-color 0.3s ease;
                        }}
                        
                        th {{
                            color: black;
                            font-weight: bold;
                            font-size: 14pt !important;
                        }}
                        
                        tr:nth-child(even) {{
                            background-color: #f8f9fa;
                        }}
                        
                        /* Enhanced paragraph styling */
                        p {{
                            margin: 0 0 15pt 0;
                            line-height: 1.4;
                            transition: all 0.3s ease;
                        }}

                        /* Headings styling with larger sizes */
                        h1, h2, h3, h4, h5, h6 {{
                            color: #333;
                            margin-top: 25pt;
                            margin-bottom: 15pt;
                            position: relative;
                            line-height: 1.3;
                        }}
                        
                        h1 {{
                            font-size: 16pt;
                            color: #000;
                            padding-bottom: 4pt;
                        }}
                        
                        h2 {{
                            font-size: 16pt;
                            color: #000;
                            padding-left: 12pt;
                        }}
                        
                        h3 {{
                            font-size: 16pt;
                        }}
                        
                        h4 {{
                            font-size: 16pt;
                        }}

                        s {{
                            background-color: #FFCDD2;
                            margin-right: 10px;
                        }}
                        
                        /* Print styles */
                        @media print {{                        
                            .document-container {{
                                box-shadow: none;
                                border-radius: 0;
                                padding: 0.5in;
                            }}
                            
                            .document-header {{
                                background: none;
                                color: black;
                            }}
                            
                            .inserted, .deleted {{
                                box-shadow: none;
                                animation: none;
                            }}
                            
                            /* Ensure backgrounds print in high contrast */
                            .inserted {{
                                background-color: #e8f5e8 !important;
                                -webkit-print-color-adjust: exact;
                                color-adjust: exact;
                            }}
                            
                            .deleted {{
                                background-color: #ffeaea !important;
                                -webkit-print-color-adjust: exact;
                                color-adjust: exact;
                            }}
                        }}
                        
                        /* Responsive font sizing for mobile */
                        @media screen and (max-width: 768px) {{
                            .document-title {{
                                font-size: 24pt;
                            }}
                            
                            .document-info {{
                                font-size: 14pt;
                            }}
                            
                            h1 {{
                                font-size: 16pt;
                            }}
                            
                            h2 {{
                                font-size: 16pt;
                            }}
                            
                            /* Adjust padding for mobile */
                            .inserted, .deleted {{
                                padding: 3px 6px;
                            }}
                        }}
                        
                        /* Scrollbar styling */
                        ::-webkit-scrollbar {{
                            width: 12px;
                        }}
                        
                        ::-webkit-scrollbar-track {{
                            background: #f1f1f1;
                            border-radius: 6px;
                        }}
                        
                        ::-webkit-scrollbar-thumb {{
                            border-radius: 6px;
                        }}
                    </style>
                </head>
                <body>
                    <div class="document">                    
                        {html_content}
                    </div>
                </body>
                </html>
                """

                with open(html_path, "w", encoding="utf-8") as f:
                    f.write(enhanced_html)

                return True, "Conversion successful with mammoth", enhanced_html

            # Fallback
            doc = Document(docx_path)
            basic_html = self.generate_basic_html_from_highlighted_docx(
                doc, processing_id, original_filename, corrections_summary
            )
            with open(html_path, "w", encoding="utf-8") as f:
                f.write(basic_html)

            return True, "Conversion successful with span-enriched method", basic_html

        except Exception as e:
            logger.error(f"HTML Conversion failed for {processing_id}: {str(e)}", exc_info=True)
            return False, f"Conversion failed: {str(e)}", ""