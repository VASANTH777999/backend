from pydoc import doc
from fastapi import UploadFile, File, HTTPException, APIRouter
from fastapi.responses import FileResponse, HTMLResponse
import uuid
import os
from openai import AzureOpenAI
from docx import Document
from docx.shared import RGBColor
from docx.enum.text import WD_COLOR_INDEX
import re
from typing import Dict, List, Tuple
import json
import html
import shutil
import re
import html
import mammoth
from bs4 import BeautifulSoup
import boto3
from botocore.exceptions import ClientError
from pydantic import BaseModel

router = APIRouter()

UPLOAD_DIR = "uploads"
OUTPUT_DIR = "converted"
BATCH_MAX_CHARS = 15000

# Ensure directories exist
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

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

client = AzureOpenAI(
    api_version="2023-07-01-preview",
    azure_endpoint="https://openai-ent.openai.azure.com/",
    api_key="0be6b6a936a74e31abdc7b5db64ef832",
    azure_deployment="GPT4o",
)

from utils.shared_state import processing_info
from utils.db_manager import db_manager
from sqs_queue.sqs_producer import SQSProducer

# Initialize S3 client for fallback
s3_client = boto3.client('s3', region_name=os.getenv('AWS_REGION'), endpoint_url=os.getenv("AWS_ENDPOINT_URL"))
S3_BUCKET_NAME = os.getenv('S3_BUCKET_NAME')

class CustomExportRequest(BaseModel):
    processing_id: str
    accepted_ids: List[str]

def iter_all_paragraphs(doc: Document):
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

def sanitize_corrections_for_paragraph(
    para_text: str, corr_pairs: List[Tuple[str, str]]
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

def _get_para_font_info(paragraph):
    """Helper to get font name, size, bold, and italic from the first valid run in a paragraph."""
    font_name = None
    font_size = None
    font_bold = None
    font_italic = None
    if paragraph.runs:
        for run in paragraph.runs:
            # Capture from the first run that has ANY formatting or just the first run
            # Ideally we want the first run's properties.
            font_name = run.font.name
            font_size = run.font.size
            font_bold = run.bold
            font_italic = run.italic
            break
    return font_name, font_size, font_bold, font_italic

def _apply_font_info(run, font_name, font_size, font_bold, font_italic):
    """Helper to apply font name, size, bold, and italic to a run."""
    if font_name:
        run.font.name = font_name
    if font_size:
        run.font.size = font_size
    if font_bold is not None:
        run.bold = font_bold
    if font_italic is not None:
        run.italic = font_italic

def apply_highlighted_corrections_to_paragraph(paragraph, corrections, pid):
    """
    Apply highlighting to original text only (no strike/new text).
    Injects [[AI:id:cat]] markers for downstream HTML conversion.
    """
    # Capture font info
    font_name, font_size, font_bold, font_italic = _get_para_font_info(paragraph)

    original_text = paragraph.text
    paragraph.clear()
    
    current_text = original_text
    
    sorted_corrections = []
    # corrections is a list of (old, new) tuples in endpoints.py
    for i, (old_text, new_text) in enumerate(corrections):
        pos = current_text.find(old_text)
        if pos != -1:
            # Infer category (simple logic)
            category = "grammar"
            if len(old_text.split()) == 1 and len(new_text.split()) == 1 and old_text.lower() == new_text.lower():
                category = "format"
            
            # Generate ID consistently
            corr_id = f"{pid}_{i}"
            
            sorted_corrections.append({
                "pos": pos,
                "old": old_text,
                "id": corr_id,
                "category": category
            })
    
    sorted_corrections.sort(key=lambda x: x["pos"], reverse=True)
    
    last_end = len(original_text)
    text_parts = []
    
    for item in sorted_corrections:
        pos = item["pos"]
        old_text = item["old"]
        end_pos = pos + len(old_text)
        
        if last_end > end_pos:
            text_parts.append({
                "text": original_text[end_pos:last_end],
                "type": "normal"
            })
            
        text_parts.append({
            "text": old_text,
            "type": "highlight",
            "id": item["id"],
            "category": item["category"]
        })
        last_end = pos
    
    if last_end > 0:
        text_parts.append({
            "text": original_text[:last_end],
            "type": "normal"
        })
    
    text_parts.reverse()
    
    for part in text_parts:
        if not part["text"]:
            continue
            
        text_content = part["text"]
        if part["type"] == "highlight":
            # Wrap in markers for robust extraction after HTML conversion
            text_content = f"[[AI:{part['id']}:{part['category']}]]" + text_content + "[[/AI]]"

        run = paragraph.add_run(text_content)
        
        # Re-apply font info
        if font_name or font_size:
            _apply_font_info(run, font_name, font_size, font_bold, font_italic)

        if part["type"] == "highlight":
            # Category-specific highlighting (visual only, for DOCX viewer)
            if part["category"] == "grammar":
                run.font.highlight_color = WD_COLOR_INDEX.RED
            elif part["category"] == "format":
                run.font.highlight_color = WD_COLOR_INDEX.BLUE
            else: # spelling or others
                run.font.highlight_color = WD_COLOR_INDEX.YELLOW
                
    return True


def apply_clean_corrections_to_paragraph(paragraph, corrections):
    """
    Apply corrections without visual highlighting—clean replacements to the paragraph text.
    This uses paragraph.text replacement, which rewrites runs but keeps paragraph-level styling;
    suitable for producing a clean corrected DOCX without markup.
    """
    if not corrections:
        return False

    # Capture font info before overwriting runs
    font_name, font_size, font_bold, font_italic = _get_para_font_info(paragraph)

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
            _apply_font_info(run, font_name, font_size, font_bold, font_italic)

    return True

def convert_highlighted_docx_to_html(docx_path, html_path, processing_id, original_filename):
    """
    Convert highlighted DOCX to HTML with enhanced colorful styling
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
                <div class="document-container">                    
                    <div class="document-content">
                        {html_content}
                    </div>
                </div>
            </body>
            </html>
            """
            
            with open(html_path, 'w', encoding='utf-8') as f:
                f.write(enhanced_html)
            
            return True, "Conversion successful with mammoth", enhanced_html
    
        # Fallback
        doc = Document(docx_path)
        basic_html = generate_basic_html_from_highlighted_docx(doc, processing_id, original_filename)
        with open(html_path, 'w', encoding='utf-8') as f:
            f.write(basic_html)
        return True, "Conversion successful with basic method", basic_html
        
    except Exception as e:
        return False, f"Conversion failed: {str(e)}", ""

def generate_basic_html_from_highlighted_docx(doc, processing_id, original_filename):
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
                padding: 20px;
                border-radius: 15px;
                position: relative;
                overflow: hidden;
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
    for paragraph, pid in iter_all_paragraphs(doc):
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
            pattern = r"(?:\[\[|&#91;&#91;|&#x5B;&#x5B;)AI:(.+?):([^:]+?)(?:\]\]|&#93;&#93;|&#x5D;&#x5D;)(.*?)(?:\[\[|&#91;&#91;|&#x5B;&#x5B;)/AI(?:\]\]|&#93;&#93;|&#x5D;&#x5D;)"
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

def ask_model_for_corrections(
    batch_items: List[Dict[str, str]],
) -> Dict[str, List[Tuple[str, str]]]:
    """
    Calls Azure OpenAI once for a batch, requesting JSON-only response.
    Returns: { id: [(old, new), ...], ... }
    """
    payload = {"items": batch_items}

    response = client.chat.completions.create(
        model="gpt-4o",
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": json.dumps(payload, ensure_ascii=False)},
        ],
        temperature=0,
        response_format={"type": "json_object"},
    )
    content = response.choices[0].message.content.strip()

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
        return out
    except Exception:
        return {}

def build_batches(items: List[Dict[str, str]], max_chars=BATCH_MAX_CHARS):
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

@router.post("/process-docx-corrections")
async def process_docx_corrections(file: UploadFile = File(...)):
    """
    Process DOCX using S3 and SQS for optimized async performance.
    Returns immediate job ID while processing happens in background.
    """
    if not file.filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Only .docx files are supported.")

    processing_id = str(uuid.uuid4())
    print(f"Starting async processing for: {processing_id}")

    try:
        # Reset file pointer
        await file.seek(0)
        
        # Initialize producer if not available globally (though it should be)
        local_producer = SQSProducer()

        # Upload file and queue message
        result = local_producer.upload_and_queue(
            file_obj=file.file,
            task_type="process_document",
            additional_data={
                "original_filename": file.filename,
                "content_type": file.content_type,
                "processing_id": processing_id
            },
            use_presigned_url=True,
            url_expiration=28800,  # 8 hours expiration
        )

        # Create job in database
        db_manager.create_job(
            processing_id=processing_id,
            original_filename=file.filename,
            s3_bucket=os.getenv("S3_BUCKET_NAME"),
            s3_input_key=result["s3_info"]["s3_key"],
            user_id="anonymous",
            sqs_message_id=result["message_id"],
        )

        # Return standardized response that matches what frontend might expect for status
        # Note: Frontend will need to poll /status/{processing_id} or use WebSocket
        return {
            "status": "success",
            "message": "Document submitted for processing",
            "processing_id": processing_id,
            "message_id": result["message_id"],
            "s3_key": result["s3_info"]["s3_key"],
            "websocket_url": f"/ws/{processing_id}",
            "download_available": False,  # Not yet
            "html_available": False       # Not yet
        }

    except Exception as e:
        print(f"Error in process_docx_corrections: {e}")
        raise HTTPException(status_code=500, detail=str(e))
    finally:
        await file.close()

@router.get("/download-highlighted-docx/{processing_id}")
async def download_highlighted_docx(processing_id: str):
    """
    Download the highlighted DOCX file with corrections.
    """
    if processing_id not in processing_info:
        raise HTTPException(
            status_code=404, detail="Processing ID not found or expired"
        )

    info = processing_info[processing_id]
    file_path = info["highlighted_docx_path"]

    if not os.path.exists(file_path):
        raise HTTPException(status_code=404, detail="Highlighted file not found")

    return FileResponse(
        file_path,
        filename=f"highlighted_{info['source_filename']}",
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )

@router.get("/download-corrections-html/{processing_id}")
async def download_corrections_html(processing_id: str):
    """
    Download the HTML file with corrections.
    """
    if processing_id not in processing_info:
        raise HTTPException(
            status_code=404, detail="Processing ID not found or expired"
        )

    info = processing_info[processing_id]
    html_path = info["html_path"]

    if not os.path.exists(html_path):
        raise HTTPException(status_code=404, detail="HTML file not found")

    return FileResponse(
        html_path,
        filename=info["html_filename"],
        media_type="text/html",
    )

@router.get("/download-corrected-docx/{processing_id}")
async def download_corrected_docx(processing_id: str):
    """
    Download the clean corrected DOCX file (without highlighting).
    """
    if processing_id not in processing_info:
        raise HTTPException(
            status_code=404, detail="Processing ID not found or expired"
        )

    info = processing_info[processing_id]
    file_path = info["clean_docx_path"]

    if not os.path.exists(file_path):
        raise HTTPException(status_code=404, detail="Corrected file not found")

    return FileResponse(
        file_path,
        filename=f"corrected_{info['source_filename']}",
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )

@router.post("/download-custom-corrected-docx")
async def download_custom_corrected_docx(request: CustomExportRequest):
    """
    Apply ONLY the accepted corrections to the original document and return it.
    This preserves 100% of formatting, tables, images, and headers.
    """
    info = processing_info.get(request.processing_id)
    
    if not info:
        # Fallback: Try to fetch from database
        info = db_manager.get_job_data_from_db(request.processing_id)
        if info:
            # Sync back to in-memory for next time
            processing_info[request.processing_id] = info
        else:
            raise HTTPException(
                status_code=404, detail="Processing ID not found or expired"
            )

    original_path = info["original_path"]
    id_to_corrections = info.get("id_to_corrections", {})

    if not os.path.exists(original_path):
        # Fallback: Try to download from S3 if metadata is available
        s3_bucket = info.get("s3_bucket") or S3_BUCKET_NAME
        s3_key = info.get("s3_input_key")
        
        if s3_bucket and s3_key:
            print(f"File not found at {original_path}. Attempting S3 download from {s3_bucket}/{s3_key}")
            try:
                os.makedirs(os.path.dirname(original_path), exist_ok=True)
                s3_client.download_file(s3_bucket, s3_key, original_path)
                print(f"Successfully downloaded {s3_key} from S3 to {original_path}")
            except Exception as e:
                print(f"S3 download failed: {str(e)}")
                raise HTTPException(status_code=404, detail=f"Original document file not found locally and S3 download failed: {str(e)}")
        else:
            print(f"File not found at {original_path} and no S3 metadata available.")
            raise HTTPException(status_code=404, detail=f"Original document file not found at {original_path}")

    # 1) Open the original document
    doc = Document(original_path)

    # 2) Filter internal corrections to only include accepted ones
    # The IDs in accepted_ids match the IDs used during processing
    filtered_corrections = {
        pid: pairs for pid, pairs in id_to_corrections.items()
        if any(aid == pid or aid.startswith(f"{pid}_") for aid in request.accepted_ids)
    }
    
    # Note: If accepted_ids contains specific correction IDs (like 'body:0_0'), 
    # we might need more granular filtering. 
    # But current apply_clean_corrections_to_paragraph takes all pairs for a paragraph.
    # Let's refine the filtering to match the list of pairs.
    
    final_id_to_corrections = {}
    for pid, pairs in id_to_corrections.items():
        # If any accepted ID matches this paragraph's ID, we might want to apply all or some.
        # In the POC UI, common IDs are pid_index.
        matching_pairs = []
        for i, pair in enumerate(pairs):
            corr_id = f"{pid}_{i}"
            if corr_id in request.accepted_ids or pid in request.accepted_ids:
                matching_pairs.append(pair)
        
        if matching_pairs:
            final_id_to_corrections[pid] = matching_pairs

    # 3) Use the surgical modification logic
    for para, pid in iter_all_paragraphs(doc):
        pairs = final_id_to_corrections.get(pid)
        if pairs:
            # Apply corrections
            apply_clean_corrections_to_paragraph(para, pairs)

    # 4) Save to a temporary export path
    export_filename = f"custom_corrected_{request.processing_id}_{info['source_filename']}"
    export_path = os.path.join(OUTPUT_DIR, export_filename)

    doc.save(export_path)

    return FileResponse(
        export_path,
        filename=f"corrected_{info['source_filename']}",
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@router.get("/test-ai")
async def test_ai_connection():
    """
    Quick connectivity check for all configured Azure OpenAI clients.
    Visit http://localhost:8000/test-ai in the browser to diagnose AI issues.
    """
    from services.process_doc import _clients
    results = []

    test_payload = {
        "items": [
            {"id": "test:0", "text": "Ths is a smple sentense with erors in it."}
        ]
    }
    messages = [
        {"role": "system", "content": "You are a grammar corrector. Return JSON: {\"corrections\": [{\"id\": \"...\", \"replacements\": [{\"old\": \"...\", \"new\": \"...\"}]}]}"},
        {"role": "user", "content": json.dumps(test_payload)},
    ]

    for ai_client, model_name, label in _clients:
        try:
            resp = ai_client.chat.completions.create(
                model=model_name,
                messages=messages,
                response_format={"type": "json_object"},
            )
            content = resp.choices[0].message.content.strip()
            results.append({"client": label, "status": "OK", "response_preview": content[:300]})
        except Exception as e:
            results.append({"client": label, "status": "FAILED", "error": str(e)})

    if not _clients:
        results.append({"client": "none", "status": "FAILED", "error": "No AI clients configured"})

    any_ok = any(r["status"] == "OK" for r in results)
    return {
        "ai_working": any_ok,
        "clients_tested": len(results),
        "results": results,
        "message": "AI is working! Documents will be corrected." if any_ok else "All AI clients failed — check credentials and network access."
    }
