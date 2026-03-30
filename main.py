import base64
from pydoc import doc
from fastapi import BackgroundTasks, FastAPI, UploadFile, File, HTTPException, Form
import uuid
import markdown
import os
from pydantic import BaseModel
from openai import AzureOpenAI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
import re
# Converting DOCX file into pdf
from fastapi.responses import JSONResponse
import docx
from docx.shared import Pt
from docx.oxml.ns import qn
from docx.oxml import parse_xml
from bs4 import BeautifulSoup
import tempfile
from docx import Document as DocxDocument
# Converting pdf to DOCX
from pdf2docx import Converter
from docx.shared import Inches
import io
from PIL import Image
import xml.etree.ElementTree as ET
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import nsdecls
from docx.oxml.ns import qn  # For reliable XML namespace handling
from docx.shared import Inches, Mm, Pt
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from services.docx_converter import DocxConverter
from services.docx_processor import split_docx
from services.docx_processor import extract_table_structured
from datetime import datetime
import router
import endpoints
from sqs_queue.sqs_consumer import SQSConsumer
from utils.ws_manager import ws_manager
from utils.db_manager import db_manager
from utils.logging_service import log_batch_corrections, reset_log
import threading
import asyncio
import difflib

from dotenv import load_dotenv

load_dotenv()

AWS_REGION = os.getenv('AWS_REGION')
S3_BUCKET_NAME = os.getenv('S3_BUCKET_NAME')
SQS_QUEUE_URL = os.getenv('SQS_QUEUE_URL')

print(AWS_REGION, S3_BUCKET_NAME, SQS_QUEUE_URL)

app = FastAPI()
# import decimalapp

UPLOAD_DIR = "uploads"
OUTPUT_DIR = "converted"

# Create the upload directory if it doesn't exist
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

# Initialize FastAPI app

app.mount("/uploads", StaticFiles(directory=UPLOAD_DIR), name="uploads")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # or ["*"] to allow all origins
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(router.router)
app.include_router(endpoints.router)

consumer = None
consumer_thread = None

@app.on_event("startup")
async def startup_event():
    """Start SQS consumer in background thread on startup."""
    global consumer, consumer_thread
    
    # Store the event loop for synchronous access from consumer thread
    ws_manager.loop = asyncio.get_running_loop()
    
    # Initialize consumer with your queue URL
    queue_url = SQS_QUEUE_URL
    consumer = SQSConsumer(
            queue_url, 
            region_name=AWS_REGION, 
            s3_bucket=S3_BUCKET_NAME,
            websocket_manager=ws_manager,
            db_manager=db_manager
        )
    
    # Start consumer in a separate thread
    consumer_thread = threading.Thread(
        target=consumer.start_consuming,
        kwargs={
            'max_messages': 10,
            'wait_time_seconds': 20,
            'visibility_timeout': 30
        },
        daemon=False,  # Non-daemon for graceful shutdown
        name="SQSConsumerThread"
    )
    
    consumer_thread.start()

@app.on_event("shutdown")
async def shutdown_event():
    """Graceful shutdown of SQS consumer."""
    global consumer, consumer_thread
    
    if consumer:
        # Signal consumer to stop
        consumer.stop()
    
    # Wait for thread to finish
    if consumer_thread and consumer_thread.is_alive():
        consumer_thread.join(timeout=25)  # Wait up to 25 seconds
        
        # if consumer_thread.is_alive():
        #     logger.warning("Consumer thread did not stop in time")
        # else:
        #     logger.info("Consumer thread stopped gracefully")


# Initialize Azure OpenAI client
client = AzureOpenAI(
    api_version="2023-07-01-preview",
    azure_endpoint="https://openai-ent.openai.azure.com/",
    api_key="0be6b6a936a74e31abdc7b5db64ef832",
    azure_deployment="GPT4o",
)

from docx import Document

from docx import Document
import re
from typing import Dict, List, Tuple

# Define request schema
class ParagraphRequest(BaseModel):
    pages: list


class DecimalRequest(BaseModel):
    text: str


# Define response schema
class CorrectionResponse(BaseModel):
    corrected_version: str
    corrected_version_html: str
    issues: list
    initial_version: list


def extract_relevant_snippets(html_code):
    soup = BeautifulSoup(html_code, "html.parser")
    return soup.find_all(["table", "ul", "ol"])


def correct_with_gpt(snippet_html):
    prompt = f"""
You are an HTML formatting expert.
The following HTML snippet contains a <{snippet_html.name}> tag.
Check for formatting errors, such as:
- Unclosed tags
- Incorrect nesting (e.g., non-<li> inside <ul>/<ol>)
- Missing <thead> or <tbody> in <table>
- General semantic and structural issues
Return ONLY the corrected HTML. Do not explain anything.
HTML snippet:
{str(snippet_html)}
"""
    messages = [{"role": "user", "content": prompt}]
    response = client.chat.completions.create(
        model="gpt-4o",
        messages=messages,
        temperature=0,
        frequency_penalty=0,
        presence_penalty=0,
    )
    return response.choices[0].message.content.strip()


def process_html(html_input):
    snippets = extract_relevant_snippets(html_input)
    corrected_snippets = []
    for snippet in snippets:
        corrected = correct_with_gpt(snippet)
        corrected_snippets.append(corrected)
    return "\n\n".join(corrected_snippets)


# Endpoint for formatting analysis
@app.post("/analyze-formatting", response_model=CorrectionResponse)
def analyze_and_correct_formatting(request: ParagraphRequest):
    # Reset corrections log for new analysis session
    reset_log()
    pages = request.pages

    issues = []
    corrected = []
    corrected_html_fragments = []

    for i, page in enumerate(pages):
        print(f"page no === {i + 1} of {len(pages)}")
        # Check for abbreviation table
        is_abbreviation_table = False
        if "<table>" in page:
            soup = BeautifulSoup(page, "html.parser")
            header_cells = soup.find_all("th")
            if len(header_cells) >= 2:
                header_texts = [cell.get_text().lower().strip() for cell in header_cells]
                if "abbreviation" in header_texts[0] and "description" in header_texts[1]:
                    is_abbreviation_table = True

        if not is_abbreviation_table and "<img" not in page:
            system_instruction = """
            You are a formatting and grammar analyst specialized in regulatory and manufacturing documentation.

            Your job is to:
            - Correct formatting and grammatical issues in a given paragraph.
            - Identify contextual inconsistencies and correct them.
            - Your output **must** follow this format exactly:

            Corrected version:
            <Corrected Paragraph Here>

            Issues:
            [
            - <Briefly describe major formatting, grammar, or contextual issues here, grouping similar ones together>
            ]

            **Only** return the above fields. Do not add additional comments or explanations.
            If there are no major issues, leave the Issues section empty.
Make sure your corrections do not add or omit factual information.
If the input is HTML, preserve the HTML tags and structure. Pay special attention to tables (<table>, <tr>, <td>), lists (<ul>, <ol>, <li>), and headings (<h1>, <h2>, etc.). Your goal is to correct the text content within these tags, not the tags themselves unless they are clearly broken (e.g., unclosed).
When processing tables, ensure that any columns meant to be serial numbers (e.g., 'S.No.', '#', 'Serial Number') are sequential and correctly numbered starting from 1.
Preserve the original numbering and lettering of headings and lists. For example, if a subheading is labeled 'a.', it should remain 'a.' and not be changed to '1.'. Do not change the numbering format of any subheadings.
For lists of abbreviations or acronyms, preserve the original alignment and formatting. Do not alter the positioning or spacing of abbreviation entries.


            ---

            **Examples:**

            **Example 1:**

            Input Paragraph:
            "We used raw materil which expire last year and the storage condition was not proper."

            Corrected version:
            "We used raw material that expired last year, and the storage conditions were not proper."

            Issues:
            [
            - Grammatical errors: 'materil' -> 'material', 'expire' -> 'expired'
            - Storage condition wording should be plurals
            ]
             Summary Table:
            | Category    | Count |
            |-------------|-------|
            | Grammar     | 2     |
            | Spelling    | 1     |
            | Punctuation | 0     |
            | Contextual  | 1     |
            | Formatting  | 0     |
            ---

            **Example 2:**

            Input Paragraph:
            "Sampling procedure for Product-A were performed under aseptic conditions but there is a deviation in temperature control during processing which might affect the product quality."

            Corrected version:
            "Sampling procedures for Product-A were performed under aseptic conditions, but there was a deviation in temperature control during processing, which might affect the product's quality."

            Issues:
            [
            - Grammatical inconsistencies: 'procedure' -> 'procedures', 'there is' -> 'there was'
            - Punctuation (comma placement)
            ]
            Summary Table:
            | Category    | Count |
            |-------------|-------|
            | Grammar     | 2     |
            | Spelling    | 0     |
            | Punctuation | 1     |
            | Contextual  | 0     |
            | Formatting  | 0     |
            ---
            **Example 3:**

            Input Paragraph:
            "<table><thead><tr><th>S.No.</th><th>Test</th><th>Result</th></tr></thead><tbody><tr><td>1</td><td>Test A</td><td>Passd</td></tr><tr><td>1</td><td>Test B</td><td>Failed</td></tr></tbody></table>"

            Corrected version:
            "<table><thead><tr><th>S.No.</th><th>Test</th><th>Result</th></tr></thead><tbody><tr><td>1</td><td>Test A</td><td>Passed</td></tr><tr><td>2</td><td>Test B</td><td>Failed</td></tr></tbody></table>"

            Issues:
            [
            - Spelling error: 'Passd' -> 'Passed'
            - Incorrect serial number sequence.
            ]
            Summary Table:
            | Category    | Count |
            |-------------|-------|
            | Grammar     | 0     |
            | Spelling    | 1     |
            | Punctuation | 0     |
            | Contextual  | 0     |
            | Formatting  | 1     |
            ---

            **Example 4:**

            Input Paragraph:
            "a. Subheading 1
b. Subheading 2"

            Corrected version:
            "a. Subheading 1
b. Subheading 2"

            Issues:
            [
            - No issues found.
            ]
            ---

            **Example 5:**

            Input Paragraph:
            "Abbreviations:
API - Application Programming Interface
HTML - HyperText Markup Language"

            Corrected version:
            "Abbreviations:
API - Application Programming Interface
HTML - HyperText Markup Language"

            Issues:
            [
            - No issues found.
            ]
            ---

            """

            user_prompt = f"""Analyze the following paragraph and return the corrected version along with any formatting or grammatical issues:

            {page}
            """

            try:
                messages = [
                    {"role": "system", "content": system_instruction},
                    {"role": "user", "content": user_prompt},
                ]

                response = client.chat.completions.create(
                    model="gpt-4o",
                    messages=messages,
                    temperature=0,
                    frequency_penalty=0,
                    presence_penalty=0,
                )

                content = response.choices[0].message.content
                content = content.replace("\r\n", "\n").strip()

                corrected_match = re.search(
                    r"(?i)Corrected version:\s*(.+?)(?:\n+Issues:|\n*\Z)",
                    content,
                    re.DOTALL,
                )
                issues_match = re.search(
                    r"(?i)Issues:\s*(.+)", content, re.DOTALL)

                corrected_text = (
                    corrected_match.group(
                        1).strip() if corrected_match else page
                )

                # For the corrected version that will be concatenated, use plain text
                corrected.append(corrected_text)

                # For individual issues display, convert to HTML

                html_corrected = markdown.markdown(
                    corrected_text,
                    extensions=["tables", "fenced_code",
                                "nl2br", "sane_lists"],
                )
                clean_html = re.sub(r'<p>\s*</p>', '', html_corrected)
                clean_html = re.sub(r'<p>\s*<br\s*/?>\s*</p>', '', clean_html)

                issues_text = issues_match.group(1).strip(
                ) if issues_match else "No major issues found"
                html_issues = markdown.markdown(
                    issues_text,
                    extensions=["tables", "fenced_code",
                                "nl2br", "sane_lists"],
                )

                issues.append({"issues": html_issues, "corrected": clean_html})
                corrected_html_fragments.append(clean_html)

                # Log to corrections_data.json
                if page.strip() != corrected_text.strip():
                    diff = difflib.ndiff(page.split(), corrected_text.split())
                    mistakes = []
                    # Simple category inference from issues_text
                    category = "format"
                    if "spell" in issues_text.lower(): category = "spelling"
                    elif "gramm" in issues_text.lower(): category = "grammar"

                    # Collect differences
                    # This is a bit simplified, but captures the essence of "strikethrough" vs "corrected"
                    log_batch_corrections([{
                        "category": category,
                        "mistake": page,
                        "position": f"Section {i+1}",
                        "corrected_text": corrected_text
                    }])

                # Store HTML fragment for the final concatenated version
                # corrected_html_fragments.append(html_corrected)

            except Exception as e:
                # If there's an error with the API, use the original text
                issues.append(
                    {"issues": f"Error: {str(e)}", "corrected": page})
                corrected.append(page)
                corrected_html_fragments.append(page)


        elif is_abbreviation_table:
            # For abbreviation tables, keep as is to preserve alignment
            # Extract the table structure to rebuild it perfectly later.
            soup = BeautifulSoup(page, "html.parser")
            table_tag = soup.find("table")
            
            # This is a placeholder. The actual structured data needs to be extracted
            # from the original DOCX, not from the intermediate HTML.
            # We will pass a special marker to the converter.
            # NOTE: This assumes `split_docx` provides access to the original docx object or tables.
            # For now, we pass the HTML and let the converter know it's a special table.
            corrected_table_marker = f"<!-- ABBREVIATION_TABLE_MARKER -->\n{page}"
            issues.append({"issues": "Abbreviation table formatting preserved.", "corrected": corrected_table_marker})
            corrected.append(corrected_table_marker)
            corrected_html_fragments.append(corrected_table_marker)
        else:
            # For image content, keep as is
            issues.append({"issues": "", "corrected": page})
            corrected.append(page)
            corrected_html_fragments.append(page)

    # Return both plain text and HTML versions
    return CorrectionResponse(
        corrected_version="\n".join(corrected),
        corrected_version_html="".join(corrected_html_fragments),
        issues=issues,
        initial_version=pages
    )

# @app.post("/check-decimal-inconsistencies")
# def check_inconsistencies(request: DecimalRequest):
#     data = request
#     print(data)
#     if not data:
#         return {"error": "Missing 'text' field in JSON payload"}

#     input_text = data.text
#     df = decimalapp.extract_decimal_df(input_text)
#     inconsistencies = decimalapp.detect_decimal_format_inconsistencies(df)

#     return {"inconsistencies_found": len(inconsistencies), "details": inconsistencies}


# Mount the upload directory as static files

TOC_PATTERN = re.compile(
    r"""
    ^                               # start of line
    (?P<label>.+?)                  # left text (non-greedy)
    \s*                             # optional space
    (?:                             # optional punctuation variants
        :\)?                        # ":" or "):" or ":)"
      | \)\s*:?                     # ")" or "):" (allow space before colon)
      | :                           # just ":"
      |                             # or nothing
    )?                              # punctuation is optional
    \s*                             # optional spaces
    (?:\.{3,}\s*)?                  # OPTIONAL cluster of 3+ dots, then spaces
    (?P<page>\d{1,4})               # page number (1–4 digits)
    \s*$                            # trailing spaces till end
    """,
    re.VERBOSE,
)


def add_toc_paragraph(doc, label_text, page_no, right_pos_in_inches=6.5):
    p = doc.add_paragraph()
    # Cleanup label: remove any trailing dots/spaces before we add our tab
    clean_label = re.sub(r'\s*\.{2,}\s*$', '', label_text.strip())
    # Optional: trim a trailing colon+spaces to a single colon and space
    clean_label = re.sub(r'\s*:\s*$', ': ', clean_label)
    # If label doesn’t end with ":" or "):", keep as-is
    p.add_run(f"{clean_label}\t{page_no}")  # literal tab
    tabs = p.paragraph_format.tab_stops
    tabs.add_tab_stop(
        Inches(right_pos_in_inches),
        WD_TAB_ALIGNMENT.RIGHT,
        WD_TAB_LEADER.DOTS
    )
    return p


@app.post("/upload")
async def upload_image(image: UploadFile = File(...)):
    file_location = os.path.join(UPLOAD_DIR, image.filename)

    with open(file_location, "wb") as file_object:
        file_object.write(await image.read())

    # Return the URL to access the uploaded file
    file_url = f"/uploads/{image.filename}"
    return {"filename": image.filename, "url": file_url}


def paragraph_to_html(para):
    """Convert a docx paragraph to HTML with formatting"""
    if not para.text.strip():
        return "<p><br/></p>"

    run_html = ""
    for run in para.runs:
        text = run.text
        if not text.strip():
            continue
        if run.bold:
            text = f"<strong>{text}</strong>"
        if run.italic:
            text = f"<em>{text}</em>"
        if run.underline:
            text = f"<u>{text}</u>"
        run_html += text

    if para.style and para.style.name.startswith("Heading"):
        level = para.style.name[-1] if para.style.name[-1].isdigit() else "2"
        return f"<h{level}>{run_html or para.text}</h{level}>"
    else:
        return f"<p>{run_html or para.text}</p>"


# Using Mammoth (recommended)


def safe_remove(path: str):
    try:
        os.unlink(path)
    except:
        pass


def add_html_content_to_docx(soup, doc):
    for elem in soup.children:
        if elem.name == "p":
            text = elem.get_text(strip=False).strip()
            m = TOC_PATTERN.match(text)
            if m:
                add_toc_paragraph(doc, m.group("label"), m.group("page"))
            else:
                p = doc.add_paragraph(text)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            # You can parse styles here if needed

        elif elem.name == "h1":
            doc.add_heading(elem.get_text(), level=1)
        elif elem.name == "h2":
            doc.add_heading(elem.get_text(), level=2)

        elif elem.name == "ul":
            for li in elem.find_all("li", recursive=False):
                text = li.get_text()
                doc.add_paragraph(text, style='List Bullet')

        elif elem.name == "ol":
            for li in elem.find_all("li", recursive=False):
                text = li.get_text()
                doc.add_paragraph(text, style='List Number')

        elif elem.name == "table":
            rows = elem.find_all("tr")
            if not rows:
                continue
            table = doc.add_table(rows=0, cols=len(
                rows[0].find_all(["th", "td"])))
            table.style = "Table Grid"

            for tr in rows:
                cells = tr.find_all(["th", "td"])
                row_cells = table.add_row().cells
                for i, cell in enumerate(cells):
                    if i < len(row_cells):
                        cell_text = cell.get_text(strip=False)
                        run = row_cells[i].paragraphs[0].add_run(cell_text)
                        if tr.find_parent("thead") or cell.name == "th":
                            row_cells[i].paragraphs[0].runs[0].bold = True

        elif elem.name == "img":
            img_src = elem.get("src", "")
            try:
                if img_src.startswith("data:image"):
                    # Handle base64 images
                    header, encoded = img_src.split(",", 1)
                    image_data = base64.b64decode(encoded)
                    image_stream = tempfile.NamedTemporaryFile(
                        delete=False, suffix=".png")
                    image_stream.write(image_data)
                    image_stream.close()

                    # Add image to docx
                    paragraph = doc.add_paragraph()
                    run = paragraph.add_run()
                    run.add_picture(image_stream.name,
                                    width=Inches(5))  # Adjust size
                    os.unlink(image_stream.name)  # Clean up temp image
                else:
                    # Handle external URLs or relative paths (optional: download first)
                    pass  # Extend this as needed
            except Exception as e:
                print(f"Failed to add image: {e}")

        elif elem.name:
            # Recurse into nested elements
            if elem.name in ["div", "section"]:
                add_html_content_to_docx(elem, doc)


def safe_remove(path: str):
    try:
        if os.path.exists(path):
            os.remove(path)
    except Exception:
        pass


def add_html_content_to_header_footer(soup, header_footer):
    """Special version for headers/footers that supports real tables"""
    for element in soup.children:
        if not hasattr(element, 'name'):
            continue  # Skip non-tag elements like strings

        if element.name == 'p':
            # Handle paragraphs
            paragraph = header_footer.paragraphs[0] if header_footer.paragraphs else header_footer.add_paragraph(
            )
            paragraph.text = element.get_text(strip=True)

            # Apply basic formatting (bold, italic)
            for run in paragraph.runs:
                if element.find(['strong', 'b']):
                    run.bold = True
                if element.find(['em', 'i']):
                    run.italic = True

        elif element.name == 'table':
            try:
                rows = element.find_all('tr')
                if not rows:
                    continue

                num_cols = max(len(row.find_all(['td', 'th'])) for row in rows)
                if num_cols == 0:
                    continue

                # === Create table using low-level XML ===
                from docx.oxml import OxmlElement
                from docx.oxml.ns import qn

                # Table element
                tbl = OxmlElement('w:tbl')

                # Table properties
                tbl_prop = OxmlElement('w:tblPr')

                # Table width: 100% of page
                tbl_width = OxmlElement('w:tblW')
                tbl_width.set(qn('w:w'), "10000")
                tbl_width.set(qn('w:type'), "pct")
                tbl_prop.append(tbl_width)

                # Table layout: autofit
                tbl_layout = OxmlElement('w:tblLayout')
                tbl_layout.set(qn('w:type'), "autofit")
                tbl_prop.append(tbl_layout)

                tbl.append(tbl_prop)

                # Add rows
                for row in rows:
                    tr = OxmlElement('w:tr')  # Table row
                    cells = row.find_all(['td', 'th'])

                    for cell in cells:
                        # Table cell
                        tc = OxmlElement('w:tc')

                        # Cell properties
                        tc_props = OxmlElement('w:tcPr')
                        tc.append(tc_props)

                        # Paragraph
                        p = OxmlElement('w:p')
                        # Run
                        r = OxmlElement('w:r')
                        # Text
                        t = OxmlElement('w:t')
                        cell_text = cell.get_text(strip=True)
                        t.text = cell_text

                        # Apply bold for <th> or <strong>
                        if cell.name == 'th' or cell.find(['strong', 'b']):
                            r_bold = OxmlElement('w:b')
                            r.append(r_bold)

                        # Apply italic for <em> or <i>
                        if cell.find(['em', 'i']):
                            r_italic = OxmlElement('w:i')
                            r.append(r_italic)

                        r.append(t)
                        p.append(r)
                        tc.append(p)
                        tr.append(tc)  # Add cell to row

                    tbl.append(tr)  # Add row to table

                header_footer._element.append(tbl)

            except Exception as e:
                print(f"Warning: Could not add table to header/footer: {e}")

        elif element.name == 'img':
            try:
                src = element.get('src', '')
                if src.startswith('data:image'):
                    import base64
                    import io
                    from docx.shared import Inches

                    if 'base64,' in src:
                        header, encoded = src.split('base64,', 1)
                        image_data = base64.b64decode(encoded)
                        img_stream = io.BytesIO(image_data)
                        paragraph = header_footer.add_paragraph()
                        run = paragraph.add_run()
                        run.add_picture(img_stream, width=Inches(1))
            except Exception as e:
                print(f"Warning: Could not add image to header/footer: {e}")


@app.post("/convert-html-to-docx")
async def convert_html_to_docx(data: dict, background_tasks: BackgroundTasks):
    return DocxConverter.convert_html_to_docx(data, background_tasks)


def safe_remove(path: str):
    """Safely remove file after response."""
    try:
        if os.path.exists(path):
            os.remove(path)
    except:
        pass


def extract_images_from_paragraph(para, doc):
    """Extract images from a paragraph"""
    images_html = []

    for run in para.runs:
        if run._element.find('.//w:drawing', namespaces=run._element.nsmap) is not None:
            # This run contains a drawing (likely an image)
            blips = run._element.findall('.//a:blip', namespaces={
                'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'
            })

            for blip in blips:
                rId = blip.get(
                    '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                if rId:
                    image_part = doc.part.related_parts[rId]
                    image_data = image_part.blob

                    # Convert to base64
                    image_base64 = base64.b64encode(image_data).decode('utf-8')
                    images_html.append(
                        f'<img src="data:image/png;base64,{image_base64}" style="max-width:100%;"/>')

    return images_html


def table_to_html(table):
    """Convert a table to HTML"""
    html = ['<table border="1" style="width:100%; border-collapse:collapse;">']

    for row in table.rows:
        html.append('<tr>')
        for cell in row.cells:
            cell_content = []
            for para in cell.paragraphs:
                cell_content.append(paragraph_to_html(para))
            html.append(
                f'<td style="border:1px solid #ccc; padding:8px;">{"".join(cell_content)}</td>')
        html.append('</tr>')

    html.append('</table>')
    return ''.join(html)


def extract_images_from_paragraph(paragraph, doc):
    """Extract images from a paragraph (handles both DrawingML and VML)"""
    images = []
    element = paragraph._element

    # === 1. DrawingML Images: <a:blip r:embed="rIdX"> ===
    blips = element.xpath(
        './/*[namespace-uri()="http://schemas.openxmlformats.org/drawingml/2006/main" and local-name()="blip"]'
    )
    for blip in blips:
        embed_id = None
        for attr_full_name in blip.attrib:
            local_attr = attr_full_name.split('}')[-1]
            if local_attr == 'embed' or local_attr == 'id':
                embed_id = blip.get(attr_full_name)
                break
        if not embed_id:
            continue

        try:
            if embed_id in doc.part.related_parts:
                image_part = doc.part.related_parts[embed_id]
                image_data = image_part.blob
                image_type = image_part.content_type.split('/')[-1]
                if image_type.startswith('jpeg'):
                    image_type = 'jpg'
                base64_image = base64.b64encode(image_data).decode('utf-8')
                img_tag = (
                    f'<img src="data:image/{image_type};base64,{base64_image}" '
                    f'style="max-width: 100%; height: auto; margin: 5px 0;">'
                )
                images.append(img_tag)
        except Exception:
            pass

    # === 2. VML Images: <v:shape><v:imagedata r:id="rIdX"/> ===
    v_shapes = element.xpath(
        './/*[namespace-uri()="urn:schemas-microsoft-com:vml" and local-name()="shape"]'
    )
    for shape in v_shapes:
        imagedatas = shape.xpath(
            './/*[namespace-uri()="urn:schemas-microsoft-com:vml" and local-name()="imagedata"]'
        )
        if not imagedatas:
            continue
        imagedata = imagedatas[0]
        embed_id = None
        for attr_full_name in imagedata.attrib:
            local_attr = attr_full_name.split('}')[-1]
            if local_attr == 'id' or local_attr == 'relationId':
                embed_id = imagedata.get(attr_full_name)
                break
        if not embed_id:
            continue

        try:
            if embed_id in doc.part.related_parts:
                image_part = doc.part.related_parts[embed_id]
                image_data = image_part.blob
                image_type = image_part.content_type.split('/')[-1]
                if image_type.startswith('jpeg'):
                    image_type = 'jpg'
                base64_image = base64.b64encode(image_data).decode('utf-8')
                img_tag = (
                    f'<img src="data:image/{image_type};base64,{base64_image}" '
                    f'style="max-width: 100%; height: auto; margin: 5px 0;">'
                )
                images.append(img_tag)
        except Exception:
            pass

    return images


@app.post("/split-docx")
async def api_split_docx(file: UploadFile = File(...)):
    return await split_docx(file)


@app.post("/split-document")
async def api_split_document(file: UploadFile = File(...)):
    """
    Universal document splitter — accepts .docx, .pdf, .txt, .rtf,
    .html, .htm, .md, .odt, .pptx, .xlsx and converts to DOCX first.
    """
    from services.process_doc import convert_to_docx as _convert_to_docx
    import tempfile

    orig_name = file.filename or "document"
    ext = os.path.splitext(orig_name)[1].lower()

    SUPPORTED = {".pdf", ".docx", ".doc", ".txt", ".rtf",
                 ".html", ".htm", ".md", ".odt", ".pptx", ".xlsx"}
    if ext not in SUPPORTED:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file type: {ext}. Supported: {', '.join(sorted(SUPPORTED))}"
        )

    # Save uploaded file to a temp location
    suffix = ext
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp_in:
        tmp_in.write(await file.read())
        tmp_in_path = tmp_in.name

    try:
        if ext == ".docx":
            # Re-wrap as UploadFile-compatible for split_docx
            from fastapi import UploadFile as _UF
            import io
            with open(tmp_in_path, "rb") as f_in:
                content = f_in.read()

            fake_file = _UF(
                filename=orig_name,
                file=io.BytesIO(content)
            )
            return await split_docx(fake_file)

        else:
            # Convert to DOCX first, then split
            with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp_docx:
                tmp_docx_path = tmp_docx.name

            try:
                _convert_to_docx(tmp_in_path, tmp_docx_path, ext)
            except Exception as conv_err:
                raise HTTPException(
                    status_code=500,
                    detail=f"Conversion from {ext} failed: {str(conv_err)}"
                )

            # Now split the converted DOCX
            from fastapi import UploadFile as _UF
            import io
            with open(tmp_docx_path, "rb") as f_docx:
                content = f_docx.read()

            fake_file = _UF(
                filename=orig_name.replace(ext, ".docx"),
                file=io.BytesIO(content)
            )
            result = await split_docx(fake_file)

            if os.path.exists(tmp_docx_path):
                os.remove(tmp_docx_path)

            return result

    finally:
        if os.path.exists(tmp_in_path):
            os.remove(tmp_in_path)

def extract_heading_level(text: str, paragraph) -> str:
    """Extract heading level from text or style"""
    # Try to extract from numbering pattern
    match = re.match(r'^(\d+(\.\d+)*)', text)
    if match:
        return match.group(1)

    # Try to extract from style name
    if paragraph.style and paragraph.style.name:
        style_name = paragraph.style.name.lower()
        if 'heading 1' in style_name:
            return '1'
        elif 'heading 2' in style_name:
            return '2'
        elif 'heading 3' in style_name:
            return '3'
        elif 'heading 4' in style_name:
            return '4'
        elif 'heading 5' in style_name:
            return '5'
        elif 'heading 6' in style_name:
            return '6'

    # Default level
    return '1.0'


def table_to_html(table):
    """Convert table to HTML with better formatting"""
    html = ['<table style="border-collapse: collapse; width: 100%;">']

    for row in table.rows:
        html.append('<tr>')
        for cell in row.cells:
            cell_text = cell.text.strip()
            # Check if this is a header row (first row or bold text)
            is_header = (row == table.rows[0] or
                         any(run.bold for run in cell.paragraphs[0].runs) if cell.paragraphs else False)

            tag = 'th' if is_header else 'td'
            html.append(
                f'<{tag} style="border: 1px solid #ddd; padding: 8px;">{cell_text}</{tag}>')
        html.append('</tr>')

    html.append('</table>')
    return ''.join(html)


@app.post("/split-pdf")
async def split_pdf(file: UploadFile = File(...)):
    """
    Accepts a PDF upload, converts it to DOCX,
    extracts sections based on headings (with improved detection),
    and returns both the full HTML for CKEditor and an array of sections.
    """
    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(
            status_code=400, detail="Only .pdf files are allowed")

    # Save uploaded PDF temporarily
    temp_pdf_path = f"temp_{file.filename}"
    with open(temp_pdf_path, "wb") as f:
        f.write(await file.read())

    # Convert PDF -> DOCX
    temp_docx_path = temp_pdf_path.replace(".pdf", ".docx")

    sections = []
    current_section = None
    current_content = []
    try:
        converter = Converter(temp_pdf_path)
        converter.convert(temp_docx_path, start=0, end=None)
        converter.close()
    except Exception as e:
        if os.path.exists(temp_pdf_path):
            os.remove(temp_pdf_path)
        raise HTTPException(
            status_code=500, detail=f"PDF to DOCX conversion failed: {str(e)}")

    # Helper function to detect heading styles (improved)
    def is_heading_style(style_name: str, para=None) -> bool:
        """Return True if the paragraph is likely a heading (PDF-specific detection)"""
        # 1) Standard Word heading styles
        if style_name and "heading" in style_name.lower() and any(d in style_name for d in "123"):
            return True

        # 2) Bold + short text (common in PDF converted docs)
        if para:
            text = para.text.strip()
            if text and len(text) < 80:  # keep short bold paragraphs
                if any(run.bold for run in para.runs):
                    return True

        # 3) Numbered headings pattern (e.g., "1.0 Introduction")
        if para:
            import re
            if re.match(r"^\d+(\.\d+)*\s+\S+", para.text.strip()):
                return True

        return False

    # Parse DOCX and extract sections
    try:
        doc = Document(temp_docx_path)
        sections = []
        current_section = None
        current_content = []

        def para_to_html(para):
            return paragraph_to_html(para)  # reuse your existing helper

        # Iterate through paragraphs to build sections
        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                if current_section:
                    current_content.append("<p><br/></p>")
                continue

            if is_heading_style(para.style.name if para.style else "", para):
                # Close previous section
                if current_section:
                    current_section["content"] = "".join(current_content)
                    sections.append(current_section)

                clean_title = re.sub(r"[\s.…]*\d+$", "", text).strip()
                current_section = {
                    "heading": clean_title,
                    "content": f"<h2>{clean_title}</h2>"
                }
                current_content = [f"<h2>{clean_title}</h2>"]
            else:
                if current_section:
                    current_content.append(para_to_html(para))

        # Push last section
        if current_section:
            current_section["content"] = "".join(current_content)
            sections.append(current_section)

        # Build full HTML for CKEditor
        html_parts = []
        for para in doc.paragraphs:
            if is_heading_style(para.style.name if para.style else "", para):
                html_parts.append(f"<h2>{para.text}</h2>")
            else:
                html_parts.append(para_to_html(para))
        html_content = "".join(html_parts)

        return JSONResponse({"html": html_content, "sections": sections})

    finally:
        # Cleanup temp files
        if os.path.exists(temp_pdf_path):
            os.remove(temp_pdf_path)
        if os.path.exists(temp_docx_path):
            os.remove(temp_docx_path)


# @app.post("/convert-docx-to-pdf")
# async def convert_docx_to_pdf(file: UploadFile = File(...)):
#     if not file.filename.lower().endswith(".docx"):
#         raise HTTPException(
#             status_code=400, detail="Only .docx files are allowed")

#     file_id = str(uuid.uuid4())
#     input_path = os.path.join(UPLOAD_DIR, f"{file_id}_{file.filename}")
#     output_filename = f"{os.path.splitext(file.filename)[0]}.pdf"
#     output_path = os.path.join(OUTPUT_DIR, output_filename)

#     with open(input_path, "wb") as f:
#         content = await file.read()
#         f.write(content)

#     try:
#         convert(input_path, output_path)

#         if os.path.exists(input_path):
#             os.remove(input_path)

#         if not os.path.exists(output_path):
#             raise HTTPException(status_code=500, detail="PDF was not created")

#         return FileResponse(
#             path=output_path,
#             media_type="application/pdf",
#             filename=output_filename
#         )

#     except Exception as e:
#         if os.path.exists(input_path):
#             os.remove(input_path)
#         raise HTTPException(
#             status_code=500, detail=f"Conversion failed: {str(e)}")

@app.get("/health")
def health_check():
    return {"status": "healthy", "timestamp": datetime.now()}

@app.get("/")
def root():
    return {"message": "API is running"}

