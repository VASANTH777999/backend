# docx_processor.py
import io
import subprocess
import os
import tempfile
from fastapi import HTTPException, UploadFile
from typing import Dict, List
from bs4 import BeautifulSoup
from docx import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import base64
import re
import zipfile
import xml.etree.ElementTree as ET
import shutil

# -------------------------------
# Image Sanitization Pre-processor
# -------------------------------


def sanitize_docx_images(docx_path: str) -> str:
    """
    Pre-processes a DOCX file to convert WMF/EMF images to PNG, making them
    compatible with pandoc.
    Returns the path to the new, sanitized DOCX file.
    """
    print(f"[Sanitizer] Starting image sanitization for: {docx_path}")
    temp_dir = tempfile.mkdtemp(prefix="docx_sanitize_")
    sanitized_docx_path = os.path.join(temp_dir, "sanitized.docx")

    try:
        # 1. Unzip the DOCX file
        with zipfile.ZipFile(docx_path, 'r') as zip_ref:
            zip_ref.extractall(temp_dir)

        media_dir = os.path.join(temp_dir, 'word', 'media')
        if not os.path.exists(media_dir):
            print("[Sanitizer] No media directory found. Nothing to sanitize.")
            return docx_path

        print(f"[Sanitizer] Found media directory: {media_dir}")

        # 2. Convert EMF/WMF images
        image_conversions = {}
        for filename in os.listdir(media_dir):
            lower_filename = filename.lower()
            if lower_filename.endswith(('.wmf', '.emf')):
                print(f"[Sanitizer] Found EMF/WMF image: {filename}")
                original_path = os.path.join(media_dir, filename)     
                # Try Inkscape first (SVG)
                svg_filename = os.path.splitext(filename)[0] + '.svg'
                svg_path = os.path.join(media_dir, svg_filename)
                converted = False
                new_filename = None
                try:
                    convert_metafile_to_svg_inkscape(original_path, svg_path)
                    print(f"[Sanitizer] Successfully converted {filename} to SVG using Inkscape")
                    new_filename = svg_filename
                    converted = True
                except Exception as e:
                    print(f"[Sanitizer] Inkscape failed, trying PowerShell: {e}")
                    
                    # Fallback to PowerShell (PNG)
                    png_filename = os.path.splitext(filename)[0] + '.png'
                    png_path = os.path.join(media_dir, png_filename)
                    try:
                        convert_metafile_to_png_powershell(original_path, png_path)
                        print(f"[Sanitizer] Successfully converted {filename} to PNG using PowerShell")
                        new_filename = png_filename
                        converted = True
                    except Exception as ps_e:
                        print(f"[Sanitizer] ERROR: Both converters failed for {filename}: {ps_e}")

                if converted and new_filename:
                    image_conversions[filename] = new_filename

        if not image_conversions:
            print("[Sanitizer] No images were converted. Returning original document.")
            shutil.rmtree(temp_dir)
            return docx_path

        print(f"[Sanitizer] Converted images mapping: {image_conversions}")

        # 3. Update relationships XML
        rels_dir = os.path.join(temp_dir, 'word', '_rels')
        if os.path.exists(rels_dir):
            for rels_filename in os.listdir(rels_dir):
                if rels_filename.endswith('.rels'):
                    rels_path = os.path.join(rels_dir, rels_filename)
                    tree = ET.parse(rels_path)
                    root = tree.getroot()
                    ns = {'r': 'http://schemas.openxmlformats.org/package/2006/relationships'}

                    changed = False
                    for rel in root.findall('r:Relationship', ns):
                        target = rel.get('Target')
                        if target:
                            filename_only = os.path.basename(target)
                            if filename_only in image_conversions:
                                new_target = target.replace(filename_only, image_conversions[filename_only])
                                rel.set('Target', new_target)
                                changed = True
                    if changed:
                        tree.write(rels_path)

        # 3.5 Update [Content_Types].xml and remove old images
        content_types_path = os.path.join(temp_dir, '[Content_Types].xml')
        if os.path.exists(content_types_path):
            ET.register_namespace('', "http://schemas.openxmlformats.org/package/2006/content-types")
            tree = ET.parse(content_types_path)
            root = tree.getroot()
            ns_ct = '{http://schemas.openxmlformats.org/package/2006/content-types}'

            # Add potential content types
            extensions_needed = set(os.path.splitext(f)[1].lstrip('.').lower() for f in image_conversions.values())
            for ext in extensions_needed:
                if not any(elem.get('Extension') == ext for elem in root.findall(f'{ns_ct}Default')):
                    mime = 'image/svg+xml' if ext == 'svg' else 'image/png'
                    ET.SubElement(root, f'{ns_ct}Default', Extension=ext, ContentType=mime)

            # Remove old image files and their content types if no longer used
            for old_image in image_conversions:
                ext = os.path.splitext(old_image)[1].lstrip('.').lower()
                try:
                    os.remove(os.path.join(media_dir, old_image))
                except: pass

                if not any(f.lower().endswith(f'.{ext}') for f in os.listdir(media_dir)):
                    for elem in root.findall(f'{ns_ct}Default[@Extension="{ext}"]'):
                        root.remove(elem)

            tree.write(content_types_path, xml_declaration=True, encoding='UTF-8')

        # 4. Re-zip the DOCX
        print("[Sanitizer] Re-zipping sanitized DOCX file...")
        with zipfile.ZipFile(sanitized_docx_path, 'w', zipfile.ZIP_DEFLATED) as zip_out:
            for root, _, files in os.walk(temp_dir):
                for file in files:
                    file_path = os.path.join(root, file)
                    if file_path == sanitized_docx_path:
                        continue  # Don't add the archive to itself
                    arcname = os.path.relpath(file_path, temp_dir)
                    zip_out.write(file_path, arcname)

        print(
            f"[Sanitizer] Successfully created sanitized file: {sanitized_docx_path}")
        return sanitized_docx_path

    except Exception as e:
        print(f"[Sanitizer] FATAL ERROR in sanitization process: {e}")
        print("[Sanitizer] Falling back to original document.")
        if os.path.exists(temp_dir):
            shutil.rmtree(temp_dir)
        return docx_path


# Extract abbreviation tables with formatting and alignment
def extract_table_structured(table):
    """
    Extracts a table as a list of rows, each row is a list of cell dicts:
    {
        "text": cell text,
        "bold": True/False,
        "italic": True/False,
        "underline": True/False,
        "alignment": "center"/"left"/"right"/"justify",
        "header": True/False
    }
    """
    table_data = []
    for row_idx, row in enumerate(table.rows):
        row_data = []
        for col_idx, cell in enumerate(row.cells):
            # Extract alignment from the first paragraph in the cell.
            # Default to 'left' if no paragraphs or alignment is found.
            alignment = "left"
            if cell.paragraphs:
                alignment = extract_paragraph_alignment(cell.paragraphs[0]) or "left"

            cell_info = {
                "text": cell.text.strip(),
                "bold": any(run.bold for para in cell.paragraphs for run in para.runs),
                "italic": any(run.italic for para in cell.paragraphs for run in para.runs),
                "underline": any(run.underline for para in cell.paragraphs for run in para.runs),
                "alignment": alignment,
                "header": row_idx == 0
            }
            row_data.append(cell_info)
        table_data.append(row_data)
    return table_data


def extract_table_details(docx_path):
    """
    Extract table background colors and basic info from DOCX
    """
    from docx import Document
    from docx.oxml.ns import qn
    try:
        doc = Document(docx_path)
        tables_info = []
        
        for table in doc.tables:
            table_info = []
            for row_idx, row in enumerate(table.rows):
                row_info = []
                for cell_idx, cell in enumerate(row.cells):
                    # Extract background color
                    bg_color = None
                    tcPr = cell._tc.get_or_add_tcPr()
                    shd = tcPr.find(qn('w:shd'))
                    if shd is not None:
                        bg_color = shd.get(qn('w:fill'))
                        if bg_color == 'auto':
                            bg_color = None
                        elif bg_color and not bg_color.startswith('#'):
                            bg_color = f"#{bg_color}"
                    
                    row_info.append({
                        'bg_color': bg_color,
                        'text': cell.text.strip()
                    })
                table_info.append(row_info)
            tables_info.append(table_info)
        return tables_info
    except Exception as e:
        print(f"Error extracting table details: {e}")
        return []

def apply_table_styles_to_html(html_content, tables_info):
    """
    Apply extracted table styles (background colors) to Pandoc HTML
    """
    if not tables_info:
        return html_content
        
    soup = BeautifulSoup(html_content, "html.parser")
    html_tables = soup.find_all('table')
    
    for i, html_table in enumerate(html_tables):
        if i >= len(tables_info):
            break
            
        orig_table = tables_info[i]
        html_rows = html_table.find_all('tr')
        
        for r_idx, html_row in enumerate(html_rows):
            if r_idx >= len(orig_table):
                break
                
            orig_row = orig_table[r_idx]
            html_cells = html_row.find_all(['td', 'th'])
            
            for c_idx, html_cell in enumerate(html_cells):
                if c_idx >= len(orig_row):
                    break
                    
                orig_cell = orig_row[c_idx]
                if orig_cell['bg_color']:
                    # Apply background color to cell
                    current_style = html_cell.get('style', '')
                    if 'background-color' not in current_style:
                        if current_style and not current_style.endswith(';'):
                            current_style += ';'
                        html_cell['style'] = f"{current_style} background-color: {orig_cell['bg_color']};"

    return str(soup)

def extract_all_tables_structured(docx_path):
    """
    Extracts all tables from a DOCX file as structured lists.
    Returns a list of tables, each table is a list of rows (see extract_table_structured).
    """
    from docx import Document
    doc = Document(docx_path)
    tables_structured = []
    for table in doc.tables:
        tables_structured.append(extract_table_structured(table))
    return tables_structured


def extract_abbreviation_tables(docx_path):
    """
    Extracts all tables and returns only those likely to be abbreviation lists
    (by checking for 'Abbreviation' and 'Description' in header row).
    """
    tables = extract_all_tables_structured(docx_path)
    abbreviation_tables = []
    for table in tables:
        if table and len(table[0]) >= 2:
            header_texts = [cell["text"].lower() for cell in table[0]]
            if "abbreviation" in header_texts[0] and "description" in header_texts[1]:
                abbreviation_tables.append(table)
    return abbreviation_tables


def convert_metafile_to_svg_inkscape(input_file_path, output_svg_path):
    """
    Converts a WMF or EMF file to SVG using Inkscape.
    Requires Inkscape to be installed and accessible via system PATH or standard folders.
    """
    if not os.path.exists(input_file_path):
        raise FileNotFoundError(f"Input file '{input_file_path}' not found.")

    # Determine the Inkscape executable name based on OS
    inkscape_executable = "inkscape"
    if os.name == 'nt':  # For Windows
        inkscape_executable = "inkscape.exe"
        # Try to find Inkscape in common locations if not in PATH
        common_paths = [
            r"C:\Program Files\Inkscape\bin\inkscape.exe",
            r"C:\Program Files\Inkscape\inkscape.exe",
            r"C:\Program Files (x86)\Inkscape\bin\inkscape.exe",
            r"C:\Program Files (x86)\Inkscape\inkscape.exe"
        ]
        
        from shutil import which
        if which(inkscape_executable) is None:
            for path in common_paths:
                if os.path.exists(path):
                    inkscape_executable = path
                    break

    try:
        command = [
            inkscape_executable,
            input_file_path,
            f"--export-filename={output_svg_path}",
            "--export-type=svg"
        ]

        result = subprocess.run(
            command, capture_output=True, text=True, check=True)

    except FileNotFoundError:
        raise FileNotFoundError(
            f"Inkscape executable '{inkscape_executable}' not found.")
    except subprocess.CalledProcessError as e:
        raise RuntimeError(
            f"Error during Inkscape conversion: {e.stderr}")
    except Exception as e:
        raise RuntimeError(
            f"An unexpected error occurred during Inkscape conversion: {e}")


def convert_metafile_to_png_powershell(input_file_path, output_png_path):
    """
    Converts a WMF or EMF file to PNG using built-in Windows features via PowerShell.
    No extra installation required on Windows.
    """
    if not os.path.exists(input_file_path):
        raise FileNotFoundError(f"Input file '{input_file_path}' not found.")

    # PowerShell script to perform conversion using System.Drawing
    ps_script = f"""
    Add-Type -AssemblyName System.Drawing
    $inputPath = "{input_file_path}"
    $outputPath = "{output_png_path}"
    $img = [System.Drawing.Image]::FromFile($inputPath)
    $img.Save($outputPath, [System.Drawing.Imaging.ImageFormat]::Png)
    $img.Dispose()
    """

    try:
        command = ["powershell", "-Command", ps_script]
        result = subprocess.run(command, capture_output=True, text=True, check=True)
        if not os.path.exists(output_png_path):
            raise RuntimeError("PowerShell conversion failed to produce output file.")
    except Exception as e:
        raise RuntimeError(f"PowerShell conversion failed: {str(e)}")


# -------------------------------
# Header Extraction via python-docx
# -------------------------------


def extract_paragraph_alignment(paragraph):
    """
    Extract alignment from a paragraph and return appropriate CSS value
    """
    if hasattr(paragraph, 'alignment') and paragraph.alignment:
        if paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER:
            return "center"
        elif paragraph.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
            return "right"
        elif paragraph.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
            return "justify"
        elif paragraph.alignment == WD_ALIGN_PARAGRAPH.LEFT:
            return "left"
        elif paragraph.alignment == WD_ALIGN_PARAGRAPH.DISTRIBUTE:
            return "justify"  # Treat distribute as justify

    try:
        pPr = paragraph._element.pPr
        if pPr is not None:
            jc = pPr.find(qn('w:jc'))
            if jc is not None:
                align_val = jc.get(qn('w:val'))
                if align_val == 'center':
                    return "center"
                elif align_val == 'right':
                    return "right"
                elif align_val == 'both':
                    return "justify"
                elif align_val == 'left':
                    return "left"
    except:
        pass

    return "left"  # Default alignment


def extract_images_from_paragraph(paragraph, doc):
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
            images.append('<span style="color:red;">[ImgErr]</span>')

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
            images.append('<span style="color:red;">[VML Img]</span>')

    return images


def _border_xml_to_css(border_element):
    val = border_element.get(qn("w:val"), "single")
    sz = int(border_element.get(qn("w:sz"), "4"))
    space = border_element.get(qn("w:space"), "1")
    color = border_element.get(qn("w:color"), "000000")

    thickness = round(sz / 8 * 1.33, 1)
    style_map = {
        "nil": "none", "none": "none", "single": "solid", "dashSmallGap": "dashed",
        "dotDash": "dotted", "dotDotDash": "dotted", "double": "double",
        "thick": "solid", "dotted": "dotted", "dashed": "dashed"
    }
    css_style = style_map.get(val, "solid")

    if css_style == "none":
        return None

    if color == "auto":
        color = "000000"
    color = f"#{color}" if len(color) == 6 else "#000000"

    return f"border: 0; border-bottom: {thickness}px {css_style} {color}; margin: 2px 0; height: 0;"


def detect_header_footer_border(header_footer, doc):
    from docx.oxml.ns import qn
    for paragraph in header_footer.paragraphs:
        p_elm = paragraph._element
        p_pr = p_elm.get_or_add_pPr()
        p_bdr = p_pr.find(qn("w:pBdr"))
        if p_bdr is not None:
            bottom = p_bdr.find(qn("w:bottom"))
            if bottom is not None:
                return _border_xml_to_css(bottom)

    for section in doc.sections:
        hf_pairs = [
            (section.header, "default"),
            (section.first_page_header, "first"),
            (getattr(section, 'even_page_header', None), "even")
        ]
        for hf, _ in hf_pairs:
            if hf is not None and hf.part == header_footer.part:
                sect_pr = section._sectPr
                if sect_pr is not None:
                    for hdr_ref in sect_pr.xpath(".//w:headerReference"):
                        if hdr_ref.get(qn("r:id")) in header_footer.part.rels:
                            hdr = hdr_ref.getparent()
                            bdr = hdr.find(qn("w:bdr"))
                            if bdr is not None:
                                bottom = bdr.find(qn("w:bottom"))
                                if bottom is not None:
                                    return _border_xml_to_css(bottom)
                break
    return None


def extract_direct_images_from_header(header_element, doc):
    images = []
    for blip in header_element.xpath('.//*[local-name()="blip"]'):
        embed_id = None
        for attr_full_name in blip.attrib:
            local_attr = attr_full_name.split('}')[-1]
            if local_attr == 'embed' or local_attr == 'id':
                embed_id = blip.get(attr_full_name)
                break
        if not embed_id:
            continue

        try:
            image_part = doc.part.related_parts[embed_id]
            image_data = image_part.blob
            image_type = image_part.content_type.split('/')[-1]
            if image_type.startswith('jpeg'):
                image_type = 'jpg'
            base64_image = base64.b64encode(image_data).decode('utf-8')
            align = "left"
            parent = blip.getparent()
            if "right" in str(parent.get(qn("w:align"), "")).lower():
                align = "right"
            elif "center" in str(parent.get(qn("w:align"), "")).lower():
                align = "center"
            img_tag = (
                f'<img src="data:image/{image_type};base64,{base64_image}" '
                f'style="max-width: 100%; height: auto; margin: 5px 0; float: {align};">'
            )
            images.append(img_tag)
        except Exception:
            images.append('<span style="color:red;">[ImgErr]</span>')
    return images


def extract_header_footer_content(header_footer, doc):
    content = []
    direct_images = extract_direct_images_from_header(
        header_footer._element, doc)
    content.extend(direct_images)

    for paragraph in header_footer.paragraphs:
        if paragraph.text.strip():
            formatted_runs = []
            for run in paragraph.runs:
                run_text = run.text
                if not run_text:
                    continue
                if run.bold:
                    run_text = f"<strong>{run_text}</strong>"
                if run.italic:
                    run_text = f"<em>{run_text}</em>"
                if run.underline:
                    run_text = f"<u>{run_text}</u>"
                if run.font.superscript:
                    run_text = f"<sup>{run_text}</sup>"
                elif run.font.subscript:
                    run_text = f"<sub>{run_text}</sub>"
                formatted_runs.append(run_text)
            p_style = extract_paragraph_alignment(paragraph)
            paragraph_html = f'<p style="text-align: {p_style}; margin: 4px 0;">{"".join(formatted_runs)}</p>'
            content.append(paragraph_html)
        content.extend(extract_images_from_paragraph(paragraph, doc))

    for table in header_footer.tables:
        content.append(process_table(table, doc))

    border_html = ""
    if content:
        border_style = detect_header_footer_border(header_footer, doc)
        if border_style:
            border_html = f'<hr style="{border_style}" />'

    return "".join(content) + border_html


def process_table(table, doc=None):
    from docx.oxml.ns import qn
    from bs4 import BeautifulSoup

    def get_grid_columns():
        tbl = table._element
        grid = tbl.find(qn("w:tblGrid"))
        if grid is not None:
            return len(grid.findall(qn("w:gridCol")))
        return None

    def count_columns():
        max_cols = 0
        for row in table.rows:
            total = 0
            for cell in row.cells:
                tc_pr = cell._element.tcPr
                if tc_pr is not None:
                    gs = tc_pr.find(qn("w:gridSpan"))
                    if gs is not None:
                        try:
                            total += int(gs.get(qn("w:val")))
                        except (ValueError, TypeError):
                            total += 1
                    else:
                        total += 1
                else:
                    total += 1
            max_cols = max(max_cols, total)
        return max_cols

    num_cols = get_grid_columns() or count_columns()
    n_rows = len(table.rows)
    occupied = [[False] * num_cols for _ in range(n_rows)]

    def get_cell_spans(cell):
        colspan = 1
        rowspan = 1
        tc_pr = cell._element.tcPr
        if tc_pr is None:
            return rowspan, colspan

        gs = tc_pr.find(qn("w:gridSpan"))
        if gs is not None:
            try:
                colspan = int(gs.get(qn("w:val")))
            except (ValueError, TypeError):
                colspan = 1

        vm = tc_pr.find(qn("w:vMerge"))
        if vm is not None:
            val = vm.get(qn("w:val"), "restart")
            if val == "restart":
                current_row_idx = cell._parent.row_idx
                table_rows = cell._parent._parent.rows
                for r_idx in range(current_row_idx + 1, len(table_rows)):
                    try:
                        other_cell = table_rows[r_idx].cells[cell._element.getparent(
                        ).getparent().index(cell._element)]
                        other_tc_pr = other_cell._element.tcPr
                        if other_tc_pr is not None:
                            other_vm = other_tc_pr.find(qn("w:vMerge"))
                            if other_vm is not None and other_vm.get(qn("w:val"), "") == "continue":
                                rowspan += 1
                            else:
                                break
                        else:
                            break
                    except (IndexError, AttributeError):
                        break
            elif val == "continue":
                rowspan = 0
        return rowspan, colspan

    def extract_cell_content(cell):
        nonlocal doc
        content_parts = []

        # Get cell alignment
        cell_alignment = "left"
        try:
            tc_pr = cell._element.tcPr
            if tc_pr is not None:
                jc = tc_pr.find(qn('w:jc'))
                if jc is not None:
                    align_val = jc.get(qn('w:val'))
                    if align_val == 'center':
                        cell_alignment = "center"
                    elif align_val == 'right':
                        cell_alignment = "right"
                    elif align_val == 'both':
                        cell_alignment = "justify"
        except:
            pass

        for paragraph in cell.paragraphs:
            para_text = ""
            # Get paragraph alignment (overrides cell alignment if specified)
            align = extract_paragraph_alignment(paragraph) or cell_alignment

            for run in paragraph.runs:
                run_text = run.text
                if not run_text:
                    continue
                if run.bold:
                    run_text = f"<strong>{run_text}</strong>"
                if run.italic:
                    run_text = f"<em>{run_text}</em>"
                if run.underline:
                    run_text = f"<u>{run_text}</u>"
                if run.font.superscript:
                    run_text = f"<sup>{run_text}</sup>"
                elif run.font.subscript:
                    run_text = f"<sub>{run_text}</sub>"
                para_text += run_text

            if para_text:
                content_parts.append(
                    f'<p style="margin: 2px 0; text-align: {align};">{para_text}</p>')

            content_parts.extend(extract_images_from_paragraph(paragraph, doc))

        for nested_table in cell.tables:
            content_parts.append(process_table(nested_table, doc))

        return "".join(content_parts)
    html_rows = []
    for row_idx, row in enumerate(table.rows):
        row._element.row_idx = row_idx
        html_cells = []
        col_idx = 0
        for cell in row.cells:
            while col_idx < num_cols and occupied[row_idx][col_idx]:
                col_idx += 1
            if col_idx >= num_cols:
                break
            rowspan, colspan = get_cell_spans(cell)
            if rowspan == 0:
                col_idx += 1
                continue
            for r in range(row_idx, min(row_idx + rowspan, n_rows)):
                for c in range(col_idx, min(col_idx + colspan, num_cols)):
                    occupied[r][c] = True
            inner_html = extract_cell_content(cell)
            tag = "td"
            attrs = []
            if rowspan > 1:
                attrs.append(f'rowspan="{rowspan}"')
            if colspan > 1:
                attrs.append(f'colspan="{colspan}"')
            style = 'border: 1px solid #000; padding: 6px; vertical-align: top;'
            attrs.append(f'style="{style}"')
            html_cells.append(f"<{tag} {' '.join(attrs)}>{inner_html}</{tag}>")
            col_idx += colspan
        while col_idx < num_cols:
            if not occupied[row_idx][col_idx]:
                html_cells.append(
                    '<td style="border: 1px solid #000; padding: 6px;"></td>')
            col_idx += 1
        html_rows.append(f"<tr>{''.join(html_cells)}</tr>")
    return (
        '<table border="1" style="width: 100%; border-collapse: collapse; '
        'font-size: 14px; font-family: Arial, sans-serif; table-layout: fixed;">'
        + ''.join(html_rows) +
        '</table>'
    )

# -------------------------------
# TOC Protection
# -------------------------------

def protect_toc_lines(html_content: str) -> str:
    soup = BeautifulSoup(html_content, "html.parser")
    toc_pattern = re.compile(r'^(\d+\.\d+.*?)(\.{2,})\s*(\d+)\s*$', re.MULTILINE)

    for p in soup.find_all("p"):
        text = p.get_text(strip=False)
        if not text.strip():
            continue

        match = toc_pattern.search(text)
        if match:
            heading_text = match.group(1)
            dots = match.group(2)
            page_num = match.group(3)
            formatted_toc = f'{heading_text}{dots} {page_num}'

            # Preserve original alignment
            original_style = p.get('style', '')
            alignment = 'center'  # Default TOC alignment is typically center
            if 'text-align:' in original_style:
                # Extract existing alignment
                align_match = re.search(r'text-align\s*:\s*([^;]+)', original_style)
                if align_match:
                    alignment = align_match.group(1).strip()

            if p.a:
                p.a.string = formatted_toc
            else:
                p.string = formatted_toc

            wrapper = soup.new_tag("div", **{
                "class": "toc-entry",
                "data-preserve": "true",
                "style": f"font-family: monospace; white-space: pre; text-align: {alignment};"
            })
            p.wrap(wrapper)

    return str(soup)
# -------------------------------
# Helper Functions for Section Splitting
# -------------------------------

def has_meaningful_content(content_list):
    """Check if list contains meaningful text or images."""
    for item in content_list:
        if isinstance(item, str):
            item_soup = BeautifulSoup(item, "html.parser")
            text = item_soup.get_text(strip=True)
            if text and re.search(r'\w', text):
                return True
            if item_soup.find('img'):
                return True
        elif hasattr(item, 'name'):
            text = item.get_text(strip=True)
            if text and re.search(r'\w', text):
                return True
            if item.find('img'):
                return True
    return False


def group_figures_and_tables(html_content: str) -> str:
    """
    Finds captions for tables and figures and groups them using <figure> and <figcaption>.
    This helps to keep captions and their corresponding elements together.
    """
    soup = BeautifulSoup(html_content, "html.parser")
    body = soup.body
    if not body:
        return html_content

    # Find all paragraphs that could be captions
    for p in body.find_all('p'):
        # Already processed?
        if p.parent.name in ['figure', 'figcaption']:
            continue

        text = p.get_text(strip=True)
        is_table_caption = re.match(r'^\s*table\s+\d+', text, re.IGNORECASE)
        is_figure_caption = re.match(r'^\s*figure\s+\d+', text, re.IGNORECASE)

        if not (is_table_caption or is_figure_caption):
            continue

        # It's a caption. Find the next sibling element which is a table or contains an image.
        next_element = p.find_next_sibling()
        while next_element and (isinstance(next_element, str) or not hasattr(next_element, 'name')):
            next_element = next_element.find_next_sibling()

        if not next_element:
            continue

        # If we found a table for a table caption, group them.
        if is_table_caption and next_element.name == 'table':
            figure = soup.new_tag('figure', **{'class': 'table-wrapper'})
            p.wrap(figure)
            figure.append(next_element.extract())
            p.name = 'figcaption'
        # If we found an element with an image for a figure caption, group them.
        elif is_figure_caption and next_element.find('img'):
            figure = soup.new_tag('figure', **{'class': 'figure-wrapper'})
            p.wrap(figure)
            figure.append(next_element.extract())
            p.name = 'figcaption'
    return str(soup)

def extract_headings_with_numbers(docx_path: str) -> List[Dict]:
    """
    Extract headings with their original numbers from DOCX before pandoc processing.
    Also handles automatic numbering and provides a fallback initialization.
    """
    headings = []
    doc = DocxDocument(docx_path)
    
    # Track hierarchy for fallback numbering (1.0, 1.1, etc.)
    # current_nums[level] stores the current counter for that level
    current_nums = [0] * 7 

    for i, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text.strip()
        
        # Determine heading level from style
        level = 0
        style_name = paragraph.style.name.lower()
        if 'heading' in style_name:
            try:
                # Extract level from 'Heading 1', 'Heading 2', etc.
                level_match = re.search(r'heading\s+(\d+)', style_name)
                if level_match:
                    level = int(level_match.group(1))
            except:
                pass
        
        # Even if not a 'Heading' style, check if it's numbered
        # Supports: 1.0, 1.1, I. Introduction, A. Background, 1) Test
        num_match = re.match(r'^([0-9A-Z]+(?:\.[0-9A-Z]+)*)\s*[:\-\.\)]\s*(.+)$', text, re.IGNORECASE)
        
        # Check for automatic numbering via XML (w:numPr)
        is_auto_numbered = False
        try:
            p_pr = paragraph._element.find(qn('w:pPr'))
            if p_pr is not None:
                num_pr = p_pr.find(qn('w:numPr'))
                if num_pr is not None:
                    is_auto_numbered = True
        except:
            pass

        if level > 0 or num_match or is_auto_numbered:
            num = None
            title = text

            if num_match:
                # Case 1: Hardcoded number in text
                num = num_match.group(1)
                title = num_match.group(2).strip()
                
                # Sync our hierarchy tracking with this hardcoded number
                try:
                    parts = [int(p) for p in num.split('.') if p.isdigit()]
                    if parts:
                        for idx, val in enumerate(parts):
                            if idx + 1 < len(current_nums):
                                current_nums[idx + 1] = val
                        # Reset sub-levels beyond what we just found
                        for j in range(len(parts) + 1, 7):
                            current_nums[j] = 0
                except:
                    pass
                    
            elif is_auto_numbered or level > 0:
                # Case 2/3: Automatic numbering or heading style without text-number
                # Generate a hierarchical fallback number if not found
                # This ensures the document is "initialized" correctly
                effective_level = level if level > 0 else 1
                
                # Increment current level
                current_nums[effective_level] += 1
                # Reset all sub-levels
                for j in range(effective_level + 1, 7):
                    current_nums[j] = 0
                
                # Build the hierarchical string (e.g., 1.1.2)
                num_parts = [str(current_nums[k]) for k in range(1, effective_level + 1)]
                num = ".".join(num_parts)
                
                # If it's an auto-numbered paragraph, the text might already be the title
                # or it might have a hardcoded number we didn't match yet
                title = text
            if title and len(title) >= 1:
                headings.append({
                    'original_text': text,
                    'number': num,
                    'title': title,
                    'paragraph_index': i,
                    'level': level
                })

    return headings


def restore_heading_numbers(html_content: str, original_headings: List[Dict]) -> str:
    """
    Restore heading numbers in HTML using original DOCX headings.
    Ensures that "initializing" numbers are applied even if the HTML is missing them.
    """
    if not original_headings:
        return html_content

    soup = BeautifulSoup(html_content, 'html.parser')

    # Find all potential headings in the HTML
    # We check h1-h6 and paragraphs that might be headings
    potential_headings = soup.find_all(['h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'p'])

    for heading in potential_headings:
        if not heading.get_text(strip=True):
            continue

        full_text = heading.get_text(strip=True)
        
        # Strip existing numbers from HTML text to match against original title
        # e.g., if HTML has "1. Introduction" but original was "1.0 Introduction"
        clean_html_text = re.sub(r'^\s*([0-9A-Z]+(?:\.[0-9A-Z]+)*)\s*[:\-\.\)]\s*', '', full_text, flags=re.IGNORECASE).strip()

        # Look for matching original heading
        for orig_heading in original_headings:
            orig_title = orig_heading['title']
            orig_num = orig_heading['number']

            if not orig_num:
                continue

            # Check if this HTML heading matches an original heading (by title similarity)
            if _headings_match(clean_html_text, orig_title):
                # Check if the number is already present in the HTML heading
                # We use a strict check: if the EXACT number isn't there as a prefix, we replace/restore it
                has_correct_number = full_text.startswith(orig_num)
                
                if not has_correct_number:
                    # We need to restore the number. 
                    # To preserve sub-elements (like spans for highlights), 
                    # we insert the number at the beginning of the first text node or as a new first child.
                    
                    # Remove any existing wrong number if possible
                    # (This is tricky, so we just prepend for now as safer "re-initialization")
                    
                    # If the heading already has some number, we might want to replace it
                    # but usually it's better to just ensure the correct one is at the front.
                    prefix = f"{orig_num} "
                    
                    # Check if there's already a text node at the start
                    first_child = heading.contents[0] if heading.contents else None
                    if isinstance(first_child, str):
                        # Prepend to existing text node
                        # But first, check if we should remove a "wrong" number part
                        content = str(first_child).lstrip()
                        # Remove existing leading numbers/bullets
                        content = re.sub(r'^([0-9A-Z]+(?:\.[0-9A-Z]+)*)\s*[:\-\.\)]\s*', '', content, flags=re.IGNORECASE)
                        heading.contents[0].replace_with(prefix + content)
                    else:
                        # Prepend a new text node
                        heading.insert(0, prefix)

                    # Mark as restored/initialized
                    heading['data-number-restored'] = 'true'
                    heading['data-original-number'] = orig_num
                    break

    return str(soup)


def _headings_match(html_text: str, original_title: str) -> bool:
    """
    Check if HTML heading matches original DOCX heading title.
    Uses clean comparison and partial matching for robustness.
    """
    if not html_text or not original_title:
        return False
        
    # Remove all non-alphanumeric and lowercase
    html_clean = re.sub(r'[^\w]', '', html_text.lower())
    orig_clean = re.sub(r'[^\w]', '', original_title.lower())

    if not html_clean or not orig_clean:
        # Fallback: if one is empty after cleaning, they don't match unless both are empty
        return html_clean == orig_clean

    # 1. Direct match
    if html_clean == orig_clean:
        return True
    
    # 2. Significant overlap for longer titles
    if len(html_clean) > 5 and len(orig_clean) > 5:
        # Check if one is a significant prefix of the other
        if orig_clean.startswith(html_clean) or html_clean.startswith(orig_clean):
            # Ensure it's not just a tiny overlap
            common_len = min(len(html_clean), len(orig_clean))
            if common_len > 10 or common_len / max(len(html_clean), len(orig_clean)) > 0.8:
                return True
            
    return False


def is_heading_like(element):
    """Returns (is_heading: bool, level: int)"""
    if not element or not hasattr(element, 'name') or element.name not in ['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
        return False, 1

    parent = element.parent
    while parent and parent.name != 'body':
        # MODIFIED: Also ignore elements inside figures/figcaptions
        if parent.name in ['ul', 'ol', 'li', 'figure', 'figcaption']:
            return False, 1
        parent = parent.parent

    if element.find('a', href=True) and not element.name.startswith('h'):
        return False, 1

    text = element.get_text(strip=True)
    if not text or len(text) < 2 or len(text) > 200:
        return False, 1

    # Simple check for numbered headings
    number_match = re.match(r'^(\d+(\.\d+)*)\s*[:\-\.\)]?\s*(.+)$', text)
    if number_match:
        title_part = number_match.group(3).strip()
        if len(title_part) >= 3:
            lower_text = text.lower()
            if any(kw in lower_text for kw in ['table', 'figure', 'fig', 'tab', 'source']):
                return False, 1
            level = min(number_match.group(1).count('.') + 1, 6)
            return True, level

    score = 0.0
    has_strong = element.find('strong') or element.find('b')
    if has_strong:
        score += 1.5

    style = element.get('style', '') or ''
    if 'font-weight' in style and ('bold' in style or '700' in style):
        score += 1.0
    else:
        for child in element.find_all(style=True):
            cs = child.get('style', '')
            if 'font-weight' in cs and ('bold' in cs or '700' in cs):
                score += 0.8
                break

    if text == text.upper() and len(text) > 5 and not text.isdigit():
        score += 1.0

    if 'text-align: center' in style or 'text-align:center' in style:
        score += 0.8
    else:
        p = element
        while p and p.name != 'body':
            ps = p.get('style', '') or ''
            if 'text-align: center' in ps:
                score += 0.6
                break
            p = p.parent

    if 'font-size' in style:
        try:
            size = int(re.search(r'(\d+)px', style).group(1))
            if size >= 14:
                score += 0.7
            if size >= 16:
                score += 0.8
        except:
            pass

    if element.name.startswith('h'):
        level = int(element.name[1])
        score += 2.0
        return True, min(level, 6)

    lower_text = text.lower()
    if re.match(r'^(table|figure|fig|tab|source|note)\b', lower_text):
        score -= 3.0

    if (
        text == text.upper() and 3 < len(text) < 30 and
        not re.match(r'^\d+\.\d+', text) and
        not any(kw in lower_text for kw in ['table', 'figure', 'fig', 'tab'])):
        score += 1.5

    return (True, 1) if score >= 2.0 else (False, 1)


def split_body_into_sections(body_html: str, headers: dict) -> list:
    try:
        if not body_html or not body_html.strip():
            return []

        soup = BeautifulSoup(body_html, "html.parser")
        elements = list(soup.children) if soup else []
        sections = []
        current_content = []
        current_section = None
        has_content_before_first_heading = False

        for elem in elements:
            try:
                if isinstance(elem, str) or not hasattr(elem, "name"):
                    current_content.append(str(elem))
                    continue

                is_heading, level = is_heading_like(elem)

                if is_heading:
                    if current_content and not current_section and has_meaningful_content(current_content):
                        sections.append({
                            "heading": "Introduction",
                            "heading_html": "<h1>Introduction</h1>",
                            "level": 1,
                            "header": headers.get("section_0") or headers.get("first_page") or headers.get("default", ""),
                            "footer": "",
                            "content": f"<div class='doc-section'>{''.join(current_content)}</div>"
                        })
                        current_content = []
                        has_content_before_first_heading = True

                    text = elem.get_text(strip=True)
                    heading_html = str(elem)

                    if current_section:
                        # Set previous section's content
                        prev_content = ''.join(current_content)
                        current_section["content"] = f"<div class='doc-section'>{prev_content}</div>"
                        sections.append(current_section)

                    sec_idx = len(sections)
                    header_html = (
                        headers.get(f"section_{sec_idx}") or
                        (headers.get("first_page") if sec_idx == 0 else None) or
                        headers.get("default", "")
                    )

                    current_section = {
                        "heading": text,
                        "heading_html": heading_html,
                        "level": level,
                        "header": header_html,
                        "footer": ""
                    }
                    # Ensure heading element is properly preserved with its number
                    current_content = [heading_html]
                else:
                    current_content.append(str(elem))
            except Exception:
                current_content.append("<!-- Error processing element -->")
                continue

        if current_section:
            # Set final section's content
            final_content = ''.join(current_content)
            current_section["content"] = f"<div class='doc-section'>{final_content}</div>"
            sections.append(current_section)
        elif current_content and has_meaningful_content(current_content):
            final_content = ''.join(current_content)
            sections.append({
                "heading": "Document",
                "heading_html": "<h1>Document</h1>",
                "level": 1,
                "header": headers.get("section_0") or headers.get("first_page") or headers.get("default", ""),
                "footer": "",
                "content": f"<div class='doc-section'>{final_content}</div>"
            })

        return sections

    except Exception:
        return [
            {
                "heading": "Error Parsing Document",
                "heading_html": "<h1>Error</h1>",
                "level": 1,
                "header": headers.get("default", ""),
                "footer": "",
                "content": "<div class='doc-section'><p style='color:red;'>Failed to parse document content.</p></div>"
            }
        ]

# -------------------------------
# Main Function
# -------------------------------

def extract_paragraph_alignment_from_docx(docx_path):
    """
    Extract alignment information for all paragraphs from the DOCX file
    Returns a list of alignment info for each paragraph
    """
    doc = DocxDocument(docx_path)
    alignments = []

    for paragraph in doc.paragraphs:
        alignment = extract_paragraph_alignment(paragraph)
        text = paragraph.text.strip()

        # Special handling for TOC entries
        if text and ('INDEX' in text.upper() or 'TABLE OF CONTENTS' in text.upper()):
            # Force center alignment for TOC headings if they appear centered in DOCX
            if alignment == "center" or text.upper().startswith('INDEX'):
                alignment = "center"

        alignments.append({
            'text': text,
            'alignment': alignment
        })

    return alignments

def apply_alignment_to_html(html_content, alignments):
    """
    Comprehensive alignment application with multiple strategies
    """
    soup = BeautifulSoup(html_content, "html.parser")
    html_paragraphs = soup.find_all('p')

    # Strategy 1: Exact or Fuzzy text matching (primary)
    for html_p in html_paragraphs:
        html_text = html_p.get_text(strip=True)
        if not html_text:
            continue
            
        # Cleaned version for fuzzy matching
        html_clean = re.sub(r'[^\w]', '', html_text.lower())
        
        for align_info in alignments:
            orig_text = align_info['text']
            if not orig_text:
                continue
                
            orig_clean = re.sub(r'[^\w]', '', orig_text.lower())
            
            # Match if identical OR if they match when cleaned of non-alphanumeric chars
            if html_text == orig_text or (html_clean == orig_clean and len(html_clean) > 3):
                if align_info['alignment'] != "left":
                    apply_alignment_to_element(html_p, align_info['alignment'])
                break

    # Strategy 2: Special handling for TOC/INDEX sections
    toc_keywords = ['INDEX', 'TABLE OF CONTENTS', 'CONTENTS', 'TOC']
    for html_p in html_paragraphs:
        html_text = html_p.get_text(strip=True).upper()
        if any(keyword in html_text for keyword in toc_keywords):
            # Check if this paragraph should be centered based on original alignment
            for align_info in alignments:
                if (align_info['text'].upper() in html_text or
                    html_text in align_info['text'].upper()):
                    if align_info['alignment'] == "center":
                        apply_alignment_to_element(html_p, "center")
                    break
            else:
                # If no exact match found, apply center alignment to TOC headings
                apply_alignment_to_element(html_p, "center")

    # Strategy 3: Position-based matching for first N paragraphs
    for i in range(min(30, len(html_paragraphs), len(alignments))):
        if i < len(alignments) and alignments[i]['alignment'] != "left":
            apply_alignment_to_element(html_paragraphs[i], alignments[i]['alignment'])

    # Strategy 4: Detect and align centered blocks
    center_keywords = ['PRODUCT DEVELOPMENT REPORT', 'Prepared By', 'Prepared For',
                       'Novick Biosciences', 'Aurigene Pharmaceutical']

    for html_p in html_paragraphs:
        html_text = html_p.get_text(strip=True).upper()
        if any(keyword.upper() in html_text for keyword in center_keywords):
            apply_alignment_to_element(html_p, "center")

    return str(soup)
def apply_alignment_to_element(element, alignment):
    """Apply alignment to a HTML element if it doesn't already have alignment"""
    current_style = element.get('style', '')
    if 'text-align:' not in current_style:
        if current_style:
            element['style'] = f"{current_style}; text-align: {alignment};"
        else:
            element['style'] = f"text-align: {alignment};"

async def split_docx(file: UploadFile):
    if not file.filename.lower().endswith(".docx"):
        raise HTTPException(status_code=400, detail="Only .docx files are allowed")

    temp_docx = temp_html = None
    sanitized_temp_dir = None
    try:
        content = await file.read()
        if not content:
            raise HTTPException(status_code=400, detail="Empty file uploaded")

        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
            tmp.write(content)
            temp_docx = tmp.name

        # --- Sanitize images before processing ---
        sanitized_docx_path = sanitize_docx_images(temp_docx)
        if sanitized_docx_path != temp_docx:
            sanitized_temp_dir = os.path.dirname(sanitized_docx_path)

        # Extract alignment information from DOCX first
        alignments = extract_paragraph_alignment_from_docx(sanitized_docx_path)

        # Extract original headings with numbers from DOCX before pandoc conversion
        original_headings = extract_headings_with_numbers(sanitized_docx_path)

        headers_content = {}
        # Use sanitized doc for header extraction
        doc = DocxDocument(sanitized_docx_path)
        for i, section in enumerate(doc.sections):
            key = f"section_{i}"
            if section.different_first_page_header_footer and section.first_page_header:
                if "first_page" not in headers_content:
                    headers_content["first_page"] = extract_header_footer_content(
                        section.first_page_header, doc)
            if hasattr(section, 'even_page_header') and section.even_page_header:
                if "even_page" not in headers_content:
                    headers_content["even_page"] = extract_header_footer_content(
                        section.even_page_header, doc)
            if section.header:
                headers_content[key] = extract_header_footer_content(
                    section.header, doc)

        if not headers_content:
            headers_content["default"] = ""

        # Convert DOCX to HTML using mammoth (no external tools required)
        import mammoth
        with open(sanitized_docx_path, "rb") as docx_file:
            mammoth_result = mammoth.convert_to_html(docx_file)
            html_content = mammoth_result.value
        # temp_html stays None — cleaned up safely in the finally block

        # Extract table details for restoration
        tables_info = extract_table_details(sanitized_docx_path)

        # Apply alignment information from DOCX to HTML
        html_content = apply_alignment_to_html(html_content, alignments)
        html_content = protect_toc_lines(html_content)

        # Restore heading numbers using original DOCX headings
        html_content = restore_heading_numbers(html_content, original_headings)
        
        # Apply table background colors
        html_content = apply_table_styles_to_html(html_content, tables_info)

        # Group table/figure captions with their elements before splitting
        html_content = group_figures_and_tables(html_content)

        soup = BeautifulSoup(html_content, "html.parser")
        for tag in soup(["header", "footer"]):
            tag.decompose()

        body = soup.find("body")
        body_html = "".join(str(child)
                            for child in (body.children if body else []))

        sections = split_body_into_sections(body_html, headers_content)

        warnings = ["No headers found"] if not headers_content.get(
            "default") and len(headers_content) == 0 else []

        return {
            "success": True,
            "filename": file.filename,
            "total_sections": len(sections),
            "has_headings": any(s["level"] <= 3 for s in sections),
            "headers": headers_content,
            "footers": {},
            "sections": sections,
            "warnings": warnings,
            "metadata": {
                "size_kb": len(content) // 1024,
                "contains_images": bool(soup.find_all("img")),
                "contains_tables": bool(soup.find_all("table"))
            }
        }

    except Exception as e:
        import traceback
        print(f"Full traceback: {traceback.format_exc()}")
        raise HTTPException(
            status_code=500, detail=f"Processing failed: {str(e)}")
    finally:
        # Clean up all temporary files and directories
        if temp_docx and os.path.exists(temp_docx):
            try:
                os.unlink(temp_docx)
            except:
                pass
        if temp_html and os.path.exists(temp_html):
            try:
                os.unlink(temp_html)
            except:
                pass
        if sanitized_temp_dir and os.path.exists(sanitized_temp_dir):
            try:
                shutil.rmtree(sanitized_temp_dir)
            except:
                pass