# docx_converter.py
from pydoc import doc
from docx import Document
import docx
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from bs4 import BeautifulSoup
import tempfile
import os
import re
import base64
import io
from fastapi import HTTPException
from fastapi.responses import FileResponse
from fastapi import BackgroundTasks
from docx.shared import RGBColor, Pt, Inches
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.text import WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.shared import OxmlElement, qn
from docx.oxml import parse_xml
from docx.text.run import Run
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import unicodedata
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
import subprocess


def convert_svg_to_png_inkscape(input_svg_path, output_png_path):
    """
    Converts a SVG file to PNG using Inkscape.
    Requires Inkscape to be installed and accessible via system PATH.
    """
    if not os.path.exists(input_svg_path):
        raise FileNotFoundError(f"Input file '{input_svg_path}' not found.")

    # Determine the Inkscape executable name based on OS
    inkscape_executable = "inkscape"
    if os.name == 'nt':  # For Windows
        inkscape_executable = "inkscape.exe"

    try:
        command = [
            inkscape_executable,
            input_svg_path,
            f"--export-filename={output_png_path}",
            "--export-type=png"
        ]

        result = subprocess.run(
            command, capture_output=True, text=True, check=True)

        if result.stdout:
            print("Inkscape Output:", result.stdout)
        if result.stderr:
            print("Inkscape Errors:", result.stderr)

    except FileNotFoundError:
        raise FileNotFoundError(
            f"Inkscape executable '{inkscape_executable}' not found. Please ensure Inkscape is installed and added to your system's PATH.")
    except subprocess.CalledProcessError as e:
        raise RuntimeError(
            f"Error during Inkscape conversion: {e}\nInkscape Output (stdout): {e.stdout}\nInkscape Errors (stderr): {e.stderr}")
    except Exception as e:
        raise RuntimeError(
            f"An unexpected error occurred during Inkscape conversion: {e}")


STRONG_SEPARATOR_TOC_PATTERN = re.compile(
    r'''(?P<label>.*?)
    (?:\.{2,}|\s{2,}|\t)
    (?P<page>\d{1,4})\s*$
    ''',
    re.VERBOSE,
)

TOC_PATTERN = re.compile(
    r'''
    ^                               # start of line
    (?P<label>\d+(?:\.\d+)*\s+.*?) # number pattern followed by text
    \s*                             # optional space
    (?:\.{2,}\s*)?                  # optional dots (2 or more) and spaces
    (?P<page>\d{1,4})               # page number
    \s*$                            # trailing spaces
    ''',
    re.VERBOSE,
)

ALT_TOC_PATTERN_1 = re.compile(
    r'^(\d+(?:\.\d+)*\s*\t?\s*[A-Z].*?)[\s\.]*(\d+)\s*$')
ALT_TOC_PATTERN_2 = re.compile(
    r'^(\d+(?:\.\d+)*)[\s\t]+([A-Z].*?)[\s\.]*(\d+)\s*$')
ALT_TOC_PATTERN_3 = re.compile(
    r'^(\d+(?:\.\d+)*)\s+([^\d].*?)[\s\.]*(\d+)\s*$')


class CssToDocx:
    @staticmethod
    def parse_length(value: str) -> float:
        """Convert CSS length (px, pt, in) to inches"""
        value = value.strip().lower()
        if value.endswith('px'):
            return float(value[:-2]) / 96  # 96 px ≈ 1 inch
        elif value.endswith('pt'):
            return float(value[:-2]) / 72  # 72 pt = 1 inch
        elif value.endswith('in'):
            return float(value[:-2])
        elif value == 'auto':
            return None
        else:
            try:
                return float(value) / 72  # default to pt
            except:
                return None

    @staticmethod
    def apply_paragraph_style(p, style_attr: str):
        if not style_attr:
            return
        styles = CssToDocx.parse_style(style_attr)

        alignment = styles.get('text-align')
        if alignment == 'center':
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif alignment == 'right':
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        elif alignment == 'justify':
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    @staticmethod
    def apply_run_style(run, style_attr: str, tag_name: str = None):
        if not style_attr:
            return
        styles = CssToDocx.parse_style(style_attr)

        if styles.get('font-weight') == 'bold' or tag_name in ['strong', 'b']:
            run.bold = True
        if styles.get('font-style') == 'italic' or tag_name in ['em', 'i']:
            run.italic = True
        if styles.get('text-decoration') == 'underline':
            run.underline = True

        font_size = styles.get('font-size')
        if font_size:
            pt = CssToDocx.parse_length(font_size)
            if pt:
                run.font.size = Pt(pt * 72)

        color = styles.get('color')
        if color and color.startswith('#') and len(color) == 7:
            r, g, b = int(color[1:3], 16), int(
                color[3:5], 16), int(color[5:7], 16)
            run.font.color.rgb = RGBColor(r, g, b)

        bg_color = styles.get('background-color')
        # DOCX doesn't support run background, skip or use shading later

    @staticmethod
    def apply_table_style(table, style_attr: str, cell_margin: float = 0.1):
        if not style_attr:
            return
        styles = CssToDocx.parse_style(style_attr)

        width = styles.get('width')
        if width:
            w_inch = CssToDocx.parse_length(width)
            if w_inch:
                try:
                    table.autofit = False
                    table.width = Inches(w_inch)
                except:
                    pass

    @staticmethod
    def apply_cell_style(cell, style_attr: str):
        if not style_attr:
            return
        styles = CssToDocx.parse_style(style_attr)

        alignment = styles.get('text-align')
        if alignment == 'center':
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif alignment == 'right':
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

        vertical = styles.get('vertical-align')
        if vertical == 'top':
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        elif vertical == 'middle' or vertical == 'center':
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        elif vertical == 'bottom':
            cell.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM

        bg_color = styles.get('background-color')
        if bg_color and bg_color.startswith('#') and len(bg_color) == 7:
            # Simulate background with shading (limited support)
            shade = OxmlElement('w:shd')
            shade.set(qn('w:fill'), bg_color[1:])
            cell._tc.get_or_add_tcPr().append(shade)

    @staticmethod
    def parse_style(style_attr: str) -> dict:
        """Parse style='...' into dict"""
        if not style_attr:
            return {}
        styles = {}
        for item in style_attr.split(';'):
            if ':' in item:
                k, v = item.split(':', 1)
                styles[k.strip().lower()] = v.strip()
        return styles


class DocxConverter:
    @staticmethod
    def get_safe_bookmark_name(original_id: str) -> str:
        """
        Generate a consistent, Word-compatible bookmark name from any ID.
        Word bookmark names have strict limits: max 40 chars, must start with letter,
        only alphanumeric and underscore allowed.
        """
        if not original_id:
            DocxConverter._bookmark_id_counter += 1
            return f"b_{DocxConverter._bookmark_id_counter}"

        # Normalize and clean
        normalized = unicodedata.normalize('NFKD', original_id)
        cleaned = re.sub(r'[^a-zA-Z0-9_]', '_', normalized)
        cleaned = re.sub(r'_+', '_', cleaned)
        cleaned = cleaned.strip('_')

        # Ensure it starts with a letter
        if not cleaned or not cleaned[0].isalpha():
            cleaned = 'b_' + cleaned

        # Word's actual limit is around 40 characters, not 255
        cleaned = cleaned[:40]

        return cleaned

    # Add this class variable
    _bookmark_mapping = {}

    @staticmethod
    def register_bookmark(original_id: str) -> str:
        """Register a bookmark and return its safe name"""
        safe_name = DocxConverter.get_safe_bookmark_name(original_id)
        DocxConverter._bookmark_mapping[original_id] = safe_name
        return safe_name

    @staticmethod
    def get_registered_bookmark(original_id: str) -> str:
        """Get the registered safe name for an original ID"""
        return DocxConverter._bookmark_mapping.get(original_id,
                                                   DocxConverter.get_safe_bookmark_name(original_id))

    @staticmethod
    def sanitize_bookmark_name(original_id: str) -> str:
        """
        Sanitize an HTML id to make it a valid Word bookmark name.

        Rules:
        - Start with letter or underscore.
        - Only allow: letters, digits, underscore (_), hyphen (-).
        - Replace all other characters (including en-dash, em-dash, spaces, etc.) with hyphens.
        - Remove leading/trailing non-alphanumeric chars.
        - Ensure it starts with a letter or underscore.
        """
        if not original_id:
            return "bookmark_" + str(DocxConverter._bookmark_id_counter)

        # Normalize Unicode characters (convert en-dash, em-dash to ASCII)
        normalized = unicodedata.normalize('NFKD', original_id)

        # Replace any non-alphanumeric (except _ and -) with hyphen
        # Keep only A-Z, a-z, 0-9, _, -
        cleaned = re.sub(r'[^a-zA-Z0-9_-]', '-', normalized)

        # Remove multiple consecutive hyphens
        cleaned = re.sub(r'-+', '-', cleaned)

        # Remove leading and trailing hyphens
        cleaned = cleaned.strip('-')

        # If empty or doesn't start with letter/underscore, prepend 'b_'
        if not cleaned or not (cleaned[0].isalpha() or cleaned[0] == '_'):
            cleaned = 'b_' + cleaned

        # Ensure length is reasonable (Word has limits, though very high)
        cleaned = cleaned[:255]

        return cleaned

    @staticmethod
    def get_toc_level(label_html: str) -> int:
        """
        Extract level from labels like:
            '1.0 Introduction' → 1
            '1.1 Background'   → 2
            '1.1.1 Detail'     → 3
            '2.0 Method'       → 1

        Accepts HTML string, extracts text, then numeric prefix.
        """
        # Parse HTML to text
        soup = BeautifulSoup(label_html, 'html.parser')
        text = soup.get_text(separator=' ', strip=True)

        # Extract numeric prefix
        match = re.match(r'^(\d+(?:\.\d+)*)', text)
        if not match:
            return 1  # default

        num_str = match.group(1)
        parts = [int(x) for x in num_str.split('.')]

        while parts and parts[-1] == 0:
            parts.pop()

        return len(parts) if parts else 1

    # Add a class-level counter
    _bookmark_id_counter = 0

    @staticmethod
    def add_bookmark(paragraph, original_bookmark_name):
        """Use registered bookmark names consistently"""
        safe_name = DocxConverter.register_bookmark(original_bookmark_name)
        bookmark_id = DocxConverter._bookmark_id_counter + 1
        DocxConverter._bookmark_id_counter = bookmark_id

        bookmark_start = OxmlElement('w:bookmarkStart')
        bookmark_start.set(qn('w:id'), str(bookmark_id))
        bookmark_start.set(qn('w:name'), safe_name)

        bookmark_end = OxmlElement('w:bookmarkEnd')
        bookmark_end.set(qn('w:id'), str(bookmark_id))

        p = paragraph._p
        p.insert(0, bookmark_start)
        p.append(bookmark_end)

    @staticmethod
    def reset_bookmark_state():
        """Reset bookmark counters and mapping between document conversions"""
        DocxConverter._bookmark_id_counter = 0
        DocxConverter._bookmark_mapping = {}

    @staticmethod
    def add_hyperlink(paragraph, url, text, style=None):
        """
        Add a hyperlink to a paragraph.
        :param paragraph: docx paragraph object
        :param url: hyperlink target (external or internal bookmark)
        :param text: display text for the hyperlink
        :param style: optional CSS style string to apply to the run
        :return: the hyperlink run
        """
        part = paragraph.part
        if url.startswith('#'):
            # Internal bookmark link: SANITIZE the target ID
            original_target = url[1:]  # Remove '#'
            safe_target = DocxConverter.get_registered_bookmark(
                original_target)
            r_id = safe_target
        else:
            # External link
            r_id = part.relate_to(
                url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

        hyperlink = OxmlElement('w:hyperlink')
        if url.startswith('#'):
            hyperlink.set(qn('w:anchor'), r_id)  # <-- USE SANITIZED r_id
        else:
            hyperlink.set(qn('r:id'), r_id)
        hyperlink.set(qn('w:history'), '1')

        new_run = OxmlElement('w:r')
        rPr = OxmlElement('w:rPr')
        color = OxmlElement('w:color')
        color.set(qn('w:val'), '0000FF')
        rPr.append(color)
        underline = OxmlElement('w:u')
        underline.set(qn('w:val'), 'single')
        rPr.append(underline)
        if style:
            styles = CssToDocx.parse_style(style)
            if styles.get('font-weight') == 'bold':
                b = OxmlElement('w:b')
                rPr.append(b)
            if styles.get('font-style') == 'italic':
                i = OxmlElement('w:i')
                rPr.append(i)
        new_run.append(rPr)
        text_elem = OxmlElement('w:t')
        text_elem.text = text
        new_run.append(text_elem)
        hyperlink.append(new_run)
        paragraph._p.append(hyperlink)
        return Run(new_run, paragraph)

    @staticmethod
    def add_toc_paragraph(doc, label_html, page_no):
        """
        Add a TOC entry as a clickable hyperlink with proper tab stop.
        :param doc: Document object
        :param label_html: HTML string containing the <a> tag or the label text
        :param page_no: Page number string
        """
        # Parse the HTML to find the <a> tag
        label_soup = BeautifulSoup(label_html, 'html.parser')
        a_tag = label_soup.find('a')

        # Get page width and margins
        section = doc.sections[0]
        page_width = section.page_width
        left_margin = section.left_margin
        right_margin = section.right_margin

        # Calculate available width for content
        available_width = page_width - left_margin - right_margin

        # Calculate maximum possible width for content (80% of available width)
        max_content_width = available_width * 0.8

        # Convert from twips to inches and back to twips for Word
        tab_pos_inch = max_content_width / 1440  # Convert from twips to inches
        tab_pos_twips = int(tab_pos_inch * 1440)  # Back to twips for Word

        p = doc.add_paragraph()
        level = DocxConverter.get_toc_level(label_html)

        if level == 1:
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(6)
        else:
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(2)

        pPr = p._element.get_or_add_pPr()
        tabs = pPr.find(qn('w:tabs'))
        if tabs is not None:
            pPr.remove(tabs)

        new_tabs = OxmlElement('w:tabs')
        tab_stop = OxmlElement('w:tab')
        tab_stop.set(qn('w:val'), 'right')  # Right-aligned tab
        tab_stop.set(qn('w:leader'), 'dot')  # Dotted leader
        tab_stop.set(qn('w:pos'), str(tab_pos_twips))  # Dynamic position
        new_tabs.append(tab_stop)
        pPr.append(new_tabs)

        # Add content
        if a_tag and a_tag.get('href'):
            original_target = a_tag['href'][1:]
            safe_target = DocxConverter.get_registered_bookmark(
                original_target)
            full_text = a_tag.get_text(strip=True)
            full_text = re.sub(r'(\d+\.\d+)([A-Za-z])', r'\1 \2', full_text)
            hyperlink_run = DocxConverter.add_hyperlink_normal_style(
                p, f"#{safe_target}", full_text)
        else:
            text_content = label_soup.get_text(separator=' ', strip=True)
            text_content = re.sub(
                r'(\d+\.\d+)([A-Za-z])', r'\1 \2', text_content)
            run = p.add_run(text_content)
            run.font.size = Pt(11)

        # Add tab and page number
        p.add_run().add_tab()
        page_run = p.add_run(page_no)
        page_run.font.size = Pt(11)

    @staticmethod
    def add_hyperlink_normal_style(paragraph, url, text):
        """
        Add a hyperlink with normal text styling (black, no underline).
        :param paragraph: docx paragraph object
        :param url: hyperlink target
        :param text: display text for the hyperlink
        :return: the hyperlink run
        """
        part = paragraph.part
        if url.startswith('#'):
            # Internal bookmark link
            original_target = url[1:]
            safe_target = DocxConverter.get_registered_bookmark(
                original_target)
            r_id = safe_target
        else:
            # External link
            r_id = part.relate_to(
                url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

        hyperlink = OxmlElement('w:hyperlink')
        if url.startswith('#'):
            hyperlink.set(qn('w:anchor'), r_id)
        else:
            hyperlink.set(qn('r:id'), r_id)
        hyperlink.set(qn('w:history'), '1')

        new_run = OxmlElement('w:r')
        rPr = OxmlElement('w:rPr')

        color = OxmlElement('w:color')
        color.set(qn('w:val'), '000000')
        rPr.append(color)

        size = OxmlElement('w:sz')
        size.set(qn('w:val'), '22')
        rPr.append(size)

        size_cs = OxmlElement('w:szCs')
        size_cs.set(qn('w:val'), '22')
        rPr.append(size_cs)

        new_run.append(rPr)
        text_elem = OxmlElement('w:t')
        text_elem.text = text
        new_run.append(text_elem)
        hyperlink.append(new_run)
        paragraph._p.append(hyperlink)
        return Run(new_run, paragraph)

    @staticmethod
    def process_toc_content(element, doc):
        """
        Enhanced TOC content processing that supports hyperlinks inside TOC entries.
        """
        # If element contains an <a> tag, use its HTML as label_html
        a_tag = element.find('a')
        if a_tag and a_tag.get('href'):
            label_html = str(a_tag)

            full_text = a_tag.get_text(strip=True)

            cleaned_text = re.sub(r'\s*\d+\s*$', '', full_text).strip()

            if cleaned_text != full_text:
                # Create new BeautifulSoup object with cleaned text
                new_a_tag = BeautifulSoup(
                    f'<a href="{a_tag.get("href")}">{cleaned_text}</a>', 'html.parser').a
                label_html = str(new_a_tag)

            # Extract page number from the last <span> or from text after last colon or number
            page_no = None
            spans = a_tag.find_all('span')
            for span in reversed(spans):
                text = span.get_text(strip=True)
                if text.isdigit():
                    page_no = text
                    break

            # Fallback: try to extract page number from text
            if not page_no:
                text = a_tag.get_text()
                match = re.search(r'(\d+)\s*$', text)
                if match:
                    page_no = match.group(1)

            if page_no:
                DocxConverter.add_toc_paragraph(doc, label_html, page_no)
                return True

        # Fallback: process as plain text (existing logic)
        text = element.get_text(strip=False)
        patterns = [
            re.compile(
                r'^(?P<label>\d+(?:\.\d+)*\s+[A-Z].*?)[\s\.]*(?P<page>\d+)\s*$'),
            re.compile(
                r'^(?P<label>\d+(?:\.\d+)*\s+[A-Z].*?)\s+(?P<page>\d+)\s*$'),
            re.compile(
                r'^(?P<label>\d+(?:\.\d+)*\t+[A-Z].*?)\t*(?P<page>\d+)\s*$'),
            re.compile(
                r'^(?P<label>\d+(?:\.\d+)*\s*[^\d].*?)[\s\.]*(?P<page>\d+)\s*$')
        ]

        for pattern in patterns:
            match = pattern.match(text.strip())
            if match:
                try:
                    label = match.group("label").strip()
                    page_no = match.group("page").strip()
                    if (label and page_no and page_no.isdigit() and
                        any(c.isalpha() for c in label) and
                            any(c.isdigit() for c in label)):
                        DocxConverter.add_toc_paragraph(doc, label, page_no)
                        return True
                except Exception:
                    continue

        return False

    @staticmethod
    def add_paragraph_to_docx(element, doc, fallback_alignment=None):
        # First check if this is TOC content
        if DocxConverter.process_toc_content(element, doc):
            return

        p = doc.add_paragraph()
        style_attr = element.get('style')
        # Apply alignment from the element's own style
        CssToDocx.apply_paragraph_style(p, style_attr)

        # If no alignment was set by the element's style, use the fallback from parent
        if p.alignment == WD_ALIGN_PARAGRAPH.LEFT and fallback_alignment is not None:
            p.alignment = fallback_alignment

        # If you want to keep JUSTIFY as the ultimate default, uncomment the next line.
        # else:
        #     p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = 1.15

        # Add bookmark if element or any child span.anchor has id
        bookmark_id = element.get('id')
        if not bookmark_id:
            # Search for span.anchor with id inside element
            anchor_span = element.find('span', class_='anchor', id=True)
            if anchor_span:
                bookmark_id = anchor_span['id']

        if bookmark_id:
            DocxConverter.add_bookmark(p, bookmark_id)

        DocxConverter.add_formatted_text_to_paragraph(
            element.contents, p, default_style=style_attr)

    @staticmethod
    def apply_cell_borders_from_css(cell, style_attr: str):
        """Apply border styling from CSS to a cell"""
        if not style_attr:
            return

        styles = CssToDocx.parse_style(style_attr)
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()

        # Remove existing borders
        for border_name in ['top', 'left', 'bottom', 'right']:
            border_elem = tcPr.find(qn(f'w:{border_name}'))
            if border_elem is not None:
                tcPr.remove(border_elem)

        # Get border properties
        border_props = {}
        for border_name in ['top', 'left', 'bottom', 'right']:
            border_value = styles.get(
                f'border-{border_name}', styles.get('border', ''))
            if border_value:
                border_props[border_name] = border_value

        # Apply individual borders
        for border_name, border_value in border_props.items():
            # Parse border value (e.g., "1px solid #000000")
            border_parts = border_value.split()
            if len(border_parts) >= 2:
                width = CssToDocx.parse_length(border_parts[0])
                if width:
                    # Convert to eighths of a point (Word's measurement unit)
                    width_pt = width * 72  # Convert inches to points
                    width_eighths = int(width_pt * 8)

                    # Get color if specified
                    color = None
                    for part in border_parts:
                        if part.startswith('#'):
                            color = part
                            break

                    # Create border element
                    border_elem = OxmlElement(f'w:{border_name}')
                    border_elem.set(qn('w:val'), 'single')
                    border_elem.set(qn('w:sz'), str(width_eighths))
                    border_elem.set(qn('w:space'), '0')

                    if color and color.startswith('#') and len(color) == 7:
                        r, g, b = int(color[1:3], 16), int(
                            color[3:5], 16), int(color[5:7], 16)
                        border_elem.set(
                            qn('w:color'), f"{r:02X}{g:02X}{b:02X}")

                    tcPr.append(border_elem)

    @staticmethod
    def add_html_content_to_header_footer(soup, header_footer_element):
        """Add HTML content to header/footer with full support including rowspan/colspan"""
        # Clear existing content
        for paragraph in header_footer_element.paragraphs:
            p = paragraph._element
            p.getparent().remove(p)

        def process_header_footer_element(element, container):
            if isinstance(element, str):
                if element.strip():
                    if hasattr(container, 'add_run'):
                        run = container.add_run(element.strip())
                        run.font.size = Pt(9)
                return

            if element.name == 'p':
                if hasattr(container, 'add_paragraph'):
                    p = container.add_paragraph()
                    CssToDocx.apply_paragraph_style(p, element.get('style'))
                    for child in element.contents:
                        process_header_footer_element(child, p)
                    for run in p.runs:
                        run.font.size = Pt(9)
                else:
                    for child in element.contents:
                        process_header_footer_element(child, container)

            elif element.name in ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
                if hasattr(container, 'add_paragraph'):
                    p = container.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run = p.add_run(element.get_text().upper())
                    run.bold = True
                    run.font.size = Pt(10)
                    run.font.all_caps = True

            elif element.name == 'table':
                # Use the improved table method with rowspan/colspan support
                DocxConverter.add_table_to_header_footer(element, container)

            elif element.name == 'img':
                import docx.text.paragraph
                if hasattr(container, 'add_paragraph'):
                    p = container.add_paragraph()
                    DocxConverter.add_image_to_paragraph(element, p)
                elif isinstance(container, docx.text.paragraph.Paragraph):
                    DocxConverter.add_image_to_paragraph(element, container)

            elif element.name == 'div':
                for child in element.contents:
                    process_header_footer_element(child, container)

            elif element.name in ['strong', 'b']:
                if hasattr(container, 'add_run'):
                    run = container.add_run(element.get_text())
                    run.bold = True
                    run.font.size = Pt(9)

            elif element.name in ['em', 'i']:
                if hasattr(container, 'add_run'):
                    run = container.add_run(element.get_text())
                    run.italic = True
                    run.font.size = Pt(9)

            elif element.name == 'br':
                if hasattr(container, 'add_run'):
                    container.add_run().add_break()

        # Start processing
        for child in soup.contents:
            process_header_footer_element(child, header_footer_element)

    @staticmethod
    def add_formatted_text_to_paragraph(contents, paragraph, default_style=None, is_th=False, parent_subsup=None, is_bold=False, is_italic=False, is_underline=False):
        """
        Recursively add formatted text to a paragraph, correctly handling nested tags.
        """
        # is_th implies bold, so we start with that state
        current_bold = is_th or is_bold

        for content in contents:
            if isinstance(content, str):
                # Only add a run if there is non-whitespace text
                if content.strip():
                    run = paragraph.add_run(content)
                    if default_style:
                        CssToDocx.apply_run_style(run, default_style)
                    
                    # Apply inherited styles
                    run.bold = current_bold
                    run.italic = is_italic
                    run.underline = is_underline

                    if parent_subsup == 'sub':
                        run.font.subscript = True
                    elif parent_subsup == 'sup':
                        run.font.superscript = True

            elif hasattr(content, 'name'):
                tag = content.name.lower()
                
                # Determine the state to pass to children
                new_subsup = parent_subsup
                if tag == 'sub':
                    new_subsup = 'sub'
                elif tag == 'sup':
                    new_subsup = 'sup'

                new_bold = current_bold or tag in ['strong', 'b']
                new_italic = is_italic or tag in ['em', 'i']
                new_underline = is_underline or tag == 'u'

                if tag == 'br':
                    paragraph.add_run().add_break()
                elif tag == 'img':
                    DocxConverter.add_image_to_paragraph(content, paragraph)
                elif tag == 'a':
                    href = content.get('href', '')
                    link_text = content.get_text(strip=True)
                    if href:
                        DocxConverter.add_hyperlink(paragraph, href, link_text, style=content.get('style'))
                    else:
                        # Fallback for <a> tags without href
                        DocxConverter.add_formatted_text_to_paragraph(
                            content.contents, paragraph, default_style=content.get('style'), is_th=is_th, 
                            parent_subsup=new_subsup, is_bold=new_bold, is_italic=new_italic, is_underline=new_underline
                        )
                # Recursively call for all other inline formatting tags
                else: 
                    DocxConverter.add_formatted_text_to_paragraph(
                        content.contents, paragraph, default_style=content.get('style'), is_th=is_th, 
                        parent_subsup=new_subsup, is_bold=new_bold, is_italic=new_italic, is_underline=new_underline
                    )

    @staticmethod
    def add_image_to_paragraph(element, paragraph):
        src = element.get('src', '')
        if src.startswith('data:image/'):
            match = re.match(
                r'data:image/(?P<format>svg\+xml|svg|\w+);base64,(?P<data>.*)', src)
            if match:
                try:
                    image_format = match.group('format')
                    image_data = base64.b64decode(match.group('data'))

                    if 'svg' in image_format:
                        # Handle SVG by converting to PNG with Inkscape
                        with tempfile.NamedTemporaryFile(delete=False, suffix='.svg') as svg_file:
                            svg_file.write(image_data)
                            svg_path = svg_file.name

                        png_path = os.path.splitext(svg_path)[0] + '.png'

                        try:
                            convert_svg_to_png_inkscape(svg_path, png_path)
                            with open(png_path, 'rb') as png_file:
                                image_data = png_file.read()
                        finally:
                            if os.path.exists(svg_path):
                                os.remove(svg_path)
                            if os.path.exists(png_path):
                                os.remove(png_path)

                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run = paragraph.add_run()
                    width = element.get('width')
                    if width:
                        w_inch = float(width) / 96
                        run.add_picture(io.BytesIO(image_data),
                                        width=Inches(w_inch))
                    else:
                        run.add_picture(io.BytesIO(
                            image_data), width=Inches(5))
                except Exception as e:
                    print(f"Image error: {e}")

    @staticmethod
    def apply_heading_spacing(paragraph, level):
        """Apply appropriate spacing based on heading level"""
        if level == 1:
            paragraph.paragraph_format.space_before = Pt(
                18)  # 18pt before main headings
            paragraph.paragraph_format.space_after = Pt(
                6)    # 6pt after main headings
        elif level == 2:
            paragraph.paragraph_format.space_before = Pt(
                12)  # 12pt before subheadings
            paragraph.paragraph_format.space_after = Pt(
                6)    # 6pt after subheadings
        elif level >= 3:
            paragraph.paragraph_format.space_before = Pt(
                6)   # 6pt before sub-subheadings
            paragraph.paragraph_format.space_after = Pt(
                3)    # 3pt after sub-subheadings

    @staticmethod
    def process_div_with_toc(element, doc):
        """Process div elements that might contain multiple TOC entries"""
        text = element.get_text(strip=False)
        lines = [line.strip() for line in text.split('\n') if line.strip()]

        toc_entries = []
        for line in lines:
            for pattern in [
                re.compile(
                    r'^(?P<label>\d+(?:\.\d+)*\s+.*?)\s*\.{2,}\s*(?P<page>\d{1,4})\s*$'),
                re.compile(
                    r'^(?P<label>\d+(?:\.\d+)*\s+.*?)\s{3,}(?P<page>\d{1,4})\s*$'),
                re.compile(
                    r'^(?P<label>\d+(?:\.\d+)*\s+.*?)\s+(?P<page>\d{1,4})\s*$'),
            ]:
                match = pattern.match(line)
                if match:
                    label = match.group("label").strip()
                    page = match.group("page").strip()
                    if label and page.isdigit():
                        toc_entries.append((label, page))
                    break

        # If more than 30% of lines are TOC entries, process them
        if toc_entries and len(toc_entries) >= 0.3 * len(lines):
            for label, page in toc_entries:
                DocxConverter.add_toc_paragraph(doc, label, page)
            return True
        return False

    @staticmethod
    def add_heading_to_docx(element, doc, fallback_alignment=None):
        # First check if this is actually TOC content disguised as a heading
        if DocxConverter.process_toc_content(element, doc):
            return

        level = int(element.name[1])
        text = element.get_text(strip=True)

        heading = doc.add_heading(text, level=level)

        # Add bookmark if id attribute exists
        bookmark_id = element.get('id')
        if bookmark_id:
            DocxConverter.add_bookmark(heading, bookmark_id)

        DocxConverter.apply_heading_spacing(heading, level)
        heading.paragraph_format.line_spacing = 1.15

        # Apply any inline formatting within the heading
        if len(element.contents) > 1 or (len(element.contents) == 1 and not isinstance(element.contents[0], str)):
            heading.clear()
            DocxConverter.add_formatted_text_to_paragraph(
                element.contents, heading)

    @staticmethod
    def add_table_to_docx(element, doc, is_header_footer=False):
        rows = element.find_all('tr')
        caption = element.find('caption')
        if caption:
            # Add caption as a paragraph above the table
            caption_para = doc.add_paragraph()
            caption_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            caption_para.paragraph_format.space_after = Pt(6)
            caption_run = caption_para.add_run(caption.get_text(strip=True))
            caption_run.bold = True
            caption_run.font.size = Pt(11)

        if not rows:
            return

        # Get column widths from colgroup if available
        col_widths = []
        colgroup = element.find('colgroup')
        if colgroup:
            cols = colgroup.find_all('col')
            for col in cols:
                style = col.get('style', '')
                width_percent = None
                if style:
                    # Parse width from style (e.g., "width: 23%")
                    width_match = re.search(r'width:\s*(\d+)%', style)
                    if width_match:
                        width_percent = float(width_match.group(1)) / 100.0
                        col_widths.append(width_percent)
                    else:
                        col_widths.append(None)
                else:
                    col_widths.append(None)

        # Calculate column count considering colspan
        col_count = 0
        for row in rows:
            row_cols = 0
            for cell in row.find_all(['td', 'th']):
                colspan = int(cell.get('colspan', 1))
                row_cols += colspan
            col_count = max(col_count, row_cols)

        # If we have valid column widths from colgroup, use them
        valid_col_widths = [w for w in col_widths if w is not None]
        if len(valid_col_widths) >= col_count:
            col_width_percentages = valid_col_widths[:col_count]
        else:
            # Fallback: equal distribution
            col_width_percentages = [1.0 / col_count] * col_count

        row_count = len(rows)

        # Create table with the appropriate number of columns
        table = doc.add_table(rows=row_count, cols=col_count)
        
        # CRITICAL: Set table to fixed layout
        table.autofit = False

        # Set table width (default to 6 inches)
        table_style = element.get('style', '')
        table_width_inches = 6.0

        if table_style:
            styles = CssToDocx.parse_style(table_style)
            width_str = styles.get('width', '')
            if width_str:
                parsed_width = CssToDocx.parse_length(width_str)
                if parsed_width:
                    table_width_inches = parsed_width

        # Convert to twentieths of a point (dxa) - Word's native unit
        table_width_dxa = int(table_width_inches * 1440)
        table.width = table_width_dxa

        # Get the table XML element
        tbl = table._tbl
        tblPr = tbl.tblPr
        
        # Ensure table properties exist
        if tblPr is None:
            tblPr = OxmlElement('w:tblPr')
            tbl.insert(0, tblPr)
        
        # Set fixed layout
        existing_layout = tblPr.find(qn('w:tblLayout'))
        if existing_layout is not None:
            tblPr.remove(existing_layout)
        
        tblLayout = OxmlElement('w:tblLayout')
        tblLayout.set(qn('w:type'), 'fixed')
        tblPr.append(tblLayout)
        
        # Set table width
        tblW = OxmlElement('w:tblW')
        tblW.set(qn('w:w'), str(table_width_dxa))
        tblW.set(qn('w:type'), 'dxa')
        tblPr.append(tblW)

        # Create or get table grid
        tblGrid = tbl.find(qn('w:tblGrid'))
        if tblGrid is None:
            tblGrid = OxmlElement('w:tblGrid')
            # Insert after tblPr but before rows
            if tblPr is not None:
                tblPr.addnext(tblGrid)
            else:
                tbl.insert(0, tblGrid)

        # Clear existing grid columns
        for gc in tblGrid.findall(qn('w:gridCol')):
            tblGrid.remove(gc)

        # Add grid columns with proper widths
        for width_percent in col_width_percentages:
            col_width_dxa = int(table_width_dxa * width_percent)
            gridCol = OxmlElement('w:gridCol')
            gridCol.set(qn('w:w'), str(col_width_dxa))
            tblGrid.append(gridCol)

        # Apply widths to all cells
        for row_idx, row in enumerate(table.rows):
            for col_idx in range(col_count):
                if col_idx < len(col_width_percentages):
                    cell = row.cells[col_idx]
                    tc = cell._tc
                    tcPr = tc.get_or_add_tcPr()
                    
                    # Remove existing width
                    existing_width = tcPr.find(qn('w:tcW'))
                    if existing_width is not None:
                        tcPr.remove(existing_width)
                    
                    # Set cell width
                    col_width_dxa = int(table_width_dxa * col_width_percentages[col_idx])
                    tcW = OxmlElement('w:tcW')
                    tcW.set(qn('w:w'), str(col_width_dxa))
                    tcW.set(qn('w:type'), 'dxa')
                    tcPr.append(tcW)

        has_custom_borders = any(cell.get('style') and 'border' in cell.get('style').lower()
                                for row in rows for cell in row.find_all(['td', 'th']))

        if not has_custom_borders and not is_header_footer:
            table.style = 'Table Grid'

        occupied = [[False] * col_count for _ in range(row_count)]

        for row_idx, tr in enumerate(rows):
            cells = tr.find_all(['td', 'th'])
            col_idx = 0

            for cell in cells:
                while col_idx < col_count and occupied[row_idx][col_idx]:
                    col_idx += 1
                if col_idx >= col_count:
                    break

                rowspan = int(cell.get('rowspan', 1))
                colspan = int(cell.get('colspan', 1))
                rowspan = max(1, min(rowspan, row_count - row_idx))
                colspan = max(1, min(colspan, col_count - col_idx))

                target_cell = table.cell(row_idx, col_idx)

                if rowspan > 1 or colspan > 1:
                    try:
                        bottom_right = table.cell(
                            row_idx + rowspan - 1, col_idx + colspan - 1)
                        target_cell.merge(bottom_right)
                    except Exception as e:
                        print(f"Merge failed: {e}")
                        pass

                for r in range(row_idx, row_idx + rowspan):
                    for c in range(col_idx, col_idx + colspan):
                        if r < row_count and c < col_count:
                            occupied[r][c] = True

                cell_style = cell.get('style', '')
                
                # <<< FIX: Set default vertical alignment to CENTER first >>>
                target_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

                # Now, allow CSS to override the default if specified
                CssToDocx.apply_cell_style(target_cell, cell_style)

                if cell_style:
                    DocxConverter.apply_cell_borders_from_css(
                        target_cell, cell_style)
                elif not has_custom_borders:
                    DocxConverter.ensure_table_borders(table)

                p = target_cell.paragraphs[0]
                p.clear()

                is_th = cell.name == 'th'
                DocxConverter.add_formatted_text_to_paragraph(
                    cell.contents, p, default_style=cell_style, is_th=is_th
                )

                col_idx += colspan
                
    @staticmethod
    def remove_cell_borders(cell):
        """Remove borders from a cell"""
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()

        # Remove existing borders
        for border in ['top', 'left', 'bottom', 'right']:
            border_element = tcPr.find(qn(f'w:{border}'))
            if border_element is not None:
                tcPr.remove(border_element)

        # Add empty borders (no border)
        for border in ['top', 'left', 'bottom', 'right']:
            border_elem = OxmlElement(f'w:{border}')
            border_elem.set(qn('w:val'), 'nil')
            tcPr.append(border_elem)

    @staticmethod
    def is_cell_empty(cell_element):
        """Check if a BeautifulSoup cell element is empty"""
        text_content = cell_element.get_text(strip=True)
        if text_content:
            return False

        # Check for images
        if cell_element.find('img'):
            return False

        # Check for nested tables
        if cell_element.find('table'):
            return False

        return True


    @staticmethod
    def add_image_to_docx(element, doc):
        """Add image to DOCX from base64 data URL, converting SVG if necessary."""
        src = element.get('src', '')
        if src.startswith('data:image/'):
            # Extract base64 data
            match = re.match(
                r'data:image/(?P<format>svg\+xml|svg|\w+);base64,(?P<data>.*)', src)
            if match:
                try:
                    image_format = match.group('format')
                    image_data = base64.b64decode(match.group('data'))

                    if 'svg' in image_format:
                        # Handle SVG by converting to PNG with Inkscape
                        with tempfile.NamedTemporaryFile(delete=False, suffix='.svg') as svg_file:
                            svg_file.write(image_data)
                            svg_path = svg_file.name

                        png_path = os.path.splitext(svg_path)[0] + '.png'

                        try:
                            convert_svg_to_png_inkscape(svg_path, png_path)
                            with open(png_path, 'rb') as png_file:
                                image_data = png_file.read()
                        finally:
                            if os.path.exists(svg_path):
                                os.remove(svg_path)
                            if os.path.exists(png_path):
                                os.remove(png_path)

                    # Add image to a new paragraph
                    para = doc.add_paragraph()
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    run = para.add_run()
                    width = element.get('width')
                    if width:
                        w_inch = float(width) / 96
                        run.add_picture(io.BytesIO(image_data),
                                        width=Inches(w_inch))
                    else:
                        run.add_picture(io.BytesIO(
                            image_data), width=Inches(5))
                except Exception as e:
                    print(f"Error adding image: {e}")

    staticmethod

    def add_list_to_docx(element, doc, level=0):
        """Handle lists with proper nesting without duplication"""
        is_ordered = element.name == 'ol'

        # Get starting value for ordered lists
        start_value = 1
        if is_ordered:
            start_attr = element.get('start')
            if start_attr and start_attr.isdigit():
                start_value = int(start_attr)

        list_type = '1'
        if is_ordered:
            list_type = element.get('type', '1')

        for li_idx, li in enumerate(element.find_all('li', recursive=False)):
            # Create paragraph
            para = doc.add_paragraph()

            # Set indentation
            para.paragraph_format.left_indent = Inches(0.5 * level)

            # Add bullet or number manually
            if is_ordered:
                number = start_value + li_idx
                if list_type == 'a':
                    prefix = f"{chr(ord('a') + number - 1)}. "
                elif list_type == 'A':
                    prefix = f"{chr(ord('A') + number - 1)}. "
                elif list_type == 'i':
                    prefix = f"{DocxConverter.to_roman(number, lower=True)}. "
                elif list_type == 'I':
                    prefix = f"{DocxConverter.to_roman(number)}. "
                else:
                    prefix = f"{number}. "
            else:
                # Different bullet characters for different levels
                bullets = ['•', '◦', '▪', '-']
                bullet_char = bullets[min(level, len(bullets) - 1)]
                prefix = f"{bullet_char} "

            # Add the prefix
            prefix_run = para.add_run(prefix)
            if is_ordered:
                prefix_run.bold = True

            # Process list item content (BUT NOT nested lists)
            has_content = False
            processed_nested_lists = False

            for content in li.contents:
                # Skip nested lists during content processing - they'll be handled separately
                if content and hasattr(content, 'name') and content.name in ['ol', 'ul']:
                    processed_nested_lists = True
                    continue  # Skip nested lists here

                if isinstance(content, str):
                    if content.strip():
                        para.add_run(content.strip())
                        has_content = True
                elif content and hasattr(content, 'name'):
                    if content.name in ['strong', 'b']:
                        run = para.add_run(content.get_text(strip=True))
                        run.bold = True
                        has_content = True
                    elif content.name in ['em', 'i']:
                        run = para.add_run(content.get_text(strip=True))
                        run.italic = True
                        has_content = True
                    elif content.name == 'p':
                        for child in content.contents:
                            # Skip nested lists in paragraph content too
                            if child and hasattr(child, 'name') and child.name in ['ol', 'ul']:
                                processed_nested_lists = True
                                continue
                            if isinstance(child, str) and child.strip():
                                para.add_run(child.strip())
                                has_content = True
                            elif child and hasattr(child, 'name'):
                                if child.name in ['strong', 'b']:
                                    run = para.add_run(
                                        child.get_text(strip=True))
                                    run.bold = True
                                    has_content = True
                                elif child.name in ['em', 'i']:
                                    run = para.add_run(
                                        child.get_text(strip=True))
                                    run.italic = True
                                    has_content = True
                    elif content.name == 'br':
                        para.add_run().add_break()
                    else:
                        # Skip any other elements that might contain nested lists
                        if content.name not in ['ol', 'ul']:
                            text = content.get_text(strip=True) if hasattr(
                                content, 'get_text') else ''
                            if text:
                                para.add_run(text)
                                has_content = True

            # If no content was added, add a space to ensure the list is visible
            if not has_content:
                para.add_run(' ')

            # Process nested lists ONLY ONCE, after the list item content
            # Find all direct child nested lists of this li
            nested_lists = []
            for child in li.children:
                if child and hasattr(child, 'name') and child.name in ['ol', 'ul']:
                    nested_lists.append(child)

            # Process each nested list
            for nested_list in nested_lists:
                DocxConverter.add_list_to_docx(nested_list, doc, level + 1)

    @staticmethod
    def to_roman(n, lower=False):
        if not 1 <= n <= 3999:
            return str(n)
        val = [
            1000, 900, 500, 400,
            100, 90, 50, 40,
            10, 9, 5, 4,
            1
            ]
        syb = [
            "M", "CM", "D", "CD",
            "C", "XC", "L", "XL",
            "I", "IX", "V", "IV",
            "I"
            ]
        roman_num = ''
        i = 0
        while  n > 0:
            for _ in range(n // val[i]):
                roman_num += syb[i]
                n -= val[i]
            i += 1
        return roman_num.lower() if lower else roman_num

    @staticmethod
    def add_table_to_header_footer(element, header_footer_element):
        """Add table to header/footer with full formatting support including rowspan/colspan"""
        rows = element.find_all('tr')
        if not rows:
            return

        # Calculate column count considering colspan
        col_count = 0
        for row in rows:
            row_cols = 0
            for cell in row.find_all(['td', 'th']):
                colspan = int(cell.get('colspan', 1))
                row_cols += colspan
            col_count = max(col_count, row_cols)

        row_count = len(rows)

        # Create table
        table = header_footer_element.add_table(
            rows=row_count, cols=col_count, width=Inches(6))
        table.autofit = False

        # Remove default borders from all cells
        for row in table.rows:
            for cell in row.cells:
                DocxConverter.remove_cell_borders(cell)

        # Track occupied cells
        occupied = [[False] * col_count for _ in range(row_count)]

        for row_idx, tr in enumerate(rows):
            cells = tr.find_all(['td', 'th'])
            col_idx = 0

            for cell in cells:
                # Skip already occupied cells
                while col_idx < col_count and occupied[row_idx][col_idx]:
                    col_idx += 1
                if col_idx >= col_count:
                    break

                rowspan = int(cell.get('rowspan', 1))
                colspan = int(cell.get('colspan', 1))
                rowspan = max(1, min(rowspan, row_count - row_idx))
                colspan = max(1, min(colspan, col_count - col_idx))

                target_cell = table.cell(row_idx, col_idx)

                # Merge cells if needed
                if rowspan > 1 or colspan > 1:
                    try:
                        bottom_right = table.cell(
                            row_idx + rowspan - 1, col_idx + colspan - 1)
                        target_cell.merge(bottom_right)
                    except Exception as e:
                        print(f"Header/Footer merge failed: {e}")
                        pass

                # Mark occupied cells
                for r in range(row_idx, row_idx + rowspan):
                    for c in range(col_idx, col_idx + colspan):
                        if r < row_count and c < col_count:
                            occupied[r][c] = True

                # Apply border styling only if CSS defines it
                cell_style = cell.get('style', '')
                if cell_style:
                    DocxConverter.apply_cell_borders_from_css(
                        target_cell, cell_style)

                # Apply cell styles (alignment, background, etc.)
                CssToDocx.apply_cell_style(target_cell, cell_style)

                p = target_cell.paragraphs[0]
                p.clear()

                # Set alignment
                if cell_style:
                    align_style = CssToDocx.parse_style(
                        cell_style).get('text-align', '')
                    if align_style == 'center':
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    elif align_style == 'right':
                        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    elif align_style == 'justify':
                        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    else:
                        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                else:
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT

                # Force vertical centering
                target_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

                # Add content
                is_th = cell.name == 'th'
                DocxConverter.add_formatted_text_to_paragraph(
                    cell.contents, p, default_style=cell_style, is_th=is_th)

                # Set small font size for header/footer
                for run in p.runs:
                    run.font.size = Pt(9)

                col_idx += colspan

    @staticmethod
    def ensure_table_borders(table):
        """Ensure all cells in a table have proper borders, but only if needed"""
        # Check if the table already has any custom borders
        has_any_custom_borders = False
        for row in table.rows:
            for cell in row.cells:
                tc = cell._tc
                tcPr = tc.get_or_add_tcPr()
                # Check if this cell has any border elements
                for border_name in ['top', 'left', 'bottom', 'right']:
                    border_elem = tcPr.find(qn(f'w:{border_name}'))
                    if border_elem is not None and border_elem.get(qn('w:val')) != 'nil':
                        has_any_custom_borders = True
                        break
                if has_any_custom_borders:
                    break
            if has_any_custom_borders:
                break

        # Only add default borders if no custom borders exist anywhere in the table
        if not has_any_custom_borders:
            for row in table.rows:
                for cell in row.cells:
                    tc = cell._tc
                    tcPr = tc.get_or_add_tcPr()

                    # Add default borders to all sides
                    for border_name in ['top', 'left', 'bottom', 'right']:
                        border_elem = OxmlElement(f'w:{border_name}')
                        border_elem.set(qn('w:val'), 'single')
                        border_elem.set(qn('w:sz'), '4')  # 0.5 pt
                        border_elem.set(qn('w:space'), '0')
                        border_elem.set(qn('w:color'), 'auto')
                        tcPr.append(border_elem)

    @staticmethod
    def add_image_to_header_footer(element, header_footer_element):
        """Add image to header/footer with consistent handling"""
        p = header_footer_element.add_paragraph()
        DocxConverter.add_image_to_paragraph(element, p)
        # Optionally scale down
        for run in p.runs:
            # Image size already handled in add_image_to_paragraph
            pass

    @staticmethod
    def safe_remove(file_path):
        """Safely remove temporary file"""
        try:
            if os.path.exists(file_path):
                os.unlink(file_path)
        except:
            pass

    @staticmethod
    def process_div_with_toc(element, doc):
        """Process div elements that might contain TOC content"""
        text = element.get_text(strip=True)

        # Check if this div contains TOC-like content
        lines = text.split('\n')
        toc_lines_found = 0

        for line in lines:
            line = line.strip()
            if TOC_PATTERN.match(line) or re.match(r'^\d+(?:\.\d+)*\s+.*?\. {2,}\s*\d+', line):
                toc_lines_found += 1

        # If most lines look like TOC content, process them individually
        if toc_lines_found > 0 and toc_lines_found / len(lines) > 0.5:
            for line in lines:
                line = line.strip()
                if line:
                    # Create a temporary element for processing
                    temp_element = BeautifulSoup(
                        f'<p>{line}</p>', 'html.parser').p
                    DocxConverter.process_toc_content(temp_element, doc)
            return True

        return False

# Update the add_html_content_to_docx method
    @staticmethod
    def add_html_content_to_docx(soup, doc):
        """Convert HTML content to DOCX with proper heading support and spacing"""

        def process_element(elem, parent_container, parent_alignment=None):
            if isinstance(elem, str):
                if elem.strip() and hasattr(parent_container, 'add_run'):
                    parent_container.add_run(elem.strip())
                return

            if not hasattr(elem, 'name'):
                return

            is_in_paragraph = isinstance(
                parent_container, docx.text.paragraph.Paragraph)

            # --- Block Elements: Only if NOT in Paragraph ---
            if not is_in_paragraph:
                # Handle div elements that might contain TOC
                if elem.name == 'div':
                    # Extract alignment from the div's style to pass to children
                    div_style = elem.get('style')
                    div_alignment = None
                    if div_style:
                        styles = CssToDocx.parse_style(div_style)
                        alignment = styles.get('text-align')
                        if alignment == 'center':
                            div_alignment = WD_ALIGN_PARAGRAPH.CENTER
                        elif alignment == 'right':
                            div_alignment = WD_ALIGN_PARAGRAPH.RIGHT
                        elif alignment == 'justify':
                            div_alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                        # If 'left', we can leave it as None since it's the default

                    if not DocxConverter.process_div_with_toc(elem, doc):
                        for child in elem.children:
                            process_element(
                                child, parent_container, parent_alignment=div_alignment)
                    return

                # Handle paragraphs
                elif elem.name == 'p':
                    if not DocxConverter.process_toc_content(elem, doc):
                        DocxConverter.add_paragraph_to_docx(
                            elem, doc, fallback_alignment=parent_alignment)
                    return

                # Handle headings
                elif elem.name in ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
                    if not DocxConverter.process_toc_content(elem, doc):
                        DocxConverter.add_heading_to_docx(
                            elem, doc, fallback_alignment=parent_alignment)
                    return

                # Handle other elements
                elif elem.name in ['ul', 'ol']:
                    DocxConverter.add_list_to_docx(elem, doc, level=0)
                    return

                elif elem.name == 'table':
                    DocxConverter.add_table_to_docx(elem, parent_container)
                    return

                elif elem.name == 'img':
                    DocxConverter.add_image_to_docx(elem, parent_container)
                    return

            # --- Inline Elements (remaining code stays the same) ---
            if elem.name in ['strong', 'b']:
                if hasattr(parent_container, 'add_run'):
                    run = parent_container.add_run()
                    run.bold = True
                    for child in elem.children:
                        process_element(child, run)
                else:
                    for child in elem.children:
                        process_element(child, parent_container)

            elif elem.name in ['em', 'i']:
                if hasattr(parent_container, 'add_run'):
                    run = parent_container.add_run()
                    run.italic = True
                    for child in elem.children:
                        process_element(child, run)
                else:
                    for child in elem.children:
                        process_element(child, parent_container)

            elif elem.name == 'u':
                if hasattr(parent_container, 'add_run'):
                    run = parent_container.add_run()
                    run.underline = True
                    for child in elem.children:
                        process_element(child, run)
                else:
                    for child in elem.children:
                        process_element(child, parent_container)

            elif elem.name == 'br':
                if hasattr(parent_container, 'add_run'):
                    parent_container.add_run().add_break()

            elif elem.name == 'span':
                style = elem.get('style')
                if hasattr(parent_container, 'add_run'):
                    run = parent_container.add_run()
                    CssToDocx.apply_run_style(run, style, 'span')
                    for child in elem.children:
                        process_element(child, run)
                else:
                    for child in elem.children:
                        process_element(child, parent_container)

            elif elem.name in ['td', 'th', 'li']:
                for child in elem.children:
                    process_element(child, parent_container)

            else:
                for child in elem.children:
                    process_element(child, parent_container)

        import docx.text.paragraph
        for child in soup.children:
            process_element(child, doc)

    # @staticmethod
    # def copy_docx_with_images(input_path, output_path):
    #     src_docx = Document(input_path)
    #     new_docx = Document()

    #     for para in src_docx.paragraphs:
    #         new_para = new_docx.add_paragraph()
    #         for run in para.runs:
    #             # Copy text styling if needed
    #             new_run = new_para.add_run(run.text)
    #             # --- Insert image logic here ---
    #             drawing = run._element.xpath('.//w:drawing')
    #             if drawing:
    #                 for shape in run._element.findall('.//a:blip', namespaces={'a':
    #                     "http://schemas.openxmlformats.org/drawingml/2006/main"}):
    #                     rId = shape.attrib[
    #                         '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed']
    #                     image_part = src_docx.part.related_parts[rId]
    #                     image_data = image_part.blob
    #                     new_para.add_run().add_picture(io.BytesIO(image_data))
    #     new_docx.save(output_path)

    @staticmethod
    def convert_html_to_docx(data: dict, background_tasks: BackgroundTasks):
        DocxConverter.reset_bookmark_state()
        html_content = data.get("html", "").strip()
        headers = data.get("headers", {})
        footers = data.get("footers", {})

        if not html_content:
            raise HTTPException(
                status_code=400, detail="No HTML content provided")

        try:
            # Create temporary DOCX file
            temp_docx = tempfile.NamedTemporaryFile(
                delete=False, suffix=".docx")
            temp_docx.close()
            docx_path = temp_docx.name

            # Parse HTML
            soup = BeautifulSoup(html_content, "html.parser")

            # Create DOCX document
            doc = Document()
            style = doc.styles['Normal']
            style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            style.paragraph_format.line_spacing = 1.35

            for section in doc.sections:
                section.top_margin = Inches(0.75)
                section.bottom_margin = Inches(0.75)
                section.left_margin = Inches(0.75)
                section.right_margin = Inches(0.75)

            # Add custom styles with proper heading definitions
            style = doc.styles['Normal']
            font = style.font
            font.name = 'Times New Roman'
            font.size = Pt(11)

            # Define heading styles with appropriate spacing
            for i in range(1, 7):
                heading_style = doc.styles[f'Heading {i}']
                heading_style.font.name = 'Times New Roman'
                heading_style.font.bold = True

                if i == 1:
                    heading_style.font.size = Pt(16)
                    heading_style.paragraph_format.space_before = Pt(18)
                    heading_style.paragraph_format.space_after = Pt(6)
                elif i == 2:
                    heading_style.font.size = Pt(14)
                    heading_style.paragraph_format.space_before = Pt(12)
                    heading_style.paragraph_format.space_after = Pt(6)
                elif i == 3:
                    heading_style.font.size = Pt(12)
                    heading_style.paragraph_format.space_before = Pt(6)
                    heading_style.paragraph_format.space_after = Pt(3)
                else:
                    heading_style.font.size = Pt(11)
                    heading_style.paragraph_format.space_before = Pt(3)
                    heading_style.paragraph_format.space_after = Pt(3)

            # Add headers and footers (existing code remains the same)
            for header_type, header_html in headers.items():
                if header_html:
                    soup_header = BeautifulSoup(header_html, "html.parser")
                    if header_type == 'first_page':
                        if not doc.sections[0].different_first_page_header_footer:
                            doc.sections[0].different_first_page_header_footer = True
                        DocxConverter.add_html_content_to_header_footer(
                            soup_header, doc.sections[0].first_page_header)
                    elif header_type == 'even_page':
                        if not doc.sections[0].different_even_page_header_footer:
                            doc.sections[0].different_even_page_header_footer = True
                        DocxConverter.add_html_content_to_header_footer(
                            soup_header, doc.sections[0].even_page_header)
                    else:
                        DocxConverter.add_html_content_to_header_footer(
                            soup_header, doc.sections[0].header)

            for footer_type, footer_html in footers.items():
                if footer_html:
                    soup_footer = BeautifulSoup(footer_html, "html.parser")
                    if footer_type == 'first_page':
                        if not doc.sections[0].different_first_page_header_footer:
                            doc.sections[0].different_first_page_header_footer = True
                        DocxConverter.add_html_content_to_header_footer(
                            soup_footer, doc.sections[0].first_page_footer)
                    elif footer_type == 'even_page':
                        if not doc.sections[0].different_even_page_header_footer:
                            doc.sections[0].different_even_page_header_footer = True
                        DocxConverter.add_html_content_to_header_footer(
                            soup_footer, doc.sections[0].even_page_footer)
                    else:
                        DocxConverter.add_html_content_to_header_footer(
                            soup_footer, doc.sections[0].footer)

            # Process main content with improved parser
            DocxConverter.add_html_content_to_docx(soup, doc)

            # Save document
            doc.save(docx_path)

            # Schedule cleanup
            background_tasks.add_task(DocxConverter.safe_remove, docx_path)

            return FileResponse(
                path=docx_path,
                media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                filename="Converted_Document.docx"
            )

        except Exception as e:
            if 'docx_path' in locals() and os.path.exists(docx_path):
                DocxConverter.safe_remove(docx_path)
            raise HTTPException(
                status_code=500, detail=f"Conversion failed: {str(e)}")
