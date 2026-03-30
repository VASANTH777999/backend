"""
Azure OpenAI DOCX Translator with FastAPI - Enhanced with Table Support
"""

import os
import tempfile
from typing import List, Dict, Optional
from openai import AzureOpenAI
from docx import Document
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
import json
from dotenv import load_dotenv
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.middleware.cors import CORSMiddleware
import mammoth
from io import BytesIO
import uuid

load_dotenv()

GPT5_OPEN_AI_KEY = os.getenv("GPT5_OPEN_AI_KEY")
GPT5_OPEN_AI_ENDPOINT = os.getenv("GPT5_OPEN_AI_ENDPOINT")
GPT5_OPEN_AI_VERSION = os.getenv("GPT5_OPEN_AI_VERSION")
GPT5_OPEN_AI_MODEL = os.getenv("GPT5_OPEN_AI_MODEL")

# Create FastAPI app
app = FastAPI(title="Document Translator API")

# Add CORS middleware
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


class DocxExtractor:
    """Extracts text from DOCX files including tables using python-docx"""
    
    def extract_from_docx(self, file_path: str):
        """Extract text and tables from DOCX file and return the document object"""
        doc = Document(file_path)
        elements = []
        
        # Extract both paragraphs and tables in document order
        for element in doc.element.body:
            if element.tag.endswith('p'):  # Paragraph
                para = None
                for p in doc.paragraphs:
                    if p._element == element:
                        para = p
                        break
                
                if para and para.text.strip():
                    elements.append({
                        'type': 'paragraph',
                        'text': para.text,
                        'object': para
                    })
            
            elif element.tag.endswith('tbl'):  # Table
                table = None
                for t in doc.tables:
                    if t._element == element:
                        table = t
                        break
                
                if table:
                    # Extract all cell texts from the table
                    cells_data = []
                    for row in table.rows:
                        for cell in row.cells:
                            if cell.text.strip():
                                cells_data.append({
                                    'text': cell.text,
                                    'cell': cell
                                })
                    
                    elements.append({
                        'type': 'table',
                        'cells': cells_data,
                        'object': table
                    })
        
        return elements, doc


class AzureOpenAITranslator:
    """Translates text using Azure OpenAI"""
    
    def __init__(self):
        self.client = AzureOpenAI(
            api_version=GPT5_OPEN_AI_VERSION,
            azure_endpoint=GPT5_OPEN_AI_ENDPOINT,
            api_key=GPT5_OPEN_AI_KEY,
            azure_deployment=GPT5_OPEN_AI_MODEL,
        )
        self.deployment = GPT5_OPEN_AI_MODEL
    
    def translate_text(self, text: str, target_language: str, source_language: str = "English") -> str:
        """Translate text to target European language"""
        system_prompt = f"""You are a professional translator. Translate the following text from {source_language} to {target_language}.
        Maintain the tone, style, and formality of the original text.
        Preserve any technical terms, proper nouns, and formatting markers.
        Only return the translated text, no explanations."""
        
        response = self.client.chat.completions.create(
            model=self.deployment,
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": text}
            ],
            max_completion_tokens=4000
        )
        
        return response.choices[0].message.content
    
    def translate_batch(self, texts: List[str], target_language: str) -> List[str]:
        """Translate multiple texts in a single batch"""
        if not texts:
            return []
        
        # Combine texts with separators
        separator = "\n###SEPARATOR###\n"
        combined_text = separator.join(texts)
        
        system_prompt = f"""You are a professional translator. Translate the following text from English to {target_language}.
        The text contains multiple segments separated by '###SEPARATOR###'.
        Translate each segment and keep the separators in the same positions.
        Maintain the tone, style, and formality of the original text.
        Preserve any technical terms, proper nouns, and formatting markers.
        Only return the translated text with separators, no explanations."""
        
        response = self.client.chat.completions.create(
            model=self.deployment,
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": combined_text}
            ],
            max_completion_tokens=4000
        )
        
        translated_combined = response.choices[0].message.content
        translated_texts = translated_combined.split(separator)
        
        # Ensure we have the same number of translations
        if len(translated_texts) != len(texts):
            print(f"Warning: Expected {len(texts)} translations but got {len(translated_texts)}")
            # Fallback to one-by-one translation
            return [self.translate_text(text, target_language) for text in texts]
        
        return [t.strip() for t in translated_texts]
    
    def translate_elements(self, elements: List[Dict], target_language: str, batch_size: int = 10) -> List[Dict]:
        """Translate all elements (paragraphs and table cells)"""
        translated_elements = []
        
        for element in elements:
            if element['type'] == 'paragraph':
                # Translate paragraph
                print(f"Translating paragraph...")
                translated_text = self.translate_text(element['text'], target_language)
                translated_elements.append({
                    'type': 'paragraph',
                    'text': translated_text,
                    'object': element['object']
                })
            
            elif element['type'] == 'table':
                # Translate all cells in the table
                print(f"Translating table with {len(element['cells'])} cells...")
                cells_data = element['cells']
                
                # Batch translate cell texts
                cell_texts = [cell['text'] for cell in cells_data]
                
                # Process in batches
                translated_cells = []
                for i in range(0, len(cell_texts), batch_size):
                    batch = cell_texts[i:i+batch_size]
                    translated_batch = self.translate_batch(batch, target_language)
                    translated_cells.extend(translated_batch)
                
                # Combine translated texts with cell objects
                translated_cells_data = []
                for cell_data, translated_text in zip(cells_data, translated_cells):
                    translated_cells_data.append({
                        'text': translated_text,
                        'cell': cell_data['cell']
                    })
                
                translated_elements.append({
                    'type': 'table',
                    'cells': translated_cells_data,
                    'object': element['object']
                })
        
        return translated_elements


class DocumentBuilder:
    """Modifies existing DOCX documents in-place"""
    
    def replace_paragraph_text(self, paragraph, new_text):
        """Replace paragraph text while preserving all formatting"""
        # Clear existing runs
        for run in paragraph.runs:
            run.text = ''
        
        # Add new text to first run or create new run
        if paragraph.runs:
            paragraph.runs[0].text = new_text
        else:
            paragraph.add_run(new_text)
    
    def replace_cell_text(self, cell, new_text):
        """Replace cell text while preserving formatting"""
        # Clear all paragraphs in the cell
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.text = ''
        
        # Add new text to first paragraph
        if cell.paragraphs:
            if cell.paragraphs[0].runs:
                cell.paragraphs[0].runs[0].text = new_text
            else:
                cell.paragraphs[0].add_run(new_text)
        else:
            # Create new paragraph if none exists
            cell.add_paragraph(new_text)
    
    def update_document(self, doc: Document, translated_elements: List[Dict], output_path: str) -> str:
        """Update document with translated content"""
        print("Updating document with translations...")
        
        for element in translated_elements:
            if element['type'] == 'paragraph':
                # Update paragraph
                para_obj = element['object']
                self.replace_paragraph_text(para_obj, element['text'])
            
            elif element['type'] == 'table':
                # Update all cells in the table
                for cell_data in element['cells']:
                    cell_obj = cell_data['cell']
                    translated_text = cell_data['text']
                    self.replace_cell_text(cell_obj, translated_text)
        
        doc.save(output_path)
        print(f"Document saved to: {output_path}")
        return output_path


class DocumentTranslator:
    """Main document translator pipeline"""
    
    def __init__(self):
        self.extractor = DocxExtractor()
        self.translator = AzureOpenAITranslator()
        self.builder = DocumentBuilder()
    
    def translate_document(self, input_path: str, output_path: str, target_language: str) -> str:
        """Main translation pipeline"""
        print(f"Starting translation of {input_path} to {target_language}...")
        
        if not input_path.endswith('.docx'):
            raise ValueError("Only DOCX files are supported.")
        
        print("Extracting text and tables from DOCX...")
        elements, doc = self.extractor.extract_from_docx(input_path)
        
        paragraph_count = sum(1 for e in elements if e['type'] == 'paragraph')
        table_count = sum(1 for e in elements if e['type'] == 'table')
        cell_count = sum(len(e['cells']) for e in elements if e['type'] == 'table')
        
        print(f"Extracted {paragraph_count} paragraphs, {table_count} tables with {cell_count} cells")
        
        print("Translating content...")
        translated_elements = self.translator.translate_elements(elements, target_language)
        
        print(f"Translation complete. Updating document...")
        
        return self.builder.update_document(doc, translated_elements, output_path)


# Global translator instance
translator = DocumentTranslator()


def convert_docx_to_html(docx_path: str) -> str:
    """Convert DOCX to HTML using mammoth"""
    with open(docx_path, "rb") as docx_file:
        result = mammoth.convert_to_html(docx_file)
        html_content = result.value
    return html_content
