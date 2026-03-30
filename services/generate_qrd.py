import pdfplumber
from openai import AzureOpenAI
from pydantic import BaseModel, Field
from typing import List, Optional
from docx import Document
import json
import os
from dotenv import load_dotenv

load_dotenv()

# Configuration
GPT5_OPEN_AI_ENDPOINT = os.getenv("GPT5_OPEN_AI_ENDPOINT")
GPT5_OPEN_AI_KEY = os.getenv("GPT5_OPEN_AI_KEY")
GPT5_OPEN_AI_MODEL = os.getenv("GPT5_OPEN_AI_MODEL", "gpt-4o")
GPT5_OPEN_AI_VERSION = os.getenv("GPT5_OPEN_AI_VERSION")


# Define Pydantic models for structured output
class ProductInfo(BaseModel):
    """Product information extracted from PIL"""
    invented_name: str = Field(description="Brand/invented name (e.g., MabThera)")
    strength: str = Field(description="Strength of the product (e.g., 100 mg, 500 mg)")
    pharmaceutical_form: str = Field(description="Pharmaceutical form (e.g., Concentrate for solution for infusion)")
    route_of_administration: str = Field(description="Route of administration (e.g., Intravenous use)")
    immediate_packaging: str = Field(description="Type of immediate packaging (e.g., Vial, Ampoule)")
    content_concentration: str = Field(description="Content/concentration (e.g., 10 mL, 50 mL)")
    pack_size: str = Field(description="Pack size (e.g., 1 vial, 2 vials)")


class QRDData(BaseModel):
    """Complete QRD data structure"""
    ema_procedure_number: str = Field(description="EMA procedure number (e.g., EMEA/H/C/000165)")
    ma_eu_number: str = Field(description="Marketing Authorization EU number (e.g., EU/1/98/067)")
    products: List[ProductInfo] = Field(description="List of all products found in the document")


class PILToQRDConverter:
    """
    Converts PIL PDF to QRD using Azure OpenAI
    Generates DOCX file preserving template structure
    """
    
    def __init__(self, pil_pdf_path: str):
        """
        Initialize converter with Azure OpenAI
        
        Args:
            pil_pdf_path: Path to PIL PDF document
            template_path: Path to QRD template DOCX
            azure_endpoint: Azure OpenAI endpoint URL
            azure_api_key: Azure OpenAI API key
            deployment_name: Model deployment name (default: gpt-4o)
        """
        self.pil_pdf_path = pil_pdf_path
        self.template_path = "services/qrd-annex-template_en.docx"
        
        # Initialize Azure OpenAI client
        self.client = AzureOpenAI(
            azure_endpoint=GPT5_OPEN_AI_ENDPOINT,
            api_key=GPT5_OPEN_AI_KEY,
            api_version=GPT5_OPEN_AI_VERSION
        )
        self.deployment_name = GPT5_OPEN_AI_MODEL
        
    def extract_text_from_pdf(self) -> str:
        """Extract all text from PIL PDF"""
        full_text = ""
        
        with pdfplumber.open(self.pil_pdf_path) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if text:
                    full_text += text + "\n"
        
        print(f"📄 Extracted {len(full_text)} characters from PDF\n")
        return full_text
    
    def extract_pil_data_with_ai(self, pil_text: str) -> QRDData:
        """
        Use Azure OpenAI to extract structured QRD data from PIL text
        
        Args:
            pil_text: Full text extracted from PIL PDF
            
        Returns:
            QRDData object with all extracted information
        """
        print("🤖 Using Azure OpenAI to extract structured data...\n")
        
        system_prompt = """You are an expert pharmaceutical document analyst specializing in EMA (European Medicines Agency) documents.

Your task is to extract structured information from a PIL (Patient Information Leaflet) document to populate a QRD (Quality Review of Documents) template.

Extract the following information accurately:

1. EMA Procedure Number: Usually in format EMEA/H/C/XXXXXX
2. Marketing Authorization Number: Usually in format EU/1/XX/XXX
3. Product Information (for EACH product listed in Section 1):
   - Invented/brand name (first part before strength)
   - Strength (e.g., 100 mg, 500 mg)
   - Pharmaceutical form (from Section 3 or product name)
   - Route of administration (infer from pharmaceutical form)
   - Immediate packaging (from Section 2 or 6.5, usually Vial, Ampoule, etc.)
   - Content/concentration (vial size from Section 2, e.g., 10 mL, 50 mL)
   - Pack size (from Section 6.5, e.g., 1 vial, 2 vials)

Be thorough and extract ALL products listed in Section 1 "NAME OF THE MEDICINAL PRODUCT".
Each line in Section 1 represents a separate product."""

        user_prompt = f"""Extract all required QRD information from this PIL document:

{pil_text[:15000]}

Please extract complete and accurate information for all products."""

        try:
            # Call Azure OpenAI with structured output
            response = self.client.beta.chat.completions.parse(
                model=self.deployment_name,
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt}
                ],
                response_format=QRDData
            )
            
            qrd_data = response.choices[0].message.parsed
            print("✅ Successfully extracted data with Azure OpenAI\n")
            return qrd_data
            
        except Exception as e:
            print(f"❌ Error calling Azure OpenAI: {e}")
            raise
    
    def populate_qrd_template(self, qrd_data: QRDData, output_path: str):
        """
        Populate the QRD template DOCX with extracted data
        Preserves all template structure and headings
        
        Args:
            qrd_data: Structured QRD data
            output_path: Path for output QRD DOCX document
        """
        print("📋 Loading template and populating data...")
        
        # Load the template document
        doc = Document(self.template_path)
        
        if len(doc.tables) == 0:
            print("❌ Warning: Could not find table in template")
            doc.save(output_path)
            return
        
        table = doc.tables[0]
        
        # The template has this structure:
        # Row 0: Headers with <EMA procedure number>, <(Invented) name>, <Strength>, etc.
        # Row 1: <MA (EU) number> and other column headers continue
        # Row 2+: Data rows
        
        # Find the row with <EMA procedure number> and replace it
        for row_idx, row in enumerate(table.rows):
            for cell_idx, cell in enumerate(row.cells):
                cell_text = cell.text.strip()
                
                # Replace <EMA procedure number> placeholder
                if '<EMA procedure number>' in cell_text:
                    # Replace only the placeholder, keep the formatting
                    for paragraph in cell.paragraphs:
                        if '<EMA procedure number>' in paragraph.text:
                            # Replace the placeholder with actual value
                            for run in paragraph.runs:
                                if '<EMA procedure number>' in run.text:
                                    run.text = run.text.replace(
                                        '<EMA procedure number>', 
                                        qrd_data.ema_procedure_number
                                    )
                
                # Replace <MA (EU) number> placeholder
                if '<MA (EU) number>' in cell_text:
                    for paragraph in cell.paragraphs:
                        if '<MA (EU) number>' in paragraph.text:
                            for run in paragraph.runs:
                                if '<MA (EU) number>' in run.text:
                                    run.text = run.text.replace(
                                        '<MA (EU) number>', 
                                        qrd_data.ma_eu_number
                                    )
        
        # Find where data rows should start (after header rows)
        # Typically after rows containing column headers
        data_start_row = 2
        for row_idx, row in enumerate(table.rows[:5]):  # Check first 5 rows
            cell_text = ' '.join([cell.text for cell in row.cells]).lower()
            if 'strength' in cell_text or 'pharmaceutical form' in cell_text:
                data_start_row = row_idx + 1
                break
        
        # Add product data rows
        for idx, product in enumerate(qrd_data.products):
            row_idx = data_start_row + idx
            
            # Add new row if needed
            while len(table.rows) <= row_idx:
                table.add_row()
            
            row = table.rows[row_idx]
            
            # Populate cells based on column order
            # Assuming columns: EMA/MA, Name, Strength, Form, Route, Packaging, Content, Pack Size
            if len(row.cells) >= 8:
                # Leave first column empty (for EMA/MA number column)
                row.cells[0].text = ""
                row.cells[1].text = product.invented_name
                row.cells[2].text = product.strength
                row.cells[3].text = product.pharmaceutical_form
                row.cells[4].text = product.route_of_administration
                row.cells[5].text = product.immediate_packaging
                row.cells[6].text = product.content_concentration
                row.cells[7].text = product.pack_size
        
        # Save the populated document
        doc.save(output_path)
        print(f"✅ QRD DOCX document generated: {output_path}")
    
    def convert(self, output_docx_path: str) -> dict:
        """
        Complete conversion pipeline - generates DOCX and optionally JSON
        
        Args:
            output_docx_path: Path for output QRD DOCX document
            output_json_path: Optional path to save JSON file
            
        Returns:
            Dictionary with extraction results
        """
        print("="*70)
        print("PIL TO QRD CONVERTER (Azure OpenAI)")
        print("="*70)
        print(f"📄 Source PIL: {self.pil_pdf_path}")
        print(f"📋 Template: {self.template_path}")
        print(f"🤖 AI Model: {self.deployment_name}")
        print(f"📝 Output DOCX: {output_docx_path}\n")
        
        # Step 1: Extract text from PDF
        pil_text = self.extract_text_from_pdf()
        
        # Step 2: Use Azure OpenAI to extract structured data
        qrd_data = self.extract_pil_data_with_ai(pil_text)
        
        # Step 3: Display extracted information
        print("="*70)
        print("EXTRACTED DATA")
        print("="*70)
        print(f"EMA Procedure: {qrd_data.ema_procedure_number}")
        print(f"MA Number: {qrd_data.ma_eu_number}")
        print(f"Products Found: {len(qrd_data.products)}\n")
        
        for idx, product in enumerate(qrd_data.products, 1):
            print(f"🔹 Product {idx}:")
            print(f"   Name: {product.invented_name}")
            print(f"   Strength: {product.strength}")
            print(f"   Form: {product.pharmaceutical_form}")
            print(f"   Route: {product.route_of_administration}")
            print(f"   Packaging: {product.immediate_packaging}")
            print(f"   Content: {product.content_concentration}")
            print(f"   Pack Size: {product.pack_size}\n")
        
        # Step 4: Populate QRD template DOCX
        self.populate_qrd_template(qrd_data, output_docx_path)
        
        # Step 5: Create JSON response (optional)
        response = {
            "status": "success",
            "data": {
                "ema_procedure_number": qrd_data.ema_procedure_number,
                "ma_eu_number": qrd_data.ma_eu_number,
                "products": [product.model_dump() for product in qrd_data.products]
            },
            "metadata": {
                "source_file": self.pil_pdf_path,
                "template_file": self.template_path,
                "output_file": output_docx_path,
                "total_products": len(qrd_data.products),
                "model_used": self.deployment_name
            }
        }
        
        # Save JSON if path provided
        # if output_json_path:
        #     with open(output_json_path, "w", encoding="utf-8") as f:
        #         json.dump(response, f, indent=2, ensure_ascii=False)
        #     print(f"✅ JSON response saved to: {output_json_path}\n")
        
        return response


# Standalone usage example
# if __name__ == "__main__":
#     from dotenv import load_dotenv
    
#     load_dotenv()
    
#     # Configuration
#     GPT5_OPEN_AI_ENDPOINT = os.getenv("GPT5_OPEN_AI_ENDPOINT")
#     GPT5_OPEN_AI_KEY = os.getenv("GPT5_OPEN_AI_KEY")
#     GPT5_OPEN_AI_MODEL = os.getenv("GPT5_OPEN_AI_MODEL", "gpt-4o")
    
#     # Initialize converter with template
#     converter = PILToQRDConverter(
#         pil_pdf_path="mabthera-epar-product-information_en.pdf",
#         template_path="qrd-annex-template_en.docx",
#         azure_endpoint=GPT5_OPEN_AI_ENDPOINT,
#         azure_api_key=GPT5_OPEN_AI_KEY,
#         deployment_name=GPT5_OPEN_AI_MODEL
#     )
    
#     # Convert and generate QRD DOCX
#     result = converter.convert(
#         output_docx_path="generated_qrd_annex.docx",
#         output_json_path="qrd_data.json"
#     )
    
#     print("\n" + "="*70)
#     print("CONVERSION COMPLETE")
#     print("="*70)
#     print(f"✅ DOCX file: generated_qrd_annex.docx")
#     print(f"✅ JSON file: qrd_data.json")
