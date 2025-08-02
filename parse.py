import pandas as pd
import os
import re
from pathlib import Path
import pdfplumber
import pytesseract
from pdf2image import convert_from_path
from PIL import Image
import logging

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

class GeneratorDataParser:
    def __init__(self, tesseract_path=None):
        """
        Initialize the parser
        
        Args:
            tesseract_path: Path to tesseract executable (Windows only)
                           Example: r'C:\\Program Files\\Tesseract-OCR\\tesseract.exe'
        """
        if tesseract_path:
            pytesseract.pytesseract.tesseract_cmd = tesseract_path
    
    def extract_text_from_pdf(self, pdf_path):
        """Extract text from PDF using both direct text extraction and OCR"""
        text = ""
        
        try:
            # First, try direct text extraction
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text += page_text + "\n"
            
            # If direct extraction didn't work well, use OCR
            if len(text.strip()) < 100:  # Threshold for deciding if OCR is needed
                logger.info(f"Using OCR for {pdf_path}")
                images = convert_from_path(pdf_path)
                for image in images:
                    ocr_text = pytesseract.image_to_string(image)
                    text += ocr_text + "\n"
                    
        except Exception as e:
            logger.error(f"Error extracting text from {pdf_path}: {e}")
        
        return text
    
    def clean_text(self, text):
        """Clean and normalize extracted text"""
        # Remove extra whitespace and normalize
        text = re.sub(r'\s+', ' ', text)
        return text.strip()
    
    def extract_field_value(self, text, patterns, default=""):
        """Extract field value using multiple regex patterns"""
        for pattern in patterns:
            match = re.search(pattern, text, re.IGNORECASE | re.DOTALL)
            if match:
                try:
                    # Try to get the first capture group
                    value = match.group(1).strip()
                except IndexError:
                    # If no capture group, use the entire match
                    value = match.group(0).strip()
                # Clean up common OCR artifacts
                value = re.sub(r'[^\w\s\-./()@]', '', value)
                return value
        return default
    
    def parse_generator_data(self, pdf_path):
        """Parse generator data from a single PDF file"""
        text = self.extract_text_from_pdf(pdf_path)
        clean_text = self.clean_text(text)
        
        # Define patterns for each field mapped to Excel template columns
        data = {
            'file_name': os.path.basename(pdf_path),
            # Excel Column: ESN (Engine Serial Number)
            'ESN': self.extract_field_value(clean_text, [
                r'Engine.*?Serial\s*No[:\s]*([A-Z0-9]+)',
                r'(PK[A-Z0-9]+)',  # Specific pattern for Perkins engines
                r'Serial\s*No[:\s]*([A-Z0-9]{10,})'  # Long serial numbers
            ]),
            # Excel Column: Model (Engine Model)
            'Model': self.extract_field_value(clean_text, [
                r'Engine.*?Model\s*No[:\s]*([A-Z0-9]+)',
                r'Brand.*?Model.*?No[:\s]*([A-Z0-9]+)',
                r'Model\s*KVA[:\s]*([A-Z0-9\-]+)',
                r'KVA.*?Gen.*?Set[:\s]*([A-Z0-9\-]+)'
            ]),
            # Excel Column: Engine Family (Engine Brand)
            'Engine Family': self.extract_field_value(clean_text, [
                r'Engine[:\s]*Brand[:\s]*([A-Za-z]+)',
                r'Engine[:\s]*([A-Za-z]+)(?:\s+Model|\s+Brand)'
            ]),
            # Excel Column: Application (Generator Type/KVA)
            'Application': self.extract_field_value(clean_text, [
                r'Model.*?([0-9]+\s*KVA)',
                r'([0-9]+\s*KVA)',
                r'Generator.*?([0-9]+\s*KVA)'
            ]),
            # Excel Column: Rating (Power Rating)
            'Rating': self.extract_field_value(clean_text, [
                r'([0-9]+)\s*KVA',
                r'Rating[:\s]*([0-9]+)',
                r'Power[:\s]*([0-9]+)'
            ]),
            # Excel Column: In Service Date (Installation/Commissioning Date)
            'In Service Date': self.extract_field_value(clean_text, [
                r'Date\s*[Oo]f\s*Commissioning[:\s]*([0-9\-/]+)',
                r'Date\s*[Oo]f\s*Installation[:\s]*([0-9\-/]+)',
                r'Commissioning[:\s]*([0-9\-/]+)',
                r'Installation[:\s]*([0-9\-/]+)'
            ]),
            # Excel Column: OEM (Original Equipment Manufacturer)
            'OEM': self.extract_field_value(clean_text, [
                r'OEM[:\s]*([A-Za-z\s]+)',
                r'Manufacturer[:\s]*([A-Za-z\s]+)',
                r'(Cross.*?World)'  # Default to Cross-world if found
            ]),
            # Excel Column: Customer
            'Customer': self.extract_field_value(clean_text, [
                r'Customer\s*Name[:\s&]*([^:]+?)(?:Address|Tel|Contact)',
                r'Customer[:\s]*([^:]+?)(?:Address|Tel)',
                r'To[,:\s]*([^,\n]+?)(?:Project|Address)'
            ]),
            # Excel Column: Industry (Business Type)
            'Industry': self.extract_field_value(clean_text, [
                r'Industry[:\s]*([A-Za-z\s]+)',
                r'Business\s*Type[:\s]*([A-Za-z\s]+)',
                r'Sector[:\s]*([A-Za-z\s]+)'
            ]),
            # Excel Column: Contact Name
            'Contact Name': self.extract_field_value(clean_text, [
                r'Contact\s*Name[:\s]*([A-Za-z\s]+)',
                r'Contact\s*Person[:\s]*([A-Za-z\s]+)',
                r'Representative[:\s]*([A-Za-z\s]+)'
            ]),
            # Excel Column: Contact Number
            'Contact Number': self.extract_field_value(clean_text, [
                r'Contact\s*No[:\s]*([0-9\-\+\s]+)',
                r'Tel[:\s]*([0-9\-\+\s]+)',
                r'Phone[:\s]*([0-9\-\+\s]+)',
                r'Mobile[:\s]*([0-9\-\+\s]+)'
            ]),
            # Excel Column: Address
            'Address': self.extract_field_value(clean_text, [
                r'Address[:\s]*([^:]+?)(?:Tel|Contact|City|State)',
                r'Customer Name.*?Address[:\s]*([^:]+?)(?:Tel|Contact)',
                r'Location[:\s]*([^:]+?)(?:Tel|Contact)'
            ]),
            # Excel Column: City
            'City': self.extract_field_value(clean_text, [
                r'City[:\s]*([A-Za-z\s]+)',
                r'([A-Za-z]+)_[A-Za-z]+\.pdf',  # Extract from filename pattern
                r'Place\s*[Oo]f\s*Installation[:\s]*([^:,]+?)(?:,|Date|$)'
            ]),
            # Excel Column: State/Region
            'State': self.extract_field_value(clean_text, [
                r'State[:\s]*([A-Za-z\s]+)',
                r'Region[:\s]*([A-Za-z\s]+)',
                r'District[:\s]*([A-Za-z\s]+)'
            ]),
            # Excel Column: Branch
            'Branch': self.extract_field_value(clean_text, [
                r'Branch[:\s]*([A-Za-z\s]+)',
                r'Office[:\s]*([A-Za-z\s]+)',
                r'Service\s*Center[:\s]*([A-Za-z\s]+)'
            ]),
            # Excel Column: Warranty
            'Warranty': self.extract_field_value(clean_text, [
                r'Warranty\s*Expiration[:\s]*([0-9\-/]+)',
                r'Warranty.*?([0-9]{1,2}[-/][0-9]{1,2}[-/][0-9]{2,4})',
                r'Warranty[:\s]*([0-9]+\s*(?:year|month|yr))'
            ]),
            # Additional fields for reference
            'product_id': self.extract_field_value(clean_text, [
                r'Product\s*ID[:\s]*([A-Z0-9\/]+)',
                r'Plant\s*No[:\s]*([A-Z0-9\/]+)',
                r'Product.*?Plant.*?No[:\s]*([A-Z0-9\/]+)'
            ]),
            'project_name': self.extract_field_value(clean_text, [
                r'Project\s*Name[:\s]*([^:]+?)(?:Address|Model|Date)',
                r'Project[:\s]*([^:]+?)(?:Model|Address)'
            ])
        }
        
        # Clean up empty strings and normalize dates
        for key, value in data.items():
            if isinstance(value, str):
                data[key] = value.strip() if value else ""
        
        return data
    
    def process_all_pdfs(self, folder_path, output_excel_path):
        """Process all PDF files in a folder and create Excel output"""
        folder_path = Path(folder_path)
        all_data = []
        
        # Get all PDF files
        pdf_files = list(folder_path.glob("*.pdf"))
        logger.info(f"Found {len(pdf_files)} PDF files to process")
        
        for i, pdf_file in enumerate(pdf_files, 1):
            try:
                logger.info(f"Processing {i}/{len(pdf_files)}: {pdf_file.name}")
                data = self.parse_generator_data(pdf_file)
                all_data.append(data)
                
            except Exception as e:
                logger.error(f"Error processing {pdf_file.name}: {e}")
                # Add error entry with all required Excel columns
                error_data = {'file_name': pdf_file.name, 'error': str(e)}
                excel_columns = ['ESN', 'Model', 'Engine Family', 'Application', 'Rating', 
                               'In Service Date', 'OEM', 'Customer', 'Industry', 'Contact Name',
                               'Contact Number', 'Address', 'City', 'State', 'Branch', 'Warranty',
                               'product_id', 'project_name']
                for key in excel_columns:
                    if key not in error_data:
                        error_data[key] = ""
                all_data.append(error_data)
        
        # Create DataFrame
        df = pd.DataFrame(all_data)
        
        # Define column order to match Excel template (Annexure H)
        column_order = [
            'file_name',           # For reference (not in Excel template)
            'ESN',                 # Engine Serial Number
            'Model',               # Engine Model
            'Engine Family',       # Engine Brand/Family
            'Application',         # Generator Application/Type
            'Rating',              # Power Rating (KVA)
            'In Service Date',     # Installation/Commissioning Date
            'OEM',                 # Original Equipment Manufacturer
            'Customer',            # Customer Name
            'Industry',            # Industry/Business Type
            'Contact Name',        # Contact Person Name
            'Contact Number',      # Contact Phone Number
            'Address',             # Customer Address
            'City',                # City
            'State',               # State/Region
            'Branch',              # Service Branch
            'Warranty',            # Warranty Information
            'product_id',          # Additional reference field
            'project_name'         # Additional reference field
        ]
        
        # Reorder columns (only include columns that exist)
        existing_columns = [col for col in column_order if col in df.columns]
        df = df[existing_columns]
        
        # Save to Excel with template-compatible format
        with pd.ExcelWriter(output_excel_path, engine='openpyxl') as writer:
            # Create a copy that matches the Excel template exactly
            excel_df = df.copy()
            
            # Only keep columns that match the Excel template
            template_columns = ['ESN', 'Model', 'Engine Family', 'Application', 'Rating', 
                              'In Service Date', 'OEM', 'Customer', 'Industry', 'Contact Name',
                              'Contact Number', 'Address', 'City', 'State', 'Branch', 'Warranty']
            
            # Add missing template columns with empty values
            for col in template_columns:
                if col not in excel_df.columns:
                    excel_df[col] = ""
            
            # Add missing columns from template that we don't extract
            missing_cols = ['S. N.', 'Build List', 'Region', 'Distance', 'Under AMC/ O&M', 
                           'Running Hours ', 'Date ']
            for col in missing_cols:
                excel_df[col] = ""
            
            # Reorder to match template exactly
            final_columns = ['S. N.', 'ESN', 'Model', 'Engine Family', 'Build List', 'Application', 
                           'Rating', 'In Service Date', 'OEM', 'Customer', 'Industry', 'Contact Name', 
                           'Contact Number', 'Address', 'City', 'State', 'Region', 'Branch', 'Distance', 
                           'Under AMC/ O&M', 'Warranty', 'Running Hours ', 'Date ']
            
            # Add serial numbers
            excel_df['S. N.'] = range(1, len(excel_df) + 1)
            
            # Select and reorder columns
            excel_df = excel_df[final_columns]
            
            # Save both the complete data and template-compatible version
            df.to_excel(writer, sheet_name='Complete_Data', index=False)
            excel_df.to_excel(writer, sheet_name='Template_Format', index=False)
            
            # Auto-adjust column widths for both sheets
            for sheet_name in ['Complete_Data', 'Template_Format']:
                worksheet = writer.sheets[sheet_name]
                for column in worksheet.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = min(max_length + 2, 50)
                    worksheet.column_dimensions[column_letter].width = adjusted_width
        
        logger.info(f"Excel file created: {output_excel_path}")
        logger.info(f"Processed {len(all_data)} files successfully")
        
        return df

# Usage example
def main():
    # Configure paths
    PDF_FOLDER_PATH = "Remain_01"  # Update this path
    OUTPUT_EXCEL_PATH = "generator_database.xlsx"
    
    # For Windows users, uncomment and update the tesseract path
    TESSERACT_PATH = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
    parser = GeneratorDataParser(tesseract_path=TESSERACT_PATH)
    
    # For Mac/Linux users
    # parser = GeneratorDataParser()
    
    # Process all PDFs
    try:
        df = parser.process_all_pdfs(PDF_FOLDER_PATH, OUTPUT_EXCEL_PATH)
        print(f"\n✅ Success! Processed {len(df)} files")
        print(f"📊 Excel file saved as: {OUTPUT_EXCEL_PATH}")
        
        # Display summary
        print(f"\n📋 Summary:")
        print(f"Total files processed: {len(df)}")
        print(f"Files with customer names: {df['Customer'].notna().sum()}")
        print(f"Files with engine serial numbers: {df['ESN'].notna().sum()}")
        print(f"Files with contact numbers: {df['Contact Number'].notna().sum()}")
        print(f"Files with addresses: {df['Address'].notna().sum()}")
        
    except Exception as e:
        print(f"❌ Error: {e}")

if __name__ == "__main__":
    main()