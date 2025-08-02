"""
Executive Template Formatter - Annexure H Engine Population
Professional data extraction and formatting to match exact template specifications
Author: Senior Data Analyst
Date: July 31, 2025
"""

import pandas as pd
import os
from pathlib import Path
from parse import GeneratorDataParser
import logging
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
import re

# Configure professional logging
logging.basicConfig(
    level=logging.INFO, 
    format='%(asctime)s - [%(levelname)s] - %(message)s',
    handlers=[
        logging.FileHandler('template_processing.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

class ExecutiveTemplateFormatter:
    """Professional formatter for Annexure H Engine Population Template"""
    
    def __init__(self):
        """Initialize the executive formatter with template specifications"""
        self.template_file = "Annexure H - Engine Population Template.xls"
        self.tesseract_path = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
        
        # Exact column structure from Annexure H template
        self.template_columns = [
            'S. N.',
            'ESN', 
            'Model',
            'Engine Family',
            'Build List',
            'Application',
            'Rating',
            'In Service Date',
            'OEM',
            'Customer',
            'Industry',
            'Contact Name',
            'Contact Number',
            'Address',
            'City',
            'State',
            'Region',
            'Branch',
            'Distance',
            'Under AMC/ O&M',
            'Warranty',
            'Running Hours ',
            'Date '
        ]
        
        # Data mapping from extracted fields to template columns
        self.field_mapping = {
            'ESN': 'ESN',
            'Model': 'Model', 
            'Engine Family': 'Engine Family',
            'Application': 'Application',
            'Rating': 'Rating',
            'In Service Date': 'In Service Date',
            'OEM': 'OEM',
            'Customer': 'Customer',
            'Industry': 'Industry',
            'Contact Name': 'Contact Name',
            'Contact Number': 'Contact Number',
            'Address': 'Address',
            'City': 'City',
            'State': 'State',
            'Branch': 'Branch',
            'Warranty': 'Warranty'
        }
        
    def load_template_structure(self):
        """Load and analyze the original template structure"""
        try:
            template_df = pd.read_excel(self.template_file)
            logger.info(f"✓ Template loaded: {template_df.shape[1]} columns identified")
            return template_df
        except Exception as e:
            logger.error(f"✗ Failed to load template: {e}")
            return None
    
    def extract_data_from_folders(self, folders):
        """Extract data from PDF folders with professional error handling"""
        parser = GeneratorDataParser(tesseract_path=self.tesseract_path)
        all_data = []
        
        for folder in folders:
            if not os.path.exists(folder):
                logger.warning(f"⚠ Folder not found: {folder}")
                continue
                
            logger.info(f"📁 Processing folder: {folder}")
            folder_path = Path(folder)
            pdf_files = list(folder_path.glob("*.pdf"))
            
            if not pdf_files:
                logger.warning(f"⚠ No PDF files found in {folder}")
                continue
                
            logger.info(f"📄 Found {len(pdf_files)} PDF files in {folder}")
            
            for i, pdf_file in enumerate(pdf_files, 1):
                try:
                    logger.info(f"   Processing [{i:3d}/{len(pdf_files):3d}]: {pdf_file.name}")
                    
                    # Extract data using existing parser
                    data = parser.parse_generator_data(pdf_file)
                    data['source_folder'] = folder
                    data['processing_status'] = 'SUCCESS'
                    
                    all_data.append(data)
                    
                except Exception as e:
                    logger.error(f"   ✗ Error processing {pdf_file.name}: {e}")
                    
                    # Create error record with placeholder data
                    error_record = {
                        'file_name': pdf_file.name,
                        'source_folder': folder,
                        'processing_status': 'ERROR',
                        'error_details': str(e)
                    }
                    
                    # Add empty fields for template columns
                    for field in self.field_mapping.keys():
                        error_record[field] = '[PROCESSING ERROR]'
                    
                    all_data.append(error_record)
            
            logger.info(f"✓ Completed {folder}: {len(pdf_files)} files processed")
        
        return all_data
    
    def clean_and_standardize_data(self, data):
        """Clean and standardize extracted data to professional standards"""
        cleaned_data = []
        
        for record in data:
            cleaned_record = record.copy()
            
            # Standardize data fields
            for field, template_col in self.field_mapping.items():
                value = record.get(field, '')
                
                if pd.isna(value) or value == '' or value is None:
                    cleaned_record[field] = '[TO BE CONFIRMED]'
                elif value == '[PROCESSING ERROR]':
                    cleaned_record[field] = '[PROCESSING ERROR]'
                else:
                    # Clean and standardize the value
                    cleaned_value = str(value).strip()
                    
                    # Specific cleaning rules by field type
                    if field == 'Contact Number':
                        cleaned_value = self._clean_phone_number(cleaned_value)
                    elif field == 'Rating':
                        cleaned_value = self._clean_rating(cleaned_value)
                    elif field in ['In Service Date', 'Warranty']:
                        cleaned_value = self._clean_date(cleaned_value)
                    elif field == 'Customer':
                        cleaned_value = self._clean_customer_name(cleaned_value)
                    
                    cleaned_record[field] = cleaned_value
            
            cleaned_data.append(cleaned_record)
        
        return cleaned_data
    
    def _clean_phone_number(self, phone):
        """Standardize phone number format"""
        if not phone or phone in ['[TO BE CONFIRMED]', '[PROCESSING ERROR]']:
            return phone
        
        # Remove non-numeric characters except + and -
        cleaned = re.sub(r'[^\d\+\-]', '', str(phone))
        return cleaned if cleaned else '[TO BE CONFIRMED]'
    
    def _clean_rating(self, rating):
        """Standardize rating format"""
        if not rating or rating in ['[TO BE CONFIRMED]', '[PROCESSING ERROR]']:
            return rating
        
        # Extract numeric value and add KVA if missing
        match = re.search(r'(\d+)', str(rating))
        if match:
            value = match.group(1)
            if 'kva' not in str(rating).lower():
                return f"{value} KVA"
            return str(rating).upper()
        
        return '[TO BE CONFIRMED]'
    
    def _clean_date(self, date_str):
        """Standardize date format"""
        if not date_str or date_str in ['[TO BE CONFIRMED]', '[PROCESSING ERROR]']:
            return date_str
        
        # Basic date cleaning - preserve existing format
        cleaned = str(date_str).strip()
        return cleaned if cleaned else '[TO BE CONFIRMED]'
    
    def _clean_customer_name(self, name):
        """Standardize customer name format"""
        if not name or name in ['[TO BE CONFIRMED]', '[PROCESSING ERROR]']:
            return name
        
        # Clean customer name - proper case and remove extra spaces
        cleaned = ' '.join(str(name).split())
        return cleaned if cleaned else '[TO BE CONFIRMED]'
    
    def create_executive_output(self, data, output_filename="Annexure_H_Executive_Report.xlsx"):
        """Create professional Excel output matching exact template format"""
        
        # Convert to DataFrame
        df = pd.DataFrame(data)
        
        # Create template-compliant DataFrame
        template_df = pd.DataFrame()
        
        # Add S. N. (Serial Number)
        template_df['S. N.'] = range(1, len(df) + 1)
        
        # Map extracted data to template columns
        for template_col in self.template_columns[1:]:  # Skip S. N. as we already added it
            if template_col in self.field_mapping.values():
                # Find the corresponding extracted field
                extracted_field = next(
                    (k for k, v in self.field_mapping.items() if v == template_col), 
                    None
                )
                if extracted_field and extracted_field in df.columns:
                    template_df[template_col] = df[extracted_field]
                else:
                    template_df[template_col] = '[TO BE CONFIRMED]'
            else:
                # Fields not extracted - mark for manual entry
                template_df[template_col] = '[MANUAL ENTRY REQUIRED]'
        
        # Create Excel file with professional formatting
        with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
            
            # Main data sheet - exact template format
            template_df.to_excel(writer, sheet_name='Engine Population Data', index=False)
            
            # Processing summary sheet
            summary_df = pd.DataFrame({
                'Metric': [
                    'Total Records Processed',
                    'Successful Extractions',
                    'Processing Errors', 
                    'Records with Customer Data',
                    'Records with Engine Serial Numbers',
                    'Records with Contact Information',
                    'Completion Rate (%)'
                ],
                'Value': [
                    len(df),
                    len(df[df.get('processing_status', '') == 'SUCCESS']),
                    len(df[df.get('processing_status', '') == 'ERROR']),
                    len(df[df.get('Customer', '') != '[TO BE CONFIRMED]']),
                    len(df[df.get('ESN', '') != '[TO BE CONFIRMED]']),
                    len(df[df.get('Contact Number', '') != '[TO BE CONFIRMED]']),
                    f"{(len(df[df.get('processing_status', '') == 'SUCCESS']) / len(df) * 100):.1f}%"
                ]
            })
            summary_df.to_excel(writer, sheet_name='Executive Summary', index=False)
            
            # Data quality report
            quality_df = pd.DataFrame({
                'Field': list(self.field_mapping.keys()),
                'Completion Rate': [
                    f"{(len(df[df.get(field, '') != '[TO BE CONFIRMED]']) / len(df) * 100):.1f}%"
                    for field in self.field_mapping.keys()
                ],
                'Missing Count': [
                    len(df[df.get(field, '') == '[TO BE CONFIRMED]'])
                    for field in self.field_mapping.keys()
                ]
            })
            quality_df.to_excel(writer, sheet_name='Data Quality Report', index=False)
            
            # Source folder breakdown
            if 'source_folder' in df.columns:
                folder_summary = df.groupby('source_folder').agg({
                    'file_name': 'count',
                    'Customer': lambda x: sum(1 for v in x if v != '[TO BE CONFIRMED]'),
                    'ESN': lambda x: sum(1 for v in x if v != '[TO BE CONFIRMED]')
                }).rename(columns={
                    'file_name': 'Total Files',
                    'Customer': 'Customer Data Available',
                    'ESN': 'ESN Data Available'
                })
                folder_summary.to_excel(writer, sheet_name='Source Analysis')
        
        # Apply professional formatting
        self._apply_executive_formatting(output_filename)
        
        logger.info(f"✓ Executive report created: {output_filename}")
        return template_df
    
    def _apply_executive_formatting(self, filename):
        """Apply professional Excel formatting to match executive standards"""
        try:
            wb = load_workbook(filename)
            
            # Format main data sheet
            ws = wb['Engine Population Data']
            
            # Header formatting
            header_font = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
            header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
            header_alignment = Alignment(horizontal='center', vertical='center')
            
            # Apply header formatting
            for cell in ws[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment
            
            # Data formatting
            data_font = Font(name='Calibri', size=10)
            data_alignment = Alignment(horizontal='left', vertical='center')
            
            # Apply data formatting
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.font = data_font
                    cell.alignment = data_alignment
            
            # Auto-adjust column widths
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            wb.save(filename)
            logger.info("✓ Executive formatting applied successfully")
            
        except Exception as e:
            logger.error(f"✗ Formatting error: {e}")

def main():
    """Main execution function for executive template formatting"""
    logger.info("=" * 80)
    logger.info("ANNEXURE H - ENGINE POPULATION TEMPLATE FORMATTER")
    logger.info("Executive Data Extraction and Formatting System")
    logger.info("=" * 80)
    
    # Initialize formatter
    formatter = ExecutiveTemplateFormatter()
    
    # Load template structure
    template_structure = formatter.load_template_structure()
    if template_structure is None:
        logger.error("✗ Cannot proceed without template structure")
        return
    
    # Define folders to process
    folders_to_process = ['Remain_01', 'Remain_02']
    
    # Extract data from all folders
    logger.info("📊 PHASE 1: Data Extraction")
    raw_data = formatter.extract_data_from_folders(folders_to_process)
    
    if not raw_data:
        logger.error("✗ No data extracted from any folder")
        return
    
    # Clean and standardize data
    logger.info("🧹 PHASE 2: Data Cleaning and Standardization")
    cleaned_data = formatter.clean_and_standardize_data(raw_data)
    
    # Create executive output
    logger.info("📋 PHASE 3: Executive Report Generation")
    output_filename = "Annexure_H_Executive_Engine_Population.xlsx"
    final_df = formatter.create_executive_output(cleaned_data, output_filename)
    
    # Final summary
    logger.info("=" * 80)
    logger.info("EXECUTIVE SUMMARY")
    logger.info("=" * 80)
    logger.info(f"✓ Total records processed: {len(final_df)}")
    logger.info(f"✓ Template columns matched: {len(formatter.template_columns)}")
    logger.info(f"✓ Output file: {output_filename}")
    logger.info(f"✓ Processing log: template_processing.log")
    logger.info("=" * 80)
    logger.info("STATUS: EXECUTIVE REPORT READY FOR REVIEW")
    logger.info("=" * 80)

if __name__ == "__main__":
    main()
