import pandas as pd
import os
from pathlib import Path
from parse import GeneratorDataParser
import logging

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

def process_multiple_folders():
    """Process all PDF folders and combine results"""
    
    # Configure parser
    TESSERACT_PATH = r'C:\Program Files\Tesseract-OCR\tesseract.exe'
    parser = GeneratorDataParser(tesseract_path=TESSERACT_PATH)
    
    # Define folders to process
    folders = ['Remain_01', 'Remain_02']
    all_combined_data = []
    
    for folder in folders:
        if os.path.exists(folder):
            logger.info(f"\n🔄 Processing folder: {folder}")
            try:
                # Process current folder
                folder_path = Path(folder)
                folder_data = []
                
                # Get all PDF files
                pdf_files = list(folder_path.glob("*.pdf"))
                logger.info(f"Found {len(pdf_files)} PDF files in {folder}")
                
                for i, pdf_file in enumerate(pdf_files, 1):
                    try:
                        logger.info(f"Processing {i}/{len(pdf_files)}: {pdf_file.name}")
                        data = parser.parse_generator_data(pdf_file)
                        data['source_folder'] = folder  # Add source folder info
                        folder_data.append(data)
                        
                    except Exception as e:
                        logger.error(f"Error processing {pdf_file.name}: {e}")
                        # Add error entry
                        error_data = {'file_name': pdf_file.name, 'error': str(e), 'source_folder': folder}
                        excel_columns = ['ESN', 'Model', 'Engine Family', 'Application', 'Rating', 
                                       'In Service Date', 'OEM', 'Customer', 'Industry', 'Contact Name',
                                       'Contact Number', 'Address', 'City', 'State', 'Branch', 'Warranty',
                                       'product_id', 'project_name']
                        for key in excel_columns:
                            if key not in error_data:
                                error_data[key] = ""
                        folder_data.append(error_data)
                
                # Add folder data to combined data
                all_combined_data.extend(folder_data)
                logger.info(f"✅ Completed {folder}: {len(folder_data)} files processed")
                
            except Exception as e:
                logger.error(f"Error processing folder {folder}: {e}")
        else:
            logger.warning(f"⚠️ Folder {folder} not found")
    
    # Create combined DataFrame
    if all_combined_data:
        df = pd.DataFrame(all_combined_data)
        
        # Define column order
        column_order = [
            'source_folder', 'file_name', 'ESN', 'Model', 'Engine Family', 'Application', 'Rating', 
            'In Service Date', 'OEM', 'Customer', 'Industry', 'Contact Name',
            'Contact Number', 'Address', 'City', 'State', 'Branch', 'Warranty',
            'product_id', 'project_name'
        ]
        
        # Reorder columns (only include columns that exist)
        existing_columns = [col for col in column_order if col in df.columns]
        df = df[existing_columns]
        
        # Create output file
        output_file = "all_generators_combined.xlsx"
        
        # Save to Excel with multiple sheets
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            # Complete data with all columns
            df.to_excel(writer, sheet_name='All_Generators', index=False)
            
            # Template-compatible format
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
            excel_df.to_excel(writer, sheet_name='Template_Format', index=False)
            
            # Create summary by folder
            summary_df = df.groupby('source_folder').agg({
                'file_name': 'count',
                'Customer': lambda x: x.notna().sum(),
                'ESN': lambda x: x.notna().sum(),
                'Contact Number': lambda x: x.notna().sum()
            }).rename(columns={
                'file_name': 'Total_Files',
                'Customer': 'Files_with_Customer',
                'ESN': 'Files_with_ESN',
                'Contact Number': 'Files_with_Contact'
            })
            summary_df.to_excel(writer, sheet_name='Summary_by_Folder')
            
            # Auto-adjust column widths for all sheets
            for sheet_name in writer.sheets:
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
        
        logger.info(f"\n🎉 SUCCESS! Combined Excel file created: {output_file}")
        logger.info(f"📊 Total files processed: {len(df)}")
        logger.info(f"📋 Summary by folder:")
        for folder in folders:
            folder_count = len(df[df['source_folder'] == folder])
            if folder_count > 0:
                logger.info(f"   {folder}: {folder_count} files")
        
        return df
    else:
        logger.error("❌ No data was processed!")
        return None

if __name__ == "__main__":
    df = process_multiple_folders()
    if df is not None:
        print(f"\n✅ Processing complete!")
        print(f"📄 Total generator records: {len(df)}")
        print(f"💾 Output file: all_generators_combined.xlsx")
    else:
        print("\n❌ Processing failed!")
