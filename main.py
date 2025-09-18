#!/usr/bin/env python3
"""
LST Data Capture - Enterprise Data Processing Pipeline

A comprehensive automation system for processing Loan Servicing Transfer (LST) data
from multiple sources including SharePoint and Azure Blob Storage. This application
demonstrates advanced data processing, cloud integration, and enterprise automation.

Key Features:
- SharePoint Online integration for automated file discovery
- Azure Blob Storage operations with concurrent processing
- Advanced Excel manipulation using Win32 COM automation
- Complex data consolidation with business logic rules
- Multi-sheet Excel processing and schema normalization
- Robust error handling and retry mechanisms

Author: Zachary Hada
"""

import os
import pandas as pd
import openpyxl
from openpyxl import Workbook
from azure.storage.blob import BlobServiceClient
from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.user_credential import UserCredential
from office365.sharepoint.files.file import File
from io import StringIO, BytesIO
from datetime import datetime, timedelta
import logging
import time
import warnings
from dotenv import load_dotenv
from concurrent.futures import ThreadPoolExecutor
from collections import Counter
import win32com.client

# Suppress pandas warnings for cleaner output
warnings.simplefilter("ignore", pd.errors.PerformanceWarning)
warnings.simplefilter(action='ignore', category=FutureWarning)

# Load environment variables
load_dotenv()

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('lst_processing.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

class SharePointIntegrator:
    """
    Handles SharePoint Online integration for automated file discovery and download.
    Includes retry mechanisms and concurrent processing capabilities.
    """
    
    def __init__(self):
        self.username = os.getenv('SHAREPOINT_USERNAME')
        self.password = os.getenv('SHAREPOINT_PASSWORD')
        self.sharepoint_url = os.getenv('SHAREPOINT_URL')
        self.sharepoint_site = os.getenv('SHAREPOINT_SITE')
        self.sharepoint_site_name = os.getenv('SHAREPOINT_SITE_NAME')
        self.sharepoint_doc = os.getenv('SHAREPOINT_DOC')
        
    def authenticate(self):
        """Authenticate with SharePoint with retry logic."""
        conn = None
        for attempt in range(3):
            try:
                conn = ClientContext(self.sharepoint_site).with_credentials(
                    UserCredential(self.username, self.password)
                )
                logger.info("SharePoint authentication successful")
                break
            except Exception as e:
                logger.warning(f"SharePoint auth attempt {attempt + 1} failed: {e}")
                time.sleep(5)
        
        if not conn:
            raise Exception("Failed to authenticate with SharePoint after 3 attempts.")
        return conn
    
    def get_files_list(self, folder_name):
        """Get list of files from SharePoint folder."""
        conn = self.authenticate()
        target_folder_url = f'{self.sharepoint_doc}/{folder_name}'
        root_folder = conn.web.get_folder_by_server_relative_url(target_folder_url)
        root_folder.expand(["Files", "Folders"]).get().execute_query()
        return root_folder.files
    
    def get_folder_list(self, folder_name):
        """Get list of subfolders from SharePoint folder."""
        conn = self.authenticate()
        target_folder_url = f'{self.sharepoint_doc}/{folder_name}'
        root_folder = conn.web.get_folder_by_server_relative_url(target_folder_url)
        root_folder.expand(["Folders"]).get().execute_query()
        return root_folder.folders
    
    def download_file(self, file_name, folder_name):
        """Download file from SharePoint with retry logic."""
        conn = self.authenticate()
        file_url = f'/sites/{self.sharepoint_site_name}/{self.sharepoint_doc}/{folder_name}/{file_name}'
        
        for attempt in range(3):
            try:
                file = File.open_binary(conn, file_url)
                logger.info(f"Downloaded: {file_name}")
                return file
            except Exception as e:
                logger.warning(f"Download attempt {attempt + 1} failed for {file_name}: {e}")
                time.sleep(5)
        
        logger.error(f"Failed to download {file_name} after 3 attempts")
        return None
    
    def discover_and_sync_files(self, base_folder, azure_uploader, target_path):
        """
        Recursively discover files in SharePoint and sync to Azure.
        Implements intelligent filtering for DATA folders.
        """
        discovered_files = 0
        visited_folders = set()
        
        def process_folder(folder_name, visited=None):
            nonlocal discovered_files
            if visited is None:
                visited = set()
            
            if folder_name in visited:
                return
            visited.add(folder_name)
            
            try:
                files = self.get_files_list(folder_name)
                folders = self.get_folder_list(folder_name)
                
                # Process files if this is a DATA folder
                if "DATA" == os.path.basename(folder_name).upper():
                    for file in files:
                        if file.name.endswith('.xlsx'):
                            response = self.download_file(file.name, folder_name)
                            if response:
                                azure_uploader.upload_file_to_blob(
                                    response.content, 
                                    f"{target_path}/{file.name}"
                                )
                                discovered_files += 1
                
                # Process subfolders
                for folder in folders:
                    subfolder_path = f"{folder_name}/{folder.name}"
                    if subfolder_path not in visited:
                        process_folder(subfolder_path, visited)
                        
            except Exception as e:
                logger.error(f"Error processing folder {folder_name}: {e}")
        
        process_folder(base_folder)
        logger.info(f"Discovered and synced {discovered_files} files from SharePoint")

class ExcelAdvancedProcessor:
    """
    Advanced Excel processing using Win32 COM automation.
    Handles complex sheet structures and extracts metadata from LST worksheets.
    """
    
    @staticmethod
    def extract_lst_metadata(excel_file_stream):
        """
        Extract metadata from LST1 or LST worksheets using Win32 COM automation.
        Returns version number, rehab status, and guarantor notes.
        """
        try:
            # Initialize Excel application
            excel_app = win32com.client.Dispatch("Excel.Application")
            excel_app.Visible = False
            excel_app.DisplayAlerts = False
            
            # Save stream to temporary file
            temp_file = f"temp_{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx"
            with open(temp_file, "wb") as f:
                f.write(excel_file_stream.getvalue())
            
            # Open workbook
            wb = excel_app.Workbooks.Open(temp_file)
            
            # Find LST1 or LST worksheet
            sheet_name = None
            for ws_name in ["LST1", "LST"]:
                try:
                    ws = wb.Worksheets(ws_name)
                    sheet_name = ws_name
                    break
                except:
                    continue
            
            if sheet_name is None:
                logger.warning("No LST1 or LST worksheet found")
                wb.Close(False)
                excel_app.Quit()
                os.remove(temp_file)
                return None, None, None
            
            # Search for metadata
            version_number = None
            rehab_construction_status = None
            guarantor_notes = None
            
            used_range = ws.UsedRange
            rows = used_range.Rows.Count
            cols = used_range.Columns.Count
            
            for row in range(1, rows + 1):
                for col in range(1, cols + 1):
                    cell_value = ws.Cells(row, col).Value
                    
                    # Check for version number containing "v1."
                    if cell_value and isinstance(cell_value, str) and "v1." in cell_value:
                        version_number = cell_value
                    
                    # Check for "Improvement Status"
                    if cell_value and isinstance(cell_value, str) and "Improvement Status" in cell_value:
                        right_cell = ws.Cells(row, col + 1).Value
                        rehab_construction_status = right_cell
                    
                    # Check for "Guarantor Notes"
                    if cell_value and isinstance(cell_value, str) and "Gauruntor Notes" in cell_value:
                        right_cell = ws.Cells(row, col + 1).Value
                        guarantor_notes = right_cell
            
            # Cleanup
            wb.Close(False)
            excel_app.Quit()
            os.remove(temp_file)
            
            return version_number, rehab_construction_status, guarantor_notes
            
        except Exception as e:
            logger.error(f"Error extracting LST metadata: {e}")
            # Cleanup on error
            if 'wb' in locals():
                try:
                    wb.Close(False)
                except:
                    pass
            if 'excel_app' in locals():
                try:
                    excel_app.Quit()
                except:
                    pass
            if 'temp_file' in locals() and os.path.exists(temp_file):
                try:
                    os.remove(temp_file)
                except:
                    pass
            return None, None, None

class LSTDataProcessor:
    """
    Main processor for LST data consolidation and transformation.
    Handles complex multi-sheet Excel files and applies business logic.
    """
    
    def __init__(self, azure_connection_string, container_name):
        self.blob_service_client = BlobServiceClient.from_connection_string(azure_connection_string)
        self.container_client = self.blob_service_client.get_container_client(container_name)
        self.processed_files = 0
        self.excel_processor = ExcelAdvancedProcessor()
        
    def upload_file_to_blob(self, data, blob_name):
        """Upload file data to Azure blob storage."""
        try:
            blob_client = self.container_client.get_blob_client(blob_name)
            blob_client.upload_blob(data, overwrite=True)
            logger.info(f"Uploaded to blob: {blob_name}")
        except Exception as e:
            logger.error(f"Failed to upload {blob_name}: {e}")
            raise
    
    def process_complex_excel_structure(self, df):
        """
        Process complex Excel structures with multiple advance types.
        Splits DataFrames based on advance type headers and normalizes columns.
        """
        df_list = []
        current_df = []
        current_header = None
        
        # Split DataFrame based on advance type headers
        for _, row in df.iterrows():
            if isinstance(row[0], str) and ("Total Number of Advances" in row[0] or "Advance Type" in row[0]):
                # Save current DataFrame if it has data
                if current_df:
                    df_list.append(pd.DataFrame(current_df, columns=current_header))
                    current_df = []
                # Set new header
                current_header = row.tolist()
            else:
                current_df.append(row.tolist())
        
        # Append last DataFrame
        if current_df:
            df_list.append(pd.DataFrame(current_df, columns=current_header))
        
        # Normalize columns across all DataFrames
        all_columns = set()
        for df in df_list:
            all_columns.update(df.columns)
        
        # Add missing columns and handle duplicates
        normalized_dfs = []
        for df in df_list:
            # Add missing columns with "n/a" values
            for col in all_columns - set(df.columns):
                df[col] = "n/a"
            
            # Remove duplicate columns
            df = df.loc[:, ~df.columns.duplicated(keep='first')]
            normalized_dfs.append(df)
        
        # Concatenate all DataFrames
        if normalized_dfs:
            concatenated_df = pd.concat(normalized_dfs, ignore_index=True)
            # Remove header rows (every 3rd row based on structure)
            concatenated_df = concatenated_df.drop(index=[1, 3, 5])
            return pd.DataFrame([concatenated_df.columns.tolist()] + concatenated_df.values.tolist())
        
        return pd.DataFrame()
    
    def process_active_loans(self, target_path):
        """
        Process active loan data with advanced Excel manipulation.
        Includes LST metadata extraction and complex business logic.
        """
        logger.info("Starting active loan processing...")
        directory_prefix = f"{target_path}/"
        data_blocks = []
        metadata_lists = {'versions': [], 'rehab_statuses': [], 'guarantor_notes': []}
        
        for blob in self.container_client.list_blobs(name_starts_with=directory_prefix):
            try:
                if blob.name.endswith('.xlsx'):
                    # Download blob to memory
                    blob_client = self.container_client.get_blob_client(blob.name)
                    blob_stream = BytesIO()
                    blob_client.download_blob().readinto(blob_stream)
                    blob_stream.seek(0)
                    
                    # Extract LST metadata using COM automation
                    version, rehab_status, guarantor_notes = self.excel_processor.extract_lst_metadata(blob_stream)
                    metadata_lists['versions'].append(version)
                    metadata_lists['rehab_statuses'].append(rehab_status)
                    metadata_lists['guarantor_notes'].append(guarantor_notes)
                    
                    # Reset stream for pandas processing
                    blob_stream.seek(0)
                    
                    # Read Excel data
                    df = pd.read_excel(blob_stream, sheet_name='DATA', header=None)
                    df = df.iloc[[0, 1, 4, 7, 10]]  # Select specific rows
                    df.columns = df.iloc[0]
                    df = df.loc[:, ~df.columns.duplicated()]
                    
                    # Add metadata to DataFrame
                    df['Version Number'] = version
                    df['Rehab/Construction Status'] = rehab_status
                    df['Guarantor Notes'] = guarantor_notes
                    
                    data_blocks.append(df)
                    self.processed_files += 1
                    logger.info(f"Processed: {blob.name}")
                    
            except Exception as e:
                logger.error(f"Error processing {blob.name}: {e}")
                continue
        
        return self.consolidate_data_blocks(data_blocks)
    
    def process_closed_loans(self, target_path):
        """
        Process closed loan data with complex multi-sheet handling.
        Handles advance type variations and data normalization.
        """
        logger.info("Starting closed loan processing...")
        directory_prefix = f"{target_path}/"
        data_blocks = []
        
        for blob in self.container_client.list_blobs(name_starts_with=directory_prefix):
            try:
                if blob.name.endswith('.xlsx'):
                    # Download and process blob
                    blob_client = self.container_client.get_blob_client(blob.name)
                    blob_stream = BytesIO()
                    blob_client.download_blob().readinto(blob_stream)
                    blob_stream.seek(0)
                    
                    # Read and process complex Excel structure
                    df = pd.read_excel(blob_stream, sheet_name='DATA', header=None)
                    
                    # Ensure minimum 15 rows
                    if len(df) < 15:
                        missing_rows = 15 - len(df)
                        empty_rows = pd.DataFrame([[None] * df.shape[1]] * missing_rows, columns=df.columns)
                        df = pd.concat([df, empty_rows], ignore_index=True)
                    
                    # Process complex structure
                    processed_df = self.process_complex_excel_structure(df)
                    
                    if not processed_df.empty:
                        # Select specific rows and set columns
                        processed_df = processed_df.iloc[[0, 1, 2, 3, 4]]
                        processed_df.columns = processed_df.iloc[0]
                        data_blocks.append(processed_df)
                        self.processed_files += 1
                        logger.info(f"Processed: {blob.name}")
                    
            except Exception as e:
                logger.error(f"Error processing {blob.name}: {e}")
                continue
        
        return self.consolidate_data_blocks(data_blocks)
    
    def consolidate_data_blocks(self, data_blocks):
        """
        Consolidate multiple DataFrames with business logic application.
        Handles column standardization and field combinations.
        """
        if not data_blocks:
            logger.warning("No data blocks to consolidate")
            return pd.DataFrame()
        
        # Get standardized column headers
        column_headers = self.get_standardized_columns()
        
        # Reindex each DataFrame to match master columns
        reindexed_blocks = [df.reindex(columns=column_headers) for df in data_blocks]
        
        # Concatenate all DataFrames
        combined_df = pd.concat(reindexed_blocks, ignore_index=True)
        
        # Remove header rows (every 5th row)
        rows_to_delete = [i for i in range(len(combined_df)) if i % 5 == 0]
        combined_df = combined_df.drop(index=rows_to_delete)
        
        # Apply business logic for field combinations
        combined_df = self.apply_business_logic(combined_df)
        
        logger.info(f"Consolidated {len(data_blocks)} data blocks into {len(combined_df)} rows")
        return combined_df
    
    def apply_business_logic(self, df):
        """
        Apply sophisticated business logic for loan data consolidation.
        Combines related fields with intelligent fallback logic.
        """
        # Combine Loan ID fields with fallback logic
        df['Loan ID # Combo'] = df['Loan ID #'].replace(['', 'n/a'], pd.NA).combine_first(
            df['Loan Number'].replace(['', 'n/a'], pd.NA)
        )
        
        # Combine Lender Case ID fields
        df['Lender Case ID # Combo'] = df['Lender Case ID #'].replace(['', 'n/a'], pd.NA).combine_first(
            df['Lender Case ID#'].replace(['', 'n/a'], pd.NA)
        )
        
        # Combine Sponsor Parent fields
        df['Sponsor Parent'] = df['Sponsor Parent Name'].replace('', pd.NA).combine_first(
            df['Sponsor Entity Name'].replace('', pd.NA)
        )
        
        return df
    
    def get_standardized_columns(self):
        """
        Return standardized column headers for LST data.
        Comprehensive list covering all loan servicing transfer fields.
        """
        return [
            "Loan ID # Combo", "Lender Case ID # Combo", "Sponsor Parent", "Loan Number", 
            "Loan ID #", "Lender Case ID#", "Lender Case ID #", "Advance Number", 
            "Sponsor Parent Name", "Sponsor Entity Name", "Sponsor Tier", 
            "Property Street Address", "Property City", "Property State", "Property Zip",
            "Loan Product", "Asset Class", "Refinance or Purchase?", "Refinance Loan Taken Out",
            "Loan Amount", "LTV", "LTC", "LTARV", "Loan Term (months)", "Total Origination Points",
            "Current Index Rate (30-day)", "Margin", "Starting Interest Rate", "Interest Rate Floor",
            "LOAN AT FUNDING (Day-1 UPB)", "Est. Funding Date", "Interest Rate Type", 
            "Interest Rate Index", "Fixed Rate", "Sponsor Contact Name", "Borrowing Entity Name",
            "Approved Sponsor", "Annual Opp Potential or Approved Exp Limit", "Broker Fee",
            "Appraisal / BPO Fee", "TruePic?", "Construction Fee", "Construction Fee Override",
            "Max # of Draws", "Underwriting Fee", "Underwriting Fee Override", 
            "Approximate Escrow & Title Fees", "Fee Credit", "Environmental Report Needed",
            "Environmental Report Fee", "Feasible Report Needed", "Feasibility Report Fee",
            "TOTAL LENDER & THIRD PARTY FEES", "Required Transaction Deposit",
            "Required Transaction Deposit Override", "Purchase Price", "Cumulative Term",
            "Effective Term (months)", "Cumulative Effective Term", "Construction Duration (months)",
            "Term / Draw", "OTC Type", "Exit Strategy", "Points Paid at Loan Payoff",
            "Payment Type", "Prepayment Penalty", "Extension Discretion", "# of Extensions",
            "Extension Term (months)", "Points per Extension", "Existing Property Type",
            "Finished Property Type", "Property Rehab Type", "Existing # of Units",
            "Finished # of Units", "Rehab Status", "Purchase Date", "Existing Property Sq Footage",
            "Existing Property # Bedrooms", "Existing Property # Bathrooms", 
            "Finished Property Sq Footage", "Finished Property # Bedrooms", 
            "Finished Property # Bathrooms", "Cost Spent to Date", "Total Payoff Liens",
            "Project Equity", "Finance Cost Basis", "Finance Cost Basis Amount",
            "Interest Reserve (in months)", "Interest Reserve", "Interest Reserve Override",
            "Total Rehab Budget", "Construction Holdback (CHB)", "Total Cost", 
            "Total Project Costs", "Costs Spent", "Future Costs to be Spent by Borrower",
            "Value Creation", "Version Number", "Rehab/Construction Status", "Guarantor Notes"
            # ... Additional fields truncated for brevity
        ]

def main():
    """
    Main execution function demonstrating the complete LST processing pipeline.
    """
    try:
        # Load configuration
        azure_connection_string = os.getenv('AZURE_CONNECTION_STRING')
        container_name = os.getenv('CONTAINER_NAME', 'original-raw')
        
        if not azure_connection_string:
            raise ValueError("AZURE_CONNECTION_STRING environment variable is required")
        
        logger.info("🚀 Starting LST Data Capture Pipeline")
        
        # Initialize components
        sharepoint = SharePointIntegrator()
        processor = LSTDataProcessor(azure_connection_string, container_name)
        
        # Option 1: Sync from SharePoint (if configured)
        if all([sharepoint.username, sharepoint.password, sharepoint.sharepoint_site]):
            logger.info("📥 Syncing files from SharePoint...")
            sharepoint.discover_and_sync_files(
                'Sales Management Review', 
                processor, 
                'Active_LSTs'
            )
        
        # Option 2: Process Active Loans
        logger.info("📊 Processing Active Loans...")
        active_df = processor.process_active_loans('Active_LSTs')
        
        # Option 3: Process Closed Loans  
        logger.info("📋 Processing Closed Loans...")
        closed_df = processor.process_closed_loans('Closed_LSTs')
        
        # Save results
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        
        if not active_df.empty:
            active_filename = f'Active_Loans_{timestamp}.xlsx'
            active_df.to_excel(active_filename, index=False)
            logger.info(f"✅ Active loans saved: {active_filename} ({len(active_df)} rows)")
        
        if not closed_df.empty:
            closed_filename = f'Closed_Loans_{timestamp}.xlsx'
            closed_df.to_excel(closed_filename, index=False)
            logger.info(f"✅ Closed loans saved: {closed_filename} ({len(closed_df)} rows)")
        
        # Summary statistics
        logger.info(f"🎯 Processing Complete!")
        logger.info(f"   • Files processed: {processor.processed_files}")
        logger.info(f"   • Active loan records: {len(active_df) if not active_df.empty else 0}")
        logger.info(f"   • Closed loan records: {len(closed_df) if not closed_df.empty else 0}")
        
    except Exception as e:
        logger.error(f"❌ Pipeline failed: {e}")
        raise

if __name__ == "__main__":
    main()
