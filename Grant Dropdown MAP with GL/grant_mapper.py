import pandas as pd
import os
import logging
from datetime import datetime

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

def load_excel_file(file_path):
    """
    Load Excel file and return a pandas DataFrame
    """
    try:
        return pd.read_excel(file_path)
    except FileNotFoundError:
        logging.error(f"File not found: {file_path}")
        raise
    except Exception as e:
        logging.error(f"Error loading file {file_path}: {str(e)}")
        raise

def save_excel_file(df, file_path):
    """
    Save DataFrame to Excel file
    """
    try:
        df.to_excel(file_path, index=False)
        logging.info(f"File saved successfully: {file_path}")
    except Exception as e:
        logging.error(f"Error saving file {file_path}: {str(e)}")
        raise

def match_bank_statements(drawdown_df, bank_df):
    """
    Match drawdown records to bank statements and update the bank DataFrame
    Returns the updated bank DataFrame and the number of matches
    Uses vectorized operations where possible for better performance
    """
    match_count = 0
    
    # Create a copy to avoid the SettingWithCopyWarning
    bank_df_copy = bank_df.copy()
    
    # Make sure the Grant Project No. column exists, if not, create it
    if 'Grant Project No.' not in bank_df_copy.columns:
        # Add Grant Project No. column after the "Name on Check" column or at the end if not found
        name_on_check_idx = -1
        if 'Name on Check' in bank_df_copy.columns:
            name_on_check_idx = list(bank_df_copy.columns).index('Name on Check')
            cols = list(bank_df_copy.columns)
            cols.insert(name_on_check_idx + 1, 'Grant Project No.')
            bank_df_copy = bank_df_copy.reindex(columns=cols)
            bank_df_copy['Grant Project No.'] = None
        else:
            bank_df_copy['Grant Project No.'] = None
    
    # Convert dates to datetime for proper comparison
    try:
        drawdown_df['Bank Date'] = pd.to_datetime(drawdown_df['Bank Date'], errors='coerce')
        bank_df_copy['Date'] = pd.to_datetime(bank_df_copy['Date'], errors='coerce')
        
        # Convert Deposit and Voucher Amount to numeric
        if 'Deposit' in bank_df_copy.columns:
            bank_df_copy['Deposit'] = pd.to_numeric(bank_df_copy['Deposit'], errors='coerce')
        
        if 'Voucher Amount' in drawdown_df.columns:
            drawdown_df['Voucher Amount'] = pd.to_numeric(drawdown_df['Voucher Amount'], errors='coerce')
            
    except Exception as e:
        logging.error(f"Error converting dates: {str(e)}")
        raise
    
    # First, filter the bank statements for potential matches based on description
    # This significantly reduces the number of comparisons
    filtered_bank_df = bank_df_copy.copy()
    
    # Apply description filter if we can
    if 'Description' in filtered_bank_df.columns:
        # Create a mask for rows where Description starts with the required pattern
        # Convert to string first to handle non-string values safely
        description_mask = filtered_bank_df['Description'].astype(str).str.startswith('MISC PAY XXXXX2463860103', na=False)
        filtered_bank_df = filtered_bank_df[description_mask].copy()
    
    logging.info(f"Found {len(filtered_bank_df)} bank entries with matching description pattern")
    
    # Track processing for performance
    total_entries = len(drawdown_df)
    logging.info(f"Processing {total_entries} drawdown entries for bank matching")
    
    # Process in batches to avoid timeouts
    batch_size = 50
    for batch_start in range(0, len(drawdown_df), batch_size):
        batch_end = min(batch_start + batch_size, len(drawdown_df))
        batch = drawdown_df.iloc[batch_start:batch_end]
        
        for _, drawdown_row in batch.iterrows():
            bank_date = drawdown_row['Bank Date']
            voucher_amount = drawdown_row['Voucher Amount']
            grant_project_no = drawdown_row['Grant Project No.']
            
            # Skip invalid entries
            if pd.isna(bank_date) or pd.isna(voucher_amount):
                continue
            
            # Find matches in the filtered bank entries
            matches = filtered_bank_df[
                (filtered_bank_df['Date'] == bank_date) & 
                (abs(filtered_bank_df['Deposit'] - voucher_amount) < 0.01)
            ]
            
            if not matches.empty:
                for idx in matches.index:
                    # Update the Grant Project No. in both dataframes
                    bank_df_copy.at[idx, 'Grant Project No.'] = grant_project_no
                    filtered_bank_df.at[idx, 'Grant Project No.'] = grant_project_no
                    match_count += 1
                    
                    logging.debug(f"Bank match found: Date={bank_date}, Amount={voucher_amount}, Grant={grant_project_no}")
                    # We found one match, move to next drawdown record
                    break
        
        logging.info(f"Processed {batch_end}/{total_entries} drawdown entries for bank matching")
    
    logging.info(f"Total bank statement matches: {match_count}")
    return bank_df_copy, match_count

def match_gl_entries(drawdown_df, gl_df):
    """
    Match drawdown records to GL entries and update the GL DataFrame
    Returns the updated GL DataFrame and the number of matches
    Uses a more efficient algorithm to avoid timeouts with large files
    """
    match_count = 0
    
    # Create a copy to avoid the SettingWithCopyWarning
    gl_df_copy = gl_df.copy()
    
    # Make sure the Grant Project No. column exists, if not, create it
    if 'Grant Project No.' not in gl_df_copy.columns:
        # Add Grant Project No. as a new column at the end
        gl_df_copy['Grant Project No.'] = None
    
    # Convert relevant data types for efficient comparison
    try:
        # Convert dates to datetime - handle errors gracefully
        drawdown_df['Bank Date'] = pd.to_datetime(drawdown_df['Bank Date'], errors='coerce')
        gl_df_copy['Posting Date'] = pd.to_datetime(gl_df_copy['Posting Date'], errors='coerce')
        
        # Convert GL Account No to string for comparison
        if 'G/L Account No' in gl_df_copy.columns:
            gl_df_copy['G/L Account No'] = gl_df_copy['G/L Account No'].astype(str)
        
        # Convert Credit Amount to numeric
        if 'Credit Amount' in gl_df_copy.columns:
            gl_df_copy['Credit Amount'] = pd.to_numeric(gl_df_copy['Credit Amount'], errors='coerce')
        
        # Convert Voucher Amount to numeric
        if 'Voucher Amount' in drawdown_df.columns:
            drawdown_df['Voucher Amount'] = pd.to_numeric(drawdown_df['Voucher Amount'], errors='coerce')
            
    except Exception as e:
        logging.error(f"Error converting data types: {str(e)}")
        raise
    
    # Track processing for performance
    total_entries = len(drawdown_df)
    logging.info(f"Processing {total_entries} drawdown entries for GL matching")
    
    # Filter down GL entries to just the ones with the required account code first
    # This substantially reduces the number of comparisons needed
    gl_440100_entries = gl_df_copy[gl_df_copy['G/L Account No'] == '440100'].copy()
    logging.info(f"Found {len(gl_440100_entries)} GL entries with account code 440100")
    
    # Process in batches to avoid timeouts
    batch_size = 50
    for batch_start in range(0, len(drawdown_df), batch_size):
        batch_end = min(batch_start + batch_size, len(drawdown_df))
        batch = drawdown_df.iloc[batch_start:batch_end]
        
        # Create a lookup set for faster matching
        for _, drawdown_row in batch.iterrows():
            bank_date = drawdown_row['Bank Date']
            voucher_amount = drawdown_row['Voucher Amount']
            grant_project_no = drawdown_row['Grant Project No.']
            
            # Skip invalid entries
            if pd.isna(bank_date) or pd.isna(voucher_amount):
                continue
                
            # Find matches in the filtered GL entries
            matches = gl_440100_entries[
                (gl_440100_entries['Posting Date'] == bank_date) & 
                (abs(gl_440100_entries['Credit Amount'] - voucher_amount) < 0.01)
            ]
            
            if not matches.empty:
                for idx in matches.index:
                    # Update the Grant Project No.
                    gl_df_copy.at[idx, 'Grant Project No.'] = grant_project_no
                    match_count += 1
                    # Update our filtered copy too so we don't double-match
                    gl_440100_entries.at[idx, 'Grant Project No.'] = grant_project_no
                    
                    logging.debug(f"GL match found: Date={bank_date}, Amount={voucher_amount}, Grant={grant_project_no}")
                    # We found one match, move to next drawdown record
                    break
        
        logging.info(f"Processed {batch_end}/{total_entries} drawdown entries")
    
    logging.info(f"Total GL entry matches: {match_count}")
    return gl_df_copy, match_count

def process_grant_data():
    """
    Main function to process grant data across the three Excel files
    """
    try:
        logging.info("Starting grant mapping and reconciliation process")
        
        # File paths
        drawdown_file = "Blackfeet_Drawdown supporting Detail for FY 2023 Updated.xlsx"
        bank_file = "bank statement FY 2023.xlsx"
        gl_file = "BFHA_Updated Serenic GL_FY2023.xlsx"
        
        # Output file paths
        bank_output_file = "bank statement FY 2023 - Updated.xlsx"
        gl_output_file = "BFHA_Updated Serenic GL_FY2023 - Mapped.xlsx"
        
        # Check if input files exist
        for file_path in [drawdown_file, bank_file, gl_file]:
            if not os.path.exists(file_path):
                logging.error(f"File not found: {file_path}")
                print(f"Error: File not found: {file_path}")
                return
        
        # Load Excel files
        logging.info("Loading Excel files...")
        drawdown_df = load_excel_file(drawdown_file)
        bank_df = load_excel_file(bank_file)
        gl_df = load_excel_file(gl_file)
        
        # Validate column presence
        required_columns = {
            'drawdown': ['Bank Date', 'Grant Project No.', 'Voucher Amount'],
            'bank': ['Date', 'Description', 'Deposit'],
            'gl': ['G/L Account No', 'Posting Date', 'Credit Amount']
        }
        
        for df_name, columns in required_columns.items():
            df = {'drawdown': drawdown_df, 'bank': bank_df, 'gl': gl_df}[df_name]
            missing_columns = [col for col in columns if col not in df.columns]
            if missing_columns:
                logging.error(f"Missing required columns in {df_name} file: {missing_columns}")
                print(f"Error: Missing required columns in {df_name} file: {missing_columns}")
                return
        
        # Process bank reconciliation
        logging.info("Performing bank reconciliation...")
        updated_bank_df, bank_matches = match_bank_statements(drawdown_df, bank_df)
        
        # Process GL mapping
        logging.info("Performing GL mapping...")
        updated_gl_df, gl_matches = match_gl_entries(drawdown_df, gl_df)
        
        # Save updated files
        logging.info("Saving updated files...")
        save_excel_file(updated_bank_df, bank_output_file)
        save_excel_file(updated_gl_df, gl_output_file)
        
        # Print summary
        print("\n===== Grant Mapping & Reconciliation Summary =====")
        print(f"Bank Statement Matches: {bank_matches}")
        print(f"GL Entry Matches: {gl_matches}")
        print(f"\nUpdated files saved as:")
        print(f"  - {bank_output_file}")
        print(f"  - {gl_output_file}")
        print("================================================\n")
        
        logging.info("Grant mapping and reconciliation process completed successfully")
        
    except Exception as e:
        logging.error(f"Error in grant mapping process: {str(e)}")
        print(f"Error: {str(e)}")

if __name__ == "__main__":
    process_grant_data()
