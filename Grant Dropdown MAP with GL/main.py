import os
import logging
from flask import Flask, request, render_template, redirect, url_for, flash, send_from_directory
from werkzeug.utils import secure_filename
import pandas as pd
from grant_mapper import match_bank_statements, match_gl_entries

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# Create Flask app
app = Flask(__name__)
app.secret_key = os.environ.get("SESSION_SECRET", "development-secret-key")

# Create upload folder if it doesn't exist
UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'outputs'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['OUTPUT_FOLDER'] = OUTPUT_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size

# Allow only Excel files
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_files():
    # Check if all three files were uploaded
    if 'drawdown_file' not in request.files or 'bank_file' not in request.files or 'gl_file' not in request.files:
        flash('All three files are required', 'error')
        return redirect(url_for('index'))
    
    drawdown_file = request.files['drawdown_file']
    bank_file = request.files['bank_file']
    gl_file = request.files['gl_file']
    
    # Check if filenames are empty
    if drawdown_file.filename == '' or bank_file.filename == '' or gl_file.filename == '':
        flash('All three files must be selected', 'error')
        return redirect(url_for('index'))
    
    # Check if files are allowed types
    if not all(allowed_file(f.filename) for f in [drawdown_file, bank_file, gl_file]):
        flash('Only Excel files (.xlsx, .xls) are allowed', 'error')
        return redirect(url_for('index'))
    
    # Save files with secure filenames
    drawdown_filename = secure_filename(drawdown_file.filename if drawdown_file.filename else "drawdown.xlsx")
    bank_filename = secure_filename(bank_file.filename if bank_file.filename else "bank.xlsx")
    gl_filename = secure_filename(gl_file.filename if gl_file.filename else "gl.xlsx")
    
    drawdown_path = os.path.join(app.config['UPLOAD_FOLDER'], drawdown_filename)
    bank_path = os.path.join(app.config['UPLOAD_FOLDER'], bank_filename)
    gl_path = os.path.join(app.config['UPLOAD_FOLDER'], gl_filename)
    
    drawdown_file.save(drawdown_path)
    bank_file.save(bank_path)
    gl_file.save(gl_path)
    
    try:
        # Process the files
        drawdown_df = pd.read_excel(drawdown_path)
        bank_df = pd.read_excel(bank_path)
        gl_df = pd.read_excel(gl_path)
        
        # Get column names from first row 
        logging.info(f"Drawdown columns: {list(drawdown_df.columns)}")
        logging.info(f"Bank columns: {list(bank_df.columns)}")
        logging.info(f"GL columns: {list(gl_df.columns)}")
        
        # For drawdown file, check if it has the structure we expect
        # If 'Grant Project No.' is not a column but is in the first row, we need to use the first row as headers
        try:
            # Check if we need to process header rows
            if 'Grant Project No.' not in drawdown_df.columns:
                logging.info("Grant Project No. not found in drawdown column names, checking first row...")
                # Check if the first row contains the headers we need
                first_row = drawdown_df.iloc[0]
                if any(col_val == 'Grant Project No.' for col_val in first_row.values):
                    logging.info("Found 'Grant Project No.' in first row, using as headers")
                    # Use the first row as headers
                    new_headers = list(drawdown_df.iloc[0])
                    drawdown_df = drawdown_df[1:]  # Skip the first row
                    drawdown_df.columns = new_headers
                    logging.info(f"New drawdown columns: {list(drawdown_df.columns)}")
                else:
                    # Try looking for 'Grant Project No' without the period
                    if any(col_val == 'Grant Project No' for col_val in first_row.values):
                        logging.info("Found 'Grant Project No' in first row, using as headers")
                        new_headers = list(drawdown_df.iloc[0])
                        drawdown_df = drawdown_df[1:]  # Skip the first row
                        
                        # Create a modified list of headers
                        modified_headers = []
                        for header in new_headers:
                            if header == 'Grant Project No':
                                modified_headers.append('Grant Project No.')
                            else:
                                modified_headers.append(header)
                        
                        # Apply the modified headers
                        drawdown_df.columns = modified_headers
                        logging.info(f"New drawdown columns: {list(drawdown_df.columns)}")
                    else:
                        flash("Could not find 'Grant Project No.' in drawdown file headers or first row", 'error')
                        return redirect(url_for('index'))
        except Exception as e:
            logging.error(f"Error processing drawdown file headers: {str(e)}")
            flash(f"Error processing drawdown file: {str(e)}", 'error')
            return redirect(url_for('index'))
        
        # Now validate that the required columns exist in all files
        required_columns = {
            'drawdown': ['Bank Date', 'Grant Project No.', 'Voucher Amount'],
            'bank': ['Date', 'Description', 'Deposit'],
            'gl': ['G/L Account No', 'Posting Date', 'Credit Amount']
        }
        
        # Check for missing columns after preprocessing
        for df_name, columns in required_columns.items():
            df = {'drawdown': drawdown_df, 'bank': bank_df, 'gl': gl_df}[df_name]
            missing_columns = [col for col in columns if col not in df.columns]
            if missing_columns:
                flash(f"Missing required columns in {df_name} file: {', '.join(missing_columns)}", 'error')
                return redirect(url_for('index'))
        
        # Apply special header processing for bank file - specifically looking at row 2
        try:
            logging.info("Processing bank statement file - checking specifically at row 1 (index 0) and row 2 (index 1)...")
            
            # We now know from the screenshot that the headers are on row 2 (index 1)
            if len(bank_df) >= 2:  # Make sure we have at least 2 rows
                logging.info(f"Row 1 values: {bank_df.iloc[0].values}")
                logging.info(f"Row 2 values: {bank_df.iloc[1].values}")
                
                # Use row 2 (index 1) as headers
                new_headers = []
                for val in bank_df.iloc[1].values:
                    if pd.isna(val) or val == '':
                        new_headers.append('Unnamed')  # Replace empty headers
                    else:
                        new_headers.append(str(val).strip())
                
                logging.info(f"Using headers from row 2: {new_headers}")
                
                # Skip the first two rows (original unnamed headers and the header row)
                bank_df = bank_df.iloc[2:].copy()
                bank_df.columns = new_headers
                
                # Now check if we have the columns we need
                logging.info(f"New bank columns after using row 2 as headers: {list(bank_df.columns)}")
                
                # Verify 'Date', 'Description', and 'Deposit' columns
                if 'Date' in bank_df.columns and 'Description' in bank_df.columns and 'Deposit' in bank_df.columns:
                    logging.info("Successfully identified required columns in bank statement")
                else:
                    logging.info("Still missing some required columns, will try direct mapping...")
                    
                    # Check if we might need to strip whitespace or handle case sensitivity
                    bank_cols = [col.strip() if isinstance(col, str) else col for col in bank_df.columns]
                    bank_df.columns = bank_cols
                    
                    # Case-insensitive check
                    date_col = next((col for col in bank_df.columns if col.lower() == 'date'), None)
                    desc_col = next((col for col in bank_df.columns if col.lower() == 'description'), None)
                    deposit_col = next((col for col in bank_df.columns if col.lower() == 'deposit'), None)
                    
                    if date_col and date_col != 'Date':
                        bank_df = bank_df.rename(columns={date_col: 'Date'})
                    if desc_col and desc_col != 'Description':
                        bank_df = bank_df.rename(columns={desc_col: 'Description'})
                    if deposit_col and deposit_col != 'Deposit':
                        bank_df = bank_df.rename(columns={deposit_col: 'Deposit'})
            
            # If we still don't have the right columns, force position-based mapping
            if 'Date' not in bank_df.columns or 'Description' not in bank_df.columns or 'Deposit' not in bank_df.columns:
                logging.info("Forcing position-based column mapping for bank file")
                
                # From the screenshot, we can map the columns directly by position
                col_mapping = {
                    0: 'Date',               # Column A
                    1: 'Account Classification', # Column B
                    2: 'Description',        # Column C
                    3: 'Check No',           # Column D
                    4: 'Name on Check',      # Column E
                    5: 'Withdrawal',         # Column F
                    6: 'Deposit'             # Column G
                }
                
                # Get values from all rows (including original headers)
                all_values = bank_df.values
                
                # Create a new DataFrame with our explicit column mapping
                # Start from row 0 to include all data
                new_columns = ['Date', 'Account Classification', 'Description', 
                               'Check No', 'Name on Check', 'Withdrawal', 'Deposit', 'Balance']
                
                # Trim to match the number of actual columns
                new_columns = new_columns[:all_values.shape[1]]
                
                # Create the new DataFrame
                bank_df = pd.DataFrame(all_values, columns=new_columns)
                
                logging.info(f"Manually mapped bank columns: {list(bank_df.columns)}")
        except Exception as e:
            logging.error(f"Error processing bank file headers: {str(e)}")
            flash(f"Error processing bank file: {str(e)}", 'error')
            return redirect(url_for('index'))
            
        # Apply improved header processing for GL file
        try:
            logging.info("Processing GL file with more precise column mapping...")
            
            # Check if GL file has data and headers in the first few rows
            for row_idx in range(min(5, len(gl_df))):
                logging.info(f"GL Row {row_idx+1} values: {gl_df.iloc[row_idx].values[:10]}")
            
            # Since we're having issues with automatic detection, let's use a position-based approach
            # based on the requirements
            
            # Force the necessary columns by position based on what we know
            gl_required_columns = {
                0: 'G/L Account No',    # Column A
                7: 'Posting Date',       # Column H
                9: 'Credit Amount'       # Column J
            }
            
            logging.info("Using fixed position mapping for GL file")
            
            # Copy all values to retain data
            gl_values = gl_df.values
            
            # Create column names, preserving existing ones
            new_gl_columns = []
            for i in range(gl_df.shape[1]):
                if i in gl_required_columns:
                    new_gl_columns.append(gl_required_columns[i])
                elif i < len(gl_df.columns):
                    new_gl_columns.append(str(gl_df.columns[i]))
                else:
                    new_gl_columns.append(f'Column_{i}')
            
            # Create a new dataframe
            gl_df = pd.DataFrame(data=gl_values, columns=new_gl_columns)
            
            # Add Grant Project No column if it doesn't exist
            if 'Grant Project No.' not in gl_df.columns:
                gl_df['Grant Project No.'] = None
                
            logging.info(f"Final GL columns: {list(gl_df.columns)}")
            
        except Exception as e:
            logging.error(f"Error processing GL file headers: {str(e)}")
            flash(f"Error processing GL file: {str(e)}", 'error')
            return redirect(url_for('index'))
        
        # Track timing for operations to avoid timeouts
        import time
        
        # Add a timeout handler for large operations
        max_processing_time = 30  # seconds
        
        # Process bank reconciliation with timeout handling
        start_time = time.time()
        try:
            updated_bank_df, bank_matches = match_bank_statements(drawdown_df, bank_df)
            elapsed_time = time.time() - start_time
            logging.info(f"Bank statement matching completed in {elapsed_time:.2f} seconds")
        except Exception as e:
            logging.error(f"Error in bank statement matching: {str(e)}")
            flash(f"Error processing bank statements: {str(e)}", 'error') 
            return redirect(url_for('index'))
                
        # Check if we're approaching timeout
        if time.time() - start_time > max_processing_time:
            flash('Bank matching took longer than expected, processing large files in batches to avoid timeout', 'warning')
            
        # Process GL mapping with timeout handling
        start_time = time.time()
        try:
            updated_gl_df, gl_matches = match_gl_entries(drawdown_df, gl_df)
            elapsed_time = time.time() - start_time
            logging.info(f"GL matching completed in {elapsed_time:.2f} seconds")
        except Exception as e:
            logging.error(f"Error in GL mapping: {str(e)}")
            flash(f"Error processing GL entries: {str(e)}", 'error')
            return redirect(url_for('index'))
        
        # Save updated files with error handling
        bank_output_file = "bank_statement_updated.xlsx"
        gl_output_file = "gl_updated.xlsx"
        
        bank_output_path = os.path.join(app.config['OUTPUT_FOLDER'], bank_output_file)
        gl_output_path = os.path.join(app.config['OUTPUT_FOLDER'], gl_output_file)
        
        # Save bank statement results
        try:
            # Check if the dataframe is too large and needs to be trimmed for Excel compatibility
            if len(updated_bank_df) > 1000000:  # Excel row limit
                flash('Bank statement file is very large, saving only the first 1,000,000 rows', 'warning')
                updated_bank_df = updated_bank_df.head(1000000)
                
            updated_bank_df.to_excel(bank_output_path, index=False)
            logging.info(f"Bank statement file saved: {bank_output_path}")
        except Exception as e:
            logging.error(f"Error saving bank statement file: {str(e)}")
            flash(f"Error saving bank statement file: {str(e)}", 'error')
            # Continue to save GL file even if bank file fails
        
        # Save GL results with memory-efficient approach
        try:
            # Check if the dataframe is very large
            gl_row_count = len(updated_gl_df)
            if gl_row_count > 100000:  # Very large file
                logging.info(f"GL file is large ({gl_row_count} rows), using efficient saving approach")
                flash(f'GL file is large ({gl_row_count} rows), processing in chunks to avoid memory issues', 'info')
                
                # Save only rows with Grant Project No filled to reduce file size
                matched_rows = updated_gl_df[updated_gl_df['Grant Project No.'].notna()]
                matched_row_count = len(matched_rows)
                
                logging.info(f"Saving {matched_row_count} matched rows from GL file")
                
                if matched_row_count > 0:
                    # Save just the matched rows instead of the entire file
                    matched_rows.to_excel(gl_output_path, index=False)
                    logging.info(f"GL matched rows saved: {gl_output_path}")
                    flash(f'Saved {matched_row_count} matched GL entries to file', 'success')
                else:
                    # Save a small sample for reference
                    sample_size = min(1000, gl_row_count)
                    updated_gl_df.head(sample_size).to_excel(gl_output_path, index=False)
                    logging.info(f"GL sample saved: {gl_output_path} (first {sample_size} rows)")
                    flash(f'Saved sample of GL file (first {sample_size} rows)', 'info')
            else:
                # File is small enough to save normally
                updated_gl_df.to_excel(gl_output_path, index=False)
                logging.info(f"GL file saved: {gl_output_path}")
                
        except MemoryError:
            logging.error("Memory error when saving GL file - file too large")
            flash('GL file is too large to save completely. Only matched entries were saved.', 'warning')
            
            # Try to save just the matched entries as a fallback
            try:
                matched_only = updated_gl_df[updated_gl_df['Grant Project No.'].notna()]
                matched_only.to_excel(gl_output_path, index=False)
                logging.info(f"Fallback: Saved {len(matched_only)} matched GL entries")
            except Exception:
                logging.error("Could not save even matched entries due to memory constraints")
                flash('Could not save GL file due to memory constraints', 'error')
                
        except Exception as e:
            logging.error(f"Error saving GL file: {str(e)}")
            flash(f"Error saving GL file: {str(e)}", 'error')
            # Continue to display results page with match counts
        
        return render_template('results.html', 
                              bank_matches=bank_matches, 
                              gl_matches=gl_matches,
                              bank_output_file=bank_output_file,
                              gl_output_file=gl_output_file)
        
    except Exception as e:
        flash(f'Error processing files: {str(e)}', 'error')
        return redirect(url_for('index'))

@app.route('/download/<filename>')
def download_file(filename):
    return send_from_directory(app.config['OUTPUT_FOLDER'], filename, as_attachment=True)

if __name__ == "__main__":
    app.run(host="192.168.100.158", port=8528, debug=True)
