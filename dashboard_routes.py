import psycopg2
import requests
import openpyxl
import pandas as pd
import os
import tempfile
import threading
import time
import traceback
import shutil
from datetime import datetime
from flask import Flask, jsonify, render_template, request
from functools import wraps
from dotenv import load_dotenv
from plaza_rates import get_plaza_rate, should_process_entity, get_plaza_round

load_dotenv()

BACKGROUND_JOB_LOGS = os.getenv("BACKGROUND_JOB_LOGS", "true").strip().lower() not in {
    "0", "false", "no", "off"
}
_background_job_context = threading.local()


def background_log(*args, **kwargs):
    """Print a background-job message unless background logging is disabled."""
    if BACKGROUND_JOB_LOGS:
        print(*args, **kwargs)


def _log_for_current_thread(message):
    """Keep shared database errors visible to web requests and configurable in jobs."""
    if getattr(_background_job_context, "active", False):
        background_log(message)
    else:
        print(message)


def _run_background_job(target):
    _background_job_context.active = True
    try:
        target()
    finally:
        _background_job_context.active = False


def cleanup_temp_files(*paths):
    """Remove temporary files, ignoring files that have already been removed."""
    for path in dict.fromkeys(path for path in paths if path):
        try:
            os.remove(path)
        except FileNotFoundError:
            pass
        except OSError as cleanup_error:
            background_log(f"Failed to delete temporary file {path}: {cleanup_error}")

DB_HOST = os.getenv("DB_HOST")
DB_PORT = int(os.getenv("DB_PORT", 5432))
DB_NAME = os.getenv("DB_NAME")
DB_USER = os.getenv("DB_USER")
DB_PASSWORD = os.getenv("DB_PASSWORD")


# Database connection function (as provided)
def get_db_connection():
    """Create and return a PostgreSQL database connection"""
    try:
        conn = psycopg2.connect(
            host=DB_HOST,
            port=DB_PORT,
            database=DB_NAME,
            user=DB_USER,
            password=DB_PASSWORD
        )
        return conn
    except psycopg2.Error as e:
        _log_for_current_thread(f"Error connecting to database: {e}")
        return None


def find_header_row(df):
    # Common header keywords to look for
    header_keywords = ['Transaction ID', 'Date & Time', 'Veh Reg No.', 'TC Class', 'Lane No', 'VEH REG NO', 'TRANSACTION NO', "TC_VEH_REG_NO", "PLAZA_NAME" , 'MVC_TLC_CLASS', 'MVC_TLC_MOP', 'MVC MOP', 'MVC', 'Veh Reg Num', 'PaymentType', 'VehicleNumber', 'Journey Type', 'Vehicle No', 'Operator Class']
    
    for i in range(len(df)):
        row_values = df.iloc[i].astype(str).values
        row_text = ' '.join(row_values).upper()
        
        # Check if at least 2 header keywords are present
        keyword_count = sum(1 for keyword in header_keywords if keyword.upper() in row_text)
        
        if keyword_count >= 2:
            return i
    
    return None

def read_csv_with_header_detection(path):
    header_keywords = [
        'Transaction ID', 'Date & Time', 'Veh Reg No.', 'TC Class', 'Lane No',
        'VEH REG NO', 'TRANSACTION NO', "TC_VEH_REG_NO", "PLAZA_NAME",
        'MVC_TLC_CLASS', 'MVC_TLC_MOP', 'MVC MOP', 'MVC',
        'Veh Reg Num', 'PaymentType', 'VehicleNumber'
    ]

    # ---- Step 1: Read raw lines
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        lines = f.readlines()

    detected_header_index = None

    for i, line in enumerate(lines):
        upper_line = line.upper()
        keyword_count = sum(1 for kw in header_keywords if kw.upper() in upper_line)

        if keyword_count >= 2:
            detected_header_index = i
            break

    if detected_header_index is None:
        raise Exception("Header could not be detected")

    background_log(f"  [INFO] Header detected at line: {detected_header_index+1}")

    # ---- Step 2: Trim everything ABOVE header
    trimmed = lines[detected_header_index:]

    # ---- Step 3: Save temporarily and read again
    temp_clean = path + "_clean.csv"
    try:
        with open(temp_clean, "w", encoding="utf-8") as f:
            f.writelines(trimmed)

        background_log("  [INFO] Re-reading trimmed CSV...")

        # ---- Step 4: Try flexible read
        try:
            return pd.read_csv(temp_clean, engine="python", sep=None)
        except Exception:
            return pd.read_csv(temp_clean, engine="python", on_bad_lines="skip")
    finally:
        cleanup_temp_files(temp_clean)



def calculate_revenue_from_column(df, column_idx, keywords_to_skip=None):
    """
    Calculate total revenue from a specific column in a DataFrame.
    Returns: (total_revenue, rows_processed)
    """
    total_revenue = 0.0
    rows_processed = 0
    keywords_to_skip = keywords_to_skip or []
    
    # Process all rows in the specified column
    for idx in range(len(df)):
        try:
            settlement_value = df.iloc[idx, column_idx]
            
            # Check for NaN, None, or empty strings
            if pd.isna(settlement_value) or settlement_value == '' or str(settlement_value).strip() == '':
                continue
            
            # Convert to float/int (handles string numbers)
            try:
                # Try to convert to float first (handles decimals and commas)
                if isinstance(settlement_value, str):
                    # Remove commas, whitespace, and other formatting
                    clean_value = str(settlement_value).replace(',', '').replace('₹', '').replace('Rs.', '').replace('Rs', '').strip()
                    # Skip if it's any of the header keywords
                    clean_lower = clean_value.lower()
                    if any(keyword.lower() in clean_lower for keyword in keywords_to_skip):
                        continue
                    # Skip if empty after cleaning
                    if not clean_value:
                        continue
                    numeric_value = float(clean_value)
                else:
                    numeric_value = float(settlement_value)
                
                # Only add if it's a valid positive number
                if numeric_value > 0:
                    total_revenue += numeric_value
                    rows_processed += 1
            except (ValueError, TypeError):
                continue
                
        except (IndexError, KeyError):
            continue
    
    return total_revenue, rows_processed


def read_csv_with_revenue_header_detection(path, settlement_keywords, output_excel_path, secondary_keywords=None, tertiary_keywords=None):
    """
    Read CSV file line by line, find column with settlement keywords, extract only that column,
    create Excel file with just that column, then calculate total.
    First searches for primary keywords, then secondary keywords if primary not found, then tertiary keywords if secondary not found.
    Returns: (total_revenue, rows_processed) or (None, 0) if keyword not found
    """
    try:
        import csv
        
        # Read CSV file line by line to find the column index
        settlement_amount_col = None
        found_keyword = None
        header_row = None
        
        # First, try primary keywords
        with open(path, 'r', encoding='utf-8', errors='ignore') as f:
            reader = csv.reader(f)
            
            # Search first 20 rows for the keyword
            for row_idx, row in enumerate(reader):
                if row_idx >= 20:
                    break
                
                for col_idx, cell_value in enumerate(row):
                    if cell_value:
                        cell_str = str(cell_value).strip().lower()
                        # Check if any primary keyword matches
                        for keyword in settlement_keywords:
                            if keyword.lower() in cell_str:
                                settlement_amount_col = col_idx
                                found_keyword = keyword
                                header_row = row_idx
                                background_log(f"  [INFO] Found primary keyword '{keyword}' column at index {col_idx} in row {row_idx+1}")
                                break
                        if settlement_amount_col is not None:
                            break
                
                if settlement_amount_col is not None:
                    break
        
        # If primary keywords not found, try secondary keywords
        if settlement_amount_col is None and secondary_keywords:
            background_log(f"  [INFO] Primary keywords not found, trying secondary keywords: {secondary_keywords}")
            with open(path, 'r', encoding='utf-8', errors='ignore') as f:
                reader = csv.reader(f)
                
                # Search first 20 rows for secondary keywords
                for row_idx, row in enumerate(reader):
                    if row_idx >= 20:
                        break
                    
                    for col_idx, cell_value in enumerate(row):
                        if cell_value:
                            cell_str = str(cell_value).strip().lower()
                            # Check if any secondary keyword matches
                            for keyword in secondary_keywords:
                                if keyword.lower() in cell_str:
                                    settlement_amount_col = col_idx
                                    found_keyword = keyword
                                    header_row = row_idx
                                    background_log(f"  [INFO] Found secondary keyword '{keyword}' column at index {col_idx} in row {row_idx+1}")
                                    break
                            if settlement_amount_col is not None:
                                break
                    
                    if settlement_amount_col is not None:
                        break
        
        # If secondary keywords not found, try tertiary keywords
        if settlement_amount_col is None and tertiary_keywords:
            background_log(f"  [INFO] Secondary keywords not found, trying tertiary keywords: {tertiary_keywords}")
            with open(path, 'r', encoding='utf-8', errors='ignore') as f:
                reader = csv.reader(f)
                
                # Search first 20 rows for tertiary keywords
                for row_idx, row in enumerate(reader):
                    if row_idx >= 20:
                        break
                    
                    for col_idx, cell_value in enumerate(row):
                        if cell_value:
                            cell_str = str(cell_value).strip().lower()
                            # Check if any tertiary keyword matches
                            for keyword in tertiary_keywords:
                                if keyword.lower() in cell_str:
                                    settlement_amount_col = col_idx
                                    found_keyword = keyword
                                    header_row = row_idx
                                    background_log(f"  [INFO] Found tertiary keyword '{keyword}' column at index {col_idx} in row {row_idx+1}")
                                    break
                            if settlement_amount_col is not None:
                                break
                    
                    if settlement_amount_col is not None:
                        break
        
        if settlement_amount_col is None:
            all_keywords = settlement_keywords + (secondary_keywords if secondary_keywords else []) + (tertiary_keywords if tertiary_keywords else [])
            background_log(f"  [WARN] Could not find any settlement column with keywords: {all_keywords}")
            return None, 0
        
        # Now read the CSV again and extract only the settlement column
        revenue_values = []
        
        with open(path, 'r', encoding='utf-8', errors='ignore') as f:
            reader = csv.reader(f)
            
            for row_idx, row in enumerate(reader):
                # Skip header row if it contains the keyword
                if row_idx == header_row:
                    continue
                
                # Extract value from the settlement column
                if col_idx < len(row):
                    value = row[settlement_amount_col].strip() if settlement_amount_col < len(row) else ''
                    revenue_values.append(value)
                else:
                    # Row doesn't have enough columns, skip
                    continue
        
        background_log(f"  [INFO] Extracted {len(revenue_values)} values from revenue column")
        
        # Debug: Print first few values
        background_log(f"  [DEBUG] First 5 values in revenue column:")
        for i in range(min(5, len(revenue_values))):
            background_log(f"    Row {i}: value='{revenue_values[i]}'")
        
        # Create DataFrame with just the revenue column
        revenue_df = pd.DataFrame({'Revenue': revenue_values})
        
        # Sanitize data to remove invalid Excel characters
        revenue_df = sanitize_excel_data(revenue_df)
        
        # Save as Excel file with just the revenue column
        revenue_df.to_excel(output_excel_path, index=False)
        background_log(f"  [INFO] Created Excel file with revenue column: {output_excel_path}")
        
        # Now calculate total from the extracted values
        total_revenue = 0.0
        rows_processed = 0
        skipped_count = 0
        error_count = 0
        
        for idx, value_str in enumerate(revenue_values):
            try:
                # Skip empty strings
                if not value_str or value_str.strip() == '':
                    continue
                
                value_str = str(value_str).strip()
                
                # Skip if it's any of the header keywords (case-insensitive)
                value_lower = value_str.lower()
                if any(keyword.lower() in value_lower for keyword in settlement_keywords):
                    skipped_count += 1
                    continue
                
                # Skip common non-numeric values
                if value_lower in ['unsettled', 'settled', 'n/a', 'na', 'null', 'none', '']:
                    skipped_count += 1
                    continue
                
                # Convert to float/int
                try:
                    # Remove commas, whitespace, quotes, and currency symbols
                    clean_value = value_str.replace(',', '').replace('₹', '').replace('Rs.', '').replace('Rs', '').replace("'", '').replace('"', '').strip()
                    
                    # Skip if empty after cleaning
                    if not clean_value:
                        continue
                    
                    # Try to convert to float
                    numeric_value = float(clean_value)
                    
                    # Only add if it's a valid positive number
                    if numeric_value > 0:
                        total_revenue += numeric_value
                        rows_processed += 1
                    elif numeric_value == 0:
                        # Count zeros but don't add them
                        skipped_count += 1
                except (ValueError, TypeError) as e:
                    error_count += 1
                    # Debug: Print first few errors
                    if error_count <= 3:
                        background_log(f"  [DEBUG] Row {idx+1}: Could not convert '{value_str}' to number: {e}")
                    continue
                    
            except Exception as e:
                error_count += 1
                continue
        
        background_log(f"  [INFO] Revenue calculation details: processed={rows_processed}, skipped={skipped_count}, errors={error_count}, total_revenue={total_revenue}")
        return int(total_revenue), rows_processed
        
    except Exception as e:
        background_log(f"  [ERROR] Error reading CSV: {e}")
        background_log(f"Traceback: {traceback.format_exc()}")
        return None, 0


def _sanitize_string(text: str) -> str:
    """
    Remove invalid Excel characters from a string.
    Keeps printable characters and common whitespace (tab, newline, carriage return).
    """
    if not isinstance(text, str):
        return text
    
    # Remove control characters except tab (0x09), newline (0x0A), and carriage return (0x0D)
    # Control characters are 0x00-0x1F, but we want to keep 0x09, 0x0A, 0x0D
    sanitized = ''.join(
        char for char in text 
        if ord(char) >= 32 or char in '\t\n\r'  # Keep printable chars and allowed control chars
    )
    
    return sanitized


def sanitize_excel_data(df: pd.DataFrame) -> pd.DataFrame:
    """
    Remove or replace invalid Excel characters from DataFrame.
    Excel doesn't support control characters (0x00-0x1F) except tab, newline, and carriage return.
    """
    df_clean = df.copy()
    
    for col in df_clean.columns:
        if df_clean[col].dtype == 'object':  # String columns
            df_clean[col] = df_clean[col].astype(str).apply(
                lambda x: _sanitize_string(x) if pd.notna(x) and x != 'nan' else x
            )
    
    return df_clean

# ==================== BACKGROUND FUNCTION ====================

def process_exceptions():
    """
    Background function that runs every 1 minute.
    Checks submissions with empty exceptions column and processes file_link.
    """
    while True:
        try:
            conn = get_db_connection()
            if not conn:
                background_log(f"[{datetime.now()}] Database connection failed")
                time.sleep(60)
                continue
            
            cursor = conn.cursor()
            
            # Find rows where exceptions is NULL or empty and file_link is not empty
            cursor.execute("""
                SELECT id, file_link, entity_name, date, shift
                FROM public.submissions
                WHERE exceptions IS NULL 
                AND file_link IS NOT NULL 
                AND file_link != ''
            """)
            
            rows = cursor.fetchall()
            
            for row in rows:
                submission_id = row[0]
                file_link = row[1]
                entity_name = row[2]
                date = row[3]
                shift = row[4]
                try:
                    # Download the file
                    background_log(f"[{datetime.now()}] Downloading file for ID {submission_id}: {entity_name}")
                    response = requests.get(file_link, timeout=30)
                    response.raise_for_status()
                    
                    # Save file temporarily (cross-platform temp directory)
                    temp_dir = tempfile.gettempdir()
                    temp_file_path = os.path.join(temp_dir, f"temp_excel_{submission_id}_{datetime.now().timestamp()}.xlsx")
                    with open(temp_file_path, 'wb') as f:
                        f.write(response.content)
                    
                    # Count rows in Excel file
                    try:
                        workbook = openpyxl.load_workbook(temp_file_path, data_only=True)
                        worksheet = workbook.active
                        
                        # Count non-empty rows (excluding header)
                        row_count = 0
                        for idx, row in enumerate(worksheet.iter_rows(values_only=True), 1):
                            if idx == 1:  # Skip header row
                                continue
                            # Check if row has any value
                            if any(cell is not None for cell in row):
                                row_count += 1
                        
                        # Calculate exceptions (row_count, but minimum 0)
                        exceptions_count = max(0, row_count)
                        
                        # Update exceptions column
                        cursor.execute("""
                            UPDATE public.submissions
                            SET exceptions = %s
                            WHERE id = %s
                        """, (exceptions_count, submission_id))
                        
                        conn.commit()
                        background_log(f"[{datetime.now()}] Updated ID {submission_id}: exceptions = {exceptions_count}")
                        
                    except Exception as e:
                        background_log(f"[{datetime.now()}] Error processing Excel file for ID {submission_id}: {e}")
                    
                    # Delete temporary file
                    if os.path.exists(temp_file_path):
                        try:
                            os.remove(temp_file_path)
                            background_log(f"[{datetime.now()}] Deleted temp file: {temp_file_path}")
                        except Exception as cleanup_error:
                            background_log(f"[{datetime.now()}] Failed to delete temp file {temp_file_path}: {cleanup_error}")
                
                except requests.exceptions.RequestException as e:
                    background_log(f"[{datetime.now()}] Error downloading file for ID {submission_id}: {e}")
                    # Clean up temp file if it exists
                    if 'temp_file_path' in locals() and os.path.exists(temp_file_path):
                        try:
                            os.remove(temp_file_path)
                        except Exception:
                            pass
                except Exception as e:
                    background_log(f"[{datetime.now()}] Unexpected error processing ID {submission_id}: {e}")
                    # Clean up temp file if it exists
                    if 'temp_file_path' in locals() and os.path.exists(temp_file_path):
                        try:
                            os.remove(temp_file_path)
                        except Exception:
                            pass
            
            cursor.close()
            conn.close()
            
        except Exception as e:
            background_log(f"[{datetime.now()}] Error in process_exceptions: {e}")
        
        # Wait 1 minute before next check
        time.sleep(60)


def process_exception_values():
    """
    Background function that runs every 1 minute.
    Checks submissions with empty exception_value column and processes file_link.
    Calculates exception_value = Correct_index_rate - TC_class_index_rate
    """
    while True:
        try:
            conn = get_db_connection()
            if not conn:
                background_log(f"[{datetime.now()}] Database connection failed (exception_values)")
                time.sleep(60)
                continue
            
            cursor = conn.cursor()
            
            # Find rows where exception_value is NULL and file_link is not empty
            cursor.execute("""
                SELECT id, file_link, entity_name, date, shift
                FROM public.submissions
                WHERE exception_value IS NULL 
                AND file_link IS NOT NULL 
                AND file_link != ''
            """)
            
            rows = cursor.fetchall()
            
            for row in rows:
                submission_id = row[0]
                file_link = row[1]
                entity_name = row[2]
                date = row[3]
                shift = row[4]
                
                # Check if this entity should be processed
                if not should_process_entity(entity_name):
                    # background_log(f"[{datetime.now()}] Skipping ID {submission_id} - entity '{entity_name}' not in allowed list")
                    continue
                
                try:
                    # Download the file
                    background_log(f"[{datetime.now()}] Downloading file for exception_value calculation - ID {submission_id}: {entity_name}")
                    response = requests.get(file_link, timeout=30)
                    response.raise_for_status()
                    
                    # Save file temporarily (cross-platform temp directory)
                    temp_dir = tempfile.gettempdir()
                    temp_file_path = os.path.join(temp_dir, f"temp_excel_exception_value_{submission_id}_{datetime.now().timestamp()}.xlsx")
                    with open(temp_file_path, 'wb') as f:
                        f.write(response.content)
                    
                    # Process Excel file to calculate exception_value
                    try:
                        workbook = openpyxl.load_workbook(temp_file_path, data_only=True)
                        worksheet = workbook.active
                        
                        # Find column indices for TC_class_index and Correct_index
                        header_row = None
                        tc_class_index_col = None
                        correct_index_col = None
                        
                        # Find header row (first row with data)
                        for idx, row in enumerate(worksheet.iter_rows(values_only=True), 1):
                            if idx > 10:  # Limit search to first 10 rows
                                break
                            row_values = [str(cell).lower().strip() if cell else '' for cell in row]
                            if 'tc_class_index' in row_values or 'tc class index' in ' '.join(row_values):
                                header_row = idx
                                # Find column indices
                                for col_idx, cell_value in enumerate(row, 1):
                                    cell_str = str(cell_value).lower().strip() if cell_value else ''
                                    if 'tc_class_index' in cell_str or 'tc class index' in cell_str:
                                        tc_class_index_col = col_idx
                                    elif 'correct_index' in cell_str or 'correct index' in cell_str:
                                        correct_index_col = col_idx
                                break
                        
                        if not header_row or not tc_class_index_col or not correct_index_col:
                            background_log(f"[{datetime.now()}] Warning: Could not find TC_class_index or Correct_index columns for ID {submission_id}")
                            # Mark as processed with NULL to prevent infinite retry
                            cursor.execute("""
                                UPDATE public.submissions
                                SET exception_value = NULL
                                WHERE id = %s
                            """, (submission_id,))
                            conn.commit()
                        else:
                            # Calculate sum of differences for all rows
                            total_exception_value = 0.0
                            rows_processed = 0
                            
                            # Process data rows (after header)
                            for idx, row in enumerate(worksheet.iter_rows(values_only=True), 1):
                                if idx <= header_row:  # Skip header row(s)
                                    continue
                                
                                try:
                                    tc_value = row[tc_class_index_col - 1]  # Convert to 0-based index
                                    correct_value = row[correct_index_col - 1]
                                    
                                    # Validate values are in range 1-6
                                    if tc_value is None or correct_value is None:
                                        continue
                                    
                                    try:
                                        tc_index = int(float(tc_value))
                                        correct_index = int(float(correct_value))
                                        
                                        if not (1 <= tc_index <= 6) or not (1 <= correct_index <= 6):
                                            continue
                                        
                                        # Get rates for this plaza
                                        tc_rate = get_plaza_rate(entity_name, tc_index)
                                        correct_rate = get_plaza_rate(entity_name, correct_index)
                                        
                                        if tc_rate is None or correct_rate is None:
                                            background_log(f"[{datetime.now()}] Warning: No rate found for plaza '{entity_name}' with indices {tc_index}/{correct_index} for ID {submission_id}")
                                            continue
                                        
                                        # Calculate difference: Correct_index_rate - TC_class_index_rate
                                        difference = correct_rate - tc_rate
                                        total_exception_value += difference
                                        rows_processed += 1
                                        
                                    except (ValueError, TypeError):
                                        continue
                                        
                                except IndexError:
                                    continue
                            
                            # Update exception_value column
                            cursor.execute("""
                                UPDATE public.submissions
                                SET exception_value = %s
                                WHERE id = %s
                            """, (total_exception_value, submission_id))
                            
                            conn.commit()
                            background_log(f"[{datetime.now()}] Updated ID {submission_id}: exception_value = {total_exception_value} (processed {rows_processed} rows)")
                    
                    except Exception as e:
                        error_msg = f"[{datetime.now()}] Error processing Excel file for exception_value - ID {submission_id}: {e}"
                        background_log(error_msg)
                        background_log(f"Traceback: {traceback.format_exc()}")
                        # Mark as processed with NULL to prevent infinite retry
                        try:
                            cursor.execute("""
                                UPDATE public.submissions
                                SET exception_value = NULL
                                WHERE id = %s
                            """, (submission_id,))
                            conn.commit()
                            background_log(f"[{datetime.now()}] Marked ID {submission_id} as processed (exception_value = NULL)")
                        except Exception as db_error:
                            background_log(f"[{datetime.now()}] Failed to update database for error case: {db_error}")
                    
                    # Delete temporary file
                    if os.path.exists(temp_file_path):
                        try:
                            os.remove(temp_file_path)
                            background_log(f"[{datetime.now()}] Deleted temp file: {temp_file_path}")
                        except Exception as cleanup_error:
                            background_log(f"[{datetime.now()}] Failed to delete temp file {temp_file_path}: {cleanup_error}")
                
                except requests.exceptions.RequestException as e:
                    background_log(f"[{datetime.now()}] Error downloading file for exception_value - ID {submission_id}: {e}")
                    # Clean up temp file if it exists
                    if 'temp_file_path' in locals() and os.path.exists(temp_file_path):
                        try:
                            os.remove(temp_file_path)
                        except Exception:
                            pass
                except Exception as e:
                    background_log(f"[{datetime.now()}] Unexpected error processing exception_value for ID {submission_id}: {e}")
                    # Clean up temp file if it exists
                    if 'temp_file_path' in locals() and os.path.exists(temp_file_path):
                        try:
                            os.remove(temp_file_path)
                        except Exception:
                            pass
            
            cursor.close()
            conn.close()
            
        except Exception as e:
            background_log(f"[{datetime.now()}] Error in process_exception_values: {e}")
            background_log(f"Traceback: {traceback.format_exc()}")
        
        # Wait 1 minute before next check
        time.sleep(60)


def cleanup_duplicate_total_transactions():
    """
    Background function that runs every 5 minutes.
    Cleans up duplicate total_transactions values for the same (entity_name, date, shift) combination.
    Keeps the value in one row (first by id) and clears it from all other duplicate rows.
    """
    while True:
        try:
            conn = get_db_connection()
            if not conn:
                background_log(f"[{datetime.now()}] Database connection failed (cleanup_duplicate_total_transactions)")
                time.sleep(300)  # Wait 5 minutes
                continue
            
            cursor = conn.cursor()
            
            # Helper function to ensure valid connection/cursor
            def ensure_db_connection():
                nonlocal conn, cursor
                try:
                    # Test if connection is still alive
                    cursor.execute("SELECT 1")
                    cursor.fetchone()
                except (psycopg2.InterfaceError, psycopg2.OperationalError, AttributeError, Exception):
                    # Connection is dead, recreate it
                    background_log(f"[{datetime.now()}] Database connection lost, recreating...")
                    try:
                        if cursor:
                            cursor.close()
                    except:
                        pass
                    try:
                        if conn:
                            conn.close()
                    except:
                        pass
                    conn = get_db_connection()
                    if conn:
                        cursor = conn.cursor()
                    else:
                        raise Exception("Failed to recreate database connection")
            
            # Ensure connection is valid before starting
            ensure_db_connection()
            
            # Find all combinations of (entity_name, date, shift) that have multiple rows
            # with non-zero total_transactions values
            cursor.execute("""
                SELECT entity_name, date, shift, COUNT(*) as row_count
                FROM public.submissions
                WHERE total_transactions IS NOT NULL
                AND total_transactions != 0
                GROUP BY entity_name, date, shift
                HAVING COUNT(*) > 1
            """)
            
            duplicate_combinations = cursor.fetchall()
            
            if not duplicate_combinations:
                background_log(f"[{datetime.now()}] No duplicate total_transactions found. Cleanup complete.")
            else:
                background_log(f"[{datetime.now()}] Found {len(duplicate_combinations)} combinations with duplicate total_transactions")
                
                total_cleared = 0
                for combo in duplicate_combinations:
                    entity_name = combo[0]
                    date = combo[1]
                    shift = combo[2]
                    row_count = combo[3]
                    
                    try:
                        # Get the first row (by id) to keep the value
                        cursor.execute("""
                            SELECT id, total_transactions
                            FROM public.submissions
                            WHERE entity_name = %s
                            AND date = %s
                            AND shift = %s
                            AND total_transactions IS NOT NULL
                            AND total_transactions != 0
                            ORDER BY id
                            LIMIT 1
                        """, (entity_name, date, shift))
                        
                        keep_row = cursor.fetchone()
                        if not keep_row:
                            continue
                        
                        keep_id = keep_row[0]
                        keep_value = keep_row[1]
                        
                        # Clear total_transactions from all other rows (except the one we're keeping)
                        cursor.execute("""
                            UPDATE public.submissions
                            SET total_transactions = 0
                            WHERE entity_name = %s
                            AND date = %s
                            AND shift = %s
                            AND id != %s
                            AND total_transactions IS NOT NULL
                            AND total_transactions != 0
                        """, (entity_name, date, shift, keep_id))
                        
                        cleared_count = cursor.rowcount
                        conn.commit()
                        
                        if cleared_count > 0:
                            total_cleared += cleared_count
                            background_log(f"[{datetime.now()}] Cleaned up {cleared_count} duplicate(s) for "
                                  f"entity_name='{entity_name}', date='{date}', shift='{shift}'. "
                                  f"Kept value {keep_value} in row id={keep_id}")
                    
                    except Exception as e:
                        conn.rollback()
                        background_log(f"[{datetime.now()}] Error cleaning up duplicates for "
                              f"entity_name='{entity_name}', date='{date}', shift='{shift}': {e}")
                
                background_log(f"[{datetime.now()}] Cleanup complete. Total rows cleared: {total_cleared}")
            
            cursor.close()
            conn.close()
            
        except Exception as e:
            background_log(f"[{datetime.now()}] Error in cleanup_duplicate_total_transactions: {e}")
            background_log(f"Traceback: {traceback.format_exc()}")
        
        # Wait 5 minutes before next check
        time.sleep(300)


def cleanup_duplicate_revenue():
    """
    Background function that runs every 5 minutes.
    Cleans up duplicate revenue values for the same (entity_name, date, shift) combination.
    Keeps the value in one row (first by id) and clears it from all other duplicate rows.
    """
    while True:
        try:
            conn = get_db_connection()
            if not conn:
                background_log(f"[{datetime.now()}] Database connection failed (cleanup_duplicate_revenue)")
                time.sleep(300)  # Wait 5 minutes
                continue
            
            cursor = conn.cursor()
            
            # Helper function to ensure valid connection/cursor
            def ensure_db_connection():
                nonlocal conn, cursor
                try:
                    # Test if connection is still alive
                    cursor.execute("SELECT 1")
                    cursor.fetchone()
                except (psycopg2.InterfaceError, psycopg2.OperationalError, AttributeError, Exception):
                    # Connection is dead, recreate it
                    background_log(f"[{datetime.now()}] Database connection lost, recreating...")
                    try:
                        if cursor:
                            cursor.close()
                    except:
                        pass
                    try:
                        if conn:
                            conn.close()
                    except:
                        pass
                    conn = get_db_connection()
                    if conn:
                        cursor = conn.cursor()
                    else:
                        raise Exception("Failed to recreate database connection")
            
            # Ensure connection is valid before starting
            ensure_db_connection()
            
            # Find all combinations of (entity_name, date, shift) that have multiple rows
            # with non-zero revenue values
            cursor.execute("""
                SELECT entity_name, date, shift, COUNT(*) as row_count
                FROM public.submissions
                WHERE revenue IS NOT NULL
                AND revenue != 0
                GROUP BY entity_name, date, shift
                HAVING COUNT(*) > 1
            """)
            
            duplicate_combinations = cursor.fetchall()
            
            if not duplicate_combinations:
                background_log(f"[{datetime.now()}] No duplicate revenue found. Cleanup complete.")
            else:
                background_log(f"[{datetime.now()}] Found {len(duplicate_combinations)} combinations with duplicate revenue")
                
                total_cleared = 0
                for combo in duplicate_combinations:
                    entity_name = combo[0]
                    date = combo[1]
                    shift = combo[2]
                    row_count = combo[3]
                    
                    try:
                        # Get the first row (by id) to keep the value
                        cursor.execute("""
                            SELECT id, revenue
                            FROM public.submissions
                            WHERE entity_name = %s
                            AND date = %s
                            AND shift = %s
                            AND revenue IS NOT NULL
                            AND revenue != 0
                            ORDER BY id
                            LIMIT 1
                        """, (entity_name, date, shift))
                        
                        keep_row = cursor.fetchone()
                        if not keep_row:
                            continue
                        
                        keep_id = keep_row[0]
                        keep_value = keep_row[1]
                        
                        # Clear revenue from all other rows (except the one we're keeping)
                        cursor.execute("""
                            UPDATE public.submissions
                            SET revenue = NULL
                            WHERE entity_name = %s
                            AND date = %s
                            AND shift = %s
                            AND id != %s
                            AND revenue IS NOT NULL
                            AND revenue != 0
                        """, (entity_name, date, shift, keep_id))
                        
                        cleared_count = cursor.rowcount
                        conn.commit()
                        
                        if cleared_count > 0:
                            total_cleared += cleared_count
                            background_log(f"[{datetime.now()}] Cleaned up {cleared_count} duplicate(s) for "
                                  f"entity_name='{entity_name}', date='{date}', shift='{shift}'. "
                                  f"Kept value {keep_value} in row id={keep_id}")
                    
                    except Exception as e:
                        conn.rollback()
                        background_log(f"[{datetime.now()}] Error cleaning up duplicates for "
                              f"entity_name='{entity_name}', date='{date}', shift='{shift}': {e}")
                
                background_log(f"[{datetime.now()}] Cleanup complete. Total rows cleared: {total_cleared}")
            
            cursor.close()
            conn.close()
            
        except Exception as e:
            background_log(f"[{datetime.now()}] Error in cleanup_duplicate_revenue: {e}")
            background_log(f"Traceback: {traceback.format_exc()}")
        
        # Wait 5 minutes before next check
        time.sleep(300)


def process_total_transactions():
    """
    Background function that runs every 1 minute.
    Checks submissions with empty total_transactions column and processes vrn_file_url.
    Counts number of rows in Excel file after header row.
    """
    while True:
        try:
            conn = get_db_connection()
            if not conn:
                background_log(f"[{datetime.now()}] Database connection failed (total_transactions)")
                time.sleep(60)
                continue
            
            cursor = conn.cursor()
            
            # Helper function to ensure valid connection/cursor
            def ensure_db_connection():
                nonlocal conn, cursor
                try:
                    # Test if connection is still alive
                    cursor.execute("SELECT 1")
                    cursor.fetchone()
                except (psycopg2.InterfaceError, psycopg2.OperationalError, AttributeError, Exception):
                    # Connection is dead, recreate it
                    background_log(f"[{datetime.now()}] Database connection lost, recreating...")
                    try:
                        if cursor:
                            cursor.close()
                    except:
                        pass
                    try:
                        if conn:
                            conn.close()
                    except:
                        pass
                    conn = get_db_connection()
                    if conn:
                        cursor = conn.cursor()
                    else:
                        raise Exception("Failed to recreate database connection")
            
            # Ensure connection is valid before starting
            ensure_db_connection()
            
            # Find rows where total_transactions is 0 (default value) and vrn_file_url is not empty
            cursor.execute("""
                SELECT id, vrn_file_url, entity_name, date, shift
                FROM public.submissions
                WHERE total_transactions = 0 
                AND vrn_file_url IS NOT NULL 
                AND vrn_file_url != ''
                AND file_link IS NOT NULL 
                AND file_link != ''
            """)
            
            rows = cursor.fetchall()
            
            for row in rows:
                submission_id = row[0]
                vrn_file_url = row[1]
                entity_name = row[2]
                date = row[3]
                shift = row[4]

                local_path = None
                vrn_file_path = None
                try:
                    # Check if total_transactions already has a value in any row for this combination
                    ensure_db_connection()
                    cursor.execute("""
                        SELECT id, total_transactions
                        FROM public.submissions
                        WHERE entity_name = %s
                        AND date = %s
                        AND shift = %s
                        AND total_transactions IS NOT NULL
                        AND total_transactions != 0
                        ORDER BY id
                        LIMIT 1
                    """, (entity_name, date, shift))
                    
                    existing_row = cursor.fetchone()
                    if existing_row:
                        background_log(f"[{datetime.now()}] SKIPPED: total_transactions already has value '{existing_row[1]}' "
                              f"for entity_name='{entity_name}', date='{date}', shift='{shift}' "
                              f"(row id={existing_row[0]})")
                        # Mark current row as processed to prevent infinite retry
                        cursor.execute("""
                            UPDATE public.submissions
                            SET total_transactions = 0
                            WHERE id = %s
                        """, (submission_id,))
                        conn.commit()
                        continue
                    
                    # Download the file
                    background_log(f"[{datetime.now()}] Downloading VRN file for total_transactions - ID {submission_id}: {entity_name}")
                    response = requests.get(vrn_file_url, timeout=30)
                    response.raise_for_status()
                    
                    # Save file temporarily (cross-platform temp directory)
                    temp_dir = tempfile.gettempdir()
                    timestamp = datetime.now().timestamp()
                    
                    # Get file extension from URL
                    file_ext = os.path.splitext(vrn_file_url)[1].lower()
                    local_path = os.path.join(temp_dir, f"temp_file_total_transactions_{submission_id}_{timestamp}{file_ext}")
                    vrn_file_path = os.path.join(temp_dir, f"temp_excel_total_transactions_{submission_id}_{timestamp}.xlsx")
                    
                    # Save downloaded file
                    with open(local_path, 'wb') as f:
                        f.write(response.content)
                    
                    # Convert CSV to Excel if needed
                    if file_ext == ".csv":
                        background_log(f"  [INFO] CSV detected - converting to XLSX...")
                        try: 
                            try: 
                                df = pd.read_csv(local_path)
                            except Exception as e:
                                background_log(f"  [WARN] Direct read failed: {e}")
                                background_log("  [INFO] Trying header-detection fallback...")
                                df = read_csv_with_header_detection(local_path)
                            
                            # Sanitize data to remove invalid Excel characters
                            background_log("  [INFO] Sanitizing data for Excel compatibility...")
                            df = sanitize_excel_data(df)
                            
                            # Save as xlsx
                            df.to_excel(vrn_file_path, index=False)
                    
                            # Remove the original .csv
                            os.remove(local_path)
                    
                            background_log("  [OK] Conversion complete & saved as vrn_file.xlsx")
                        except Exception as conv_error:
                            background_log(f"  [ERROR] CSV conversion failed: {conv_error}")
                            background_log(f"Traceback: {traceback.format_exc()}")
                            # Mark as processed with 0 to prevent infinite retry
                            try:
                                ensure_db_connection()  # Ensure connection is valid
                                cursor.execute("""
                                    UPDATE public.submissions
                                    SET total_transactions = 0
                                    WHERE id = %s
                                """, (submission_id,))
                                conn.commit()
                            except Exception as db_error:
                                background_log(f"[{datetime.now()}] Failed to update database after CSV conversion error: {db_error}")
                            # Clean up and continue to next row
                            if os.path.exists(local_path):
                                try:
                                    os.remove(local_path)
                                except Exception:
                                    pass
                            continue
                    
                    # If XLSX - just rename
                    elif file_ext == ".xlsx":
                        shutil.move(local_path, vrn_file_path)
                        background_log("  [OK] Renamed to vrn_file.xlsx")
                    else:
                        # For other extensions, try to process as Excel
                        vrn_file_path = local_path
                        background_log(f"  [WARN] Unknown file extension {file_ext}, attempting to process as Excel")
                    
                    # Count rows in Excel file using pandas and find_header_row
                    try:
                        # Read Excel file using pandas
                        df = pd.read_excel(vrn_file_path, header=None)
                        
                        # Find header row using the defined function
                        header_row_index = find_header_row(df)
                        
                        if header_row_index is None:
                            background_log(f"[{datetime.now()}] Warning: Could not find header row for ID {submission_id}, using first row as header")
                            header_row_index = 0
                        
                        # Count all rows after header row (header_row_index is 0-based in pandas)
                        # Total rows = len(df), rows after header = len(df) - (header_row_index + 1)
                        total_rows = len(df)
                        rows_after_header = total_rows - (header_row_index + 1)
                        total_transactions_count = max(0, rows_after_header)
                        
                        # Update total_transactions column - update only one row (first by id) for this combination
                        ensure_db_connection()  # Ensure connection is valid
                        cursor.execute("""
                            SELECT id
                            FROM public.submissions
                            WHERE entity_name = %s
                            AND date = %s
                            AND shift = %s
                            ORDER BY id
                            LIMIT 1
                        """, (entity_name, date, shift))
                        
                        target_row = cursor.fetchone()
                        if target_row:
                            target_id = target_row[0]
                            cursor.execute("""
                                UPDATE public.submissions
                                SET total_transactions = %s
                                WHERE id = %s
                            """, (total_transactions_count, target_id))
                            
                            conn.commit()
                            background_log(f"[{datetime.now()}] Updated ID {target_id}: total_transactions = {total_transactions_count} "
                                  f"(header at row {header_row_index + 1}) for entity_name='{entity_name}', "
                                  f"date='{date}', shift='{shift}'")
                        else:
                            background_log(f"[{datetime.now()}] WARNING: No row found to update for entity_name='{entity_name}', "
                                  f"date='{date}', shift='{shift}'")
                    
                    except Exception as e:
                        error_msg = f"[{datetime.now()}] Error processing Excel file for total_transactions - ID {submission_id}: {e}"
                        background_log(error_msg)
                        background_log(f"Traceback: {traceback.format_exc()}")
                        # Mark as processed with 0 to prevent infinite retry
                        try:
                            ensure_db_connection()  # Ensure connection is valid
                            cursor.execute("""
                                UPDATE public.submissions
                                SET total_transactions = 0
                                WHERE id = %s
                            """, (submission_id,))
                            conn.commit()
                            background_log(f"[{datetime.now()}] Marked ID {submission_id} as processed (total_transactions = 0)")
                        except Exception as db_error:
                            background_log(f"[{datetime.now()}] Failed to update database for error case: {db_error}")
                            background_log(f"Traceback: {traceback.format_exc()}")
                    
                except requests.exceptions.RequestException as e:
                    background_log(f"[{datetime.now()}] Error downloading VRN file for total_transactions - ID {submission_id}: {e}")
                except Exception as e:
                    background_log(f"[{datetime.now()}] Unexpected error processing total_transactions for ID {submission_id}: {e}")
                finally:
                    cleanup_temp_files(
                        local_path,
                        vrn_file_path,
                        f"{local_path}_clean.csv" if local_path else None,
                    )
            
            cursor.close()
            conn.close()
            
        except Exception as e:
            background_log(f"[{datetime.now()}] Error in process_total_transactions: {e}")
            background_log(f"Traceback: {traceback.format_exc()}")
        
        # Wait 1 minute before next check
        time.sleep(60)


# Not found = khawasa, bankapur, maigalganj, dukkavanipalem
def process_revenue():
    while True:
        try:
            conn = get_db_connection()
            if not conn:
                background_log(f"[{datetime.now()}] Database connection failed (revenue)")
                time.sleep(60)
                continue
            
            cursor = conn.cursor()
            
            # Find rows where revenue is NULL or 0 and etc_file_url is not empty

                                            # WHERE entity_name IN ('balibhasa')
                                                            # AND NOT entity_name IN ('galia', 'faridpur', 'gadanki', 'patgaon', 'mudhipar')
                                                                            
            cursor.execute("""
                SELECT id, etc_file_url, entity_name, date, shift
                FROM public.submissions
                WHERE file_link IS NOT NULL 
                AND file_link != ''
                AND NOT entity_name IN ('faridpur', 'gadanki', 'nathavalasa', 'marripalem')
                AND (revenue IS NULL OR revenue = 0)
                AND etc_file_url IS NOT NULL 
                AND etc_file_url != ''
            """)
            
            rows = cursor.fetchall()
            
            for row in rows:
                submission_id = row[0]
                etc_file_url = row[1]
                entity_name = row[2]
                date = row[3]
                shift = row[4]
                
                try:
                    # Check if revenue already has a value in any row for this combination
                    cursor.execute("""
                        SELECT id, revenue
                        FROM public.submissions
                        WHERE entity_name = %s
                        AND date = %s
                        AND shift = %s
                        AND revenue IS NOT NULL
                        AND revenue != 0
                        ORDER BY id
                        LIMIT 1
                    """, (entity_name, date, shift))
                    
                    existing_row = cursor.fetchone()
                    if existing_row:
                        background_log(f"[{datetime.now()}] SKIPPED: revenue already has value '{existing_row[1]}' "
                              f"for entity_name='{entity_name}', date='{date}', shift='{shift}' "
                              f"(row id={existing_row[0]})")
                        # Mark current row as processed to prevent infinite retry
                        cursor.execute("""
                            UPDATE public.submissions
                            SET revenue = NULL
                            WHERE id = %s
                        """, (submission_id,))
                        conn.commit()
                        continue
                    
                    # Download the file
                    background_log(f"[{datetime.now()}] Downloading ETC file for revenue calculation - ID {submission_id}: {entity_name}")
                    response = requests.get(etc_file_url, timeout=30)
                    response.raise_for_status()
                    
                    # Save file temporarily (cross-platform temp directory)
                    temp_dir = tempfile.gettempdir()
                    timestamp = datetime.now().timestamp()
                    
                    # Get file extension from URL
                    file_ext = os.path.splitext(etc_file_url)[1].lower()
                    local_path = os.path.join(temp_dir, f"temp_file_revenue_{submission_id}_{timestamp}{file_ext}")
                    etc_file_path = os.path.join(temp_dir, f"temp_excel_revenue_{submission_id}_{timestamp}.xlsx")
                    
                    # Save downloaded file
                    with open(local_path, 'wb') as f:
                        f.write(response.content)
                    
                    # Primary list of keywords to search for (case-insensitive)
                    settlement_keywords = ["Settlement Amount", " Settlement Amount", "Accepted Amount (Rs.)", "Accepted_Amount"]
                    
                    # Secondary list of keywords (will be provided by user)
                    secondary_settlement_keywords = ["Total Amount", "Transaction Amount", "Settled Amount (Rs.)"]  # Add secondary keywords here
                    
                    # Third list of keywords (will be provided by user)
                    tertiary_settlement_keywords = ["Fare Amount"]  # Add tertiary keywords here
                    
                    # Process CSV files - extract revenue column and convert to Excel
                    if file_ext == ".csv":
                        background_log(f"  [INFO] CSV detected - extracting revenue column and converting to Excel...")
                        try:
                            revenue_int = None
                            rows_processed = 0
                            
                            # Try primary keywords first
                            revenue_int, rows_processed = read_csv_with_revenue_header_detection(local_path, settlement_keywords, etc_file_path, None, None)
                            
                            # If revenue is 0 or None, try secondary keywords
                            if (revenue_int is None or revenue_int == 0) and secondary_settlement_keywords:
                                background_log(f"[{datetime.now()}] Revenue is 0 with primary keywords, trying secondary keywords...")
                                revenue_int, rows_processed = read_csv_with_revenue_header_detection(local_path, secondary_settlement_keywords, etc_file_path, None, None)
                            
                            # If revenue is still 0 or None, try tertiary keywords
                            if (revenue_int is None or revenue_int == 0) and tertiary_settlement_keywords:
                                background_log(f"[{datetime.now()}] Revenue is 0 with secondary keywords, trying tertiary keywords...")
                                revenue_int, rows_processed = read_csv_with_revenue_header_detection(local_path, tertiary_settlement_keywords, etc_file_path, None, None)
                            
                            if revenue_int is None:
                                background_log(f"[{datetime.now()}] Warning: Could not find settlement column for ID {submission_id}")
                                # Mark as processed with NULL to prevent infinite retry
                                try:
                                    cursor.execute("""
                                        UPDATE public.submissions
                                        SET revenue = NULL
                                        WHERE id = %s
                                    """, (submission_id,))
                                    conn.commit()
                                except (psycopg2.InterfaceError, psycopg2.OperationalError) as db_error:
                                    background_log(f"[{datetime.now()}] Database connection error: {db_error}")
                                    # Connection lost, break out of loop to reconnect
                                    break
                                except Exception as db_error:
                                    background_log(f"[{datetime.now()}] Failed to update database: {db_error}")
                            elif revenue_int > 0:
                                # Update revenue column only if revenue > 0 - update only one row (first by id) for this combination
                                try:
                                    cursor.execute("""
                                        SELECT id
                                        FROM public.submissions
                                        WHERE entity_name = %s
                                        AND date = %s
                                        AND shift = %s
                                        ORDER BY id
                                        LIMIT 1
                                    """, (entity_name, date, shift))
                                    
                                    target_row = cursor.fetchone()
                                    if target_row:
                                        target_id = target_row[0]
                                        cursor.execute("""
                                            UPDATE public.submissions
                                            SET revenue = %s
                                            WHERE id = %s
                                        """, (revenue_int, target_id))
                                        
                                        conn.commit()
                                        background_log(f"[{datetime.now()}] Updated ID {target_id}: revenue = {revenue_int} (processed {rows_processed} rows) "
                                              f"for entity_name='{entity_name}', date='{date}', shift='{shift}'")
                                    else:
                                        background_log(f"[{datetime.now()}] WARNING: No row found to update for entity_name='{entity_name}', "
                                              f"date='{date}', shift='{shift}'")
                                except (psycopg2.InterfaceError, psycopg2.OperationalError) as db_error:
                                    background_log(f"[{datetime.now()}] Database connection error: {db_error}")
                                    # Connection lost, break out of loop to reconnect
                                    break
                                except Exception as db_error:
                                    background_log(f"[{datetime.now()}] Failed to update database: {db_error}")
                            else:
                                background_log(f"[{datetime.now()}] Revenue is 0 for ID {submission_id}, marking as NULL")
                                # Mark as processed with NULL if revenue is 0
                                try:
                                    cursor.execute("""
                                        UPDATE public.submissions
                                        SET revenue = NULL
                                        WHERE id = %s
                                    """, (submission_id,))
                                    conn.commit()
                                except (psycopg2.InterfaceError, psycopg2.OperationalError) as db_error:
                                    background_log(f"[{datetime.now()}] Database connection error: {db_error}")
                                    break
                                except Exception as db_error:
                                    background_log(f"[{datetime.now()}] Failed to update database: {db_error}")
                            
                            # Clean up CSV file and Excel file
                            if os.path.exists(local_path):
                                try:
                                    os.remove(local_path)
                                    background_log(f"  [INFO] Deleted CSV file: {local_path}")
                                except Exception:
                                    pass
                            
                            if os.path.exists(etc_file_path):
                                try:
                                    os.remove(etc_file_path)
                                    background_log(f"  [INFO] Deleted Excel file: {etc_file_path}")
                                except Exception:
                                    pass
                            
                        except Exception as csv_error:
                            background_log(f"  [ERROR] CSV processing failed: {csv_error}")
                            background_log(f"Traceback: {traceback.format_exc()}")
                            # Mark as processed with NULL to prevent infinite retry
                            try:
                                cursor.execute("""
                                    UPDATE public.submissions
                                    SET revenue = NULL
                                    WHERE id = %s
                                """, (submission_id,))
                                conn.commit()
                            except (psycopg2.InterfaceError, psycopg2.OperationalError) as db_error:
                                background_log(f"[{datetime.now()}] Database connection error after CSV error: {db_error}")
                                # Connection lost, break out of loop to reconnect
                                break
                            except Exception as db_error:
                                background_log(f"[{datetime.now()}] Failed to update database after CSV error: {db_error}")
                            # Clean up and continue to next row
                            if os.path.exists(local_path):
                                try:
                                    os.remove(local_path)
                                except Exception:
                                    pass
                            continue
                    
                    # Process Excel files
                    elif file_ext == ".xlsx":
                        background_log(f"  [INFO] Excel file detected - processing...")
                        try:
                            # Read Excel file using pandas
                            df = pd.read_excel(local_path, header=None)
                            
                            # Primary list of keywords to search for (case-insensitive)
                            settlement_keywords = ["Settlement Amount", " Settlement Amount", "Accepted Amount (Rs.)", "Accepted_Amount"]
                    
                            # Secondary list of keywords (will be provided by user)
                            secondary_settlement_keywords = ["Total Amount", "Transaction Amount", "Settled Amount (Rs.)"]  # Add secondary keywords here
                            
                            # Third list of keywords (will be provided by user)
                            tertiary_settlement_keywords = ["Fare Amount"]  # Add tertiary keywords here
                            
                            # Helper function to find column index for given keywords
                            def find_column_for_keywords(keywords_list):
                                for row_idx in range(min(20, len(df))):  # Search first 20 rows
                                    row = df.iloc[row_idx]
                                    for col_idx, cell_value in enumerate(row):
                                        if pd.notna(cell_value):
                                            cell_str = str(cell_value).strip().lower()
                                            # Check if any keyword matches
                                            for keyword in keywords_list:
                                                if keyword.lower() in cell_str:
                                                    return col_idx, keyword, row_idx
                                return None, None, None
                            
                            # Try primary keywords first
                            settlement_amount_col, found_keyword, header_row = find_column_for_keywords(settlement_keywords)
                            revenue_int = None
                            rows_processed = 0
                            
                            if settlement_amount_col is not None:
                                background_log(f"[{datetime.now()}] Found primary keyword '{found_keyword}' column at index {settlement_amount_col}")
                                total_revenue, rows_processed = calculate_revenue_from_column(df, settlement_amount_col, settlement_keywords)
                                revenue_int = int(total_revenue)
                                background_log(f"[{datetime.now()}] Calculated revenue with primary keywords: {revenue_int}")
                            
                            # If revenue is 0 or None, try secondary keywords
                            if (revenue_int is None or revenue_int == 0) and secondary_settlement_keywords:
                                background_log(f"[{datetime.now()}] Revenue is 0 with primary keywords, trying secondary keywords...")
                                settlement_amount_col, found_keyword, header_row = find_column_for_keywords(secondary_settlement_keywords)
                                if settlement_amount_col is not None:
                                    background_log(f"[{datetime.now()}] Found secondary keyword '{found_keyword}' column at index {settlement_amount_col}")
                                    total_revenue, rows_processed = calculate_revenue_from_column(df, settlement_amount_col, secondary_settlement_keywords)
                                    revenue_int = int(total_revenue)
                                    background_log(f"[{datetime.now()}] Calculated revenue with secondary keywords: {revenue_int}")
                            
                            # If revenue is still 0 or None, try tertiary keywords
                            if (revenue_int is None or revenue_int == 0) and tertiary_settlement_keywords:
                                background_log(f"[{datetime.now()}] Revenue is 0 with secondary keywords, trying tertiary keywords...")
                                settlement_amount_col, found_keyword, header_row = find_column_for_keywords(tertiary_settlement_keywords)
                                if settlement_amount_col is not None:
                                    background_log(f"[{datetime.now()}] Found tertiary keyword '{found_keyword}' column at index {settlement_amount_col}")
                                    total_revenue, rows_processed = calculate_revenue_from_column(df, settlement_amount_col, tertiary_settlement_keywords)
                                    revenue_int = int(total_revenue)
                                    background_log(f"[{datetime.now()}] Calculated revenue with tertiary keywords: {revenue_int}")
                            
                            if settlement_amount_col is None:
                                all_keywords = settlement_keywords + (secondary_settlement_keywords if secondary_settlement_keywords else []) + (tertiary_settlement_keywords if tertiary_settlement_keywords else [])
                                background_log(f"[{datetime.now()}] Warning: Could not find any settlement/revenue column (keywords: {all_keywords}) for ID {submission_id}")
                                # Mark as processed with NULL to prevent infinite retry
                                try:
                                    cursor.execute("""
                                        UPDATE public.submissions
                                        SET revenue = NULL
                                        WHERE id = %s
                                    """, (submission_id,))
                                    conn.commit()
                                except (psycopg2.InterfaceError, psycopg2.OperationalError) as db_error:
                                    background_log(f"[{datetime.now()}] Database connection error: {db_error}")
                                    # Connection lost, break out of loop to reconnect
                                    break
                                except Exception as db_error:
                                    background_log(f"[{datetime.now()}] Failed to update database: {db_error}")
                            elif revenue_int > 0:
                                # Update revenue column only if revenue > 0 - update only one row (first by id) for this combination
                                try:
                                    cursor.execute("""
                                        SELECT id
                                        FROM public.submissions
                                        WHERE entity_name = %s
                                        AND date = %s
                                        AND shift = %s
                                        ORDER BY id
                                        LIMIT 1
                                    """, (entity_name, date, shift))
                                    
                                    target_row = cursor.fetchone()
                                    if target_row:
                                        target_id = target_row[0]
                                        cursor.execute("""
                                            UPDATE public.submissions
                                            SET revenue = %s
                                            WHERE id = %s
                                        """, (revenue_int, target_id))
                                        
                                        conn.commit()
                                        background_log(f"[{datetime.now()}] Updated ID {target_id}: revenue = {revenue_int} (processed {rows_processed} rows) "
                                              f"for entity_name='{entity_name}', date='{date}', shift='{shift}'")
                                    else:
                                        background_log(f"[{datetime.now()}] WARNING: No row found to update for entity_name='{entity_name}', "
                                              f"date='{date}', shift='{shift}'")
                                except (psycopg2.InterfaceError, psycopg2.OperationalError) as db_error:
                                    background_log(f"[{datetime.now()}] Database connection error: {db_error}")
                                    # Connection lost, break out of loop to reconnect
                                    break
                                except Exception as db_error:
                                    background_log(f"[{datetime.now()}] Failed to update database: {db_error}")
                                    if "cursor already closed" in str(db_error) or "connection" in str(db_error).lower():
                                        break
                            else:
                                background_log(f"[{datetime.now()}] Revenue is 0 for ID {submission_id}, marking as NULL")
                                # Mark as processed with NULL if revenue is 0
                                try:
                                    cursor.execute("""
                                        UPDATE public.submissions
                                        SET revenue = NULL
                                        WHERE id = %s
                                    """, (submission_id,))
                                    conn.commit()
                                except (psycopg2.InterfaceError, psycopg2.OperationalError) as db_error:
                                    background_log(f"[{datetime.now()}] Database connection error: {db_error}")
                                    break
                                except Exception as db_error:
                                    background_log(f"[{datetime.now()}] Failed to update database: {db_error}")
                            
                            # Clean up Excel file
                            if os.path.exists(local_path):
                                try:
                                    os.remove(local_path)
                                    background_log(f"  [INFO] Deleted Excel file: {local_path}")
                                except Exception:
                                    pass
                                    
                        except Exception as excel_error:
                            background_log(f"  [ERROR] Excel processing failed: {excel_error}")
                            background_log(f"Traceback: {traceback.format_exc()}")
                            # Mark as processed with NULL to prevent infinite retry
                            try:
                                cursor.execute("""
                                    UPDATE public.submissions
                                    SET revenue = NULL
                                    WHERE id = %s
                                """, (submission_id,))
                                conn.commit()
                            except (psycopg2.InterfaceError, psycopg2.OperationalError) as db_error:
                                background_log(f"[{datetime.now()}] Database connection error after Excel error: {db_error}")
                                # Connection lost, break out of loop to reconnect
                                break
                            except Exception as db_error:
                                background_log(f"[{datetime.now()}] Failed to update database after Excel error: {db_error}")
                            # Clean up and continue to next row
                            if os.path.exists(local_path):
                                try:
                                    os.remove(local_path)
                                except Exception:
                                    pass
                            if 'etc_file_path' in locals() and os.path.exists(etc_file_path):
                                try:
                                    os.remove(etc_file_path)
                                except Exception:
                                    pass
                            continue
                    
                    else:
                        background_log(f"  [WARN] Unknown file extension {file_ext}, skipping")
                        # Clean up downloaded file if it exists
                        if os.path.exists(local_path):
                            try:
                                os.remove(local_path)
                            except Exception:
                                pass
                        continue
                
                except requests.exceptions.RequestException as e:
                    background_log(f"[{datetime.now()}] Error downloading ETC file for revenue - ID {submission_id}: {e}")
                    # Clean up temp files if they exist
                    if 'local_path' in locals() and os.path.exists(local_path):
                        try:
                            os.remove(local_path)
                        except Exception:
                            pass
                    if 'etc_file_path' in locals() and os.path.exists(etc_file_path):
                        try:
                            os.remove(etc_file_path)
                        except Exception:
                            pass
                except Exception as e:
                    background_log(f"[{datetime.now()}] Unexpected error processing revenue for ID {submission_id}: {e}")
                    # Clean up temp files if they exist
                    if 'local_path' in locals() and os.path.exists(local_path):
                        try:
                            os.remove(local_path)
                        except Exception:
                            pass
                    if 'etc_file_path' in locals() and os.path.exists(etc_file_path):
                        try:
                            os.remove(etc_file_path)
                        except Exception:
                            pass
            
            cursor.close()
            conn.close()
            
        except Exception as e:
            background_log(f"[{datetime.now()}] Error in process_revenue: {e}")
            background_log(f"Traceback: {traceback.format_exc()}")
        
        # Wait 1 minute before next check
        time.sleep(60)


def start_background_task():
    """Start the background tasks in separate threads"""
    # Start process_exceptions thread
    # thread1 = threading.Thread(target=process_exceptions, daemon=True)
    # thread1.start()
    # background_log("Background task (process_exceptions) started")
    
    # # Start process_exception_values thread
    # thread2 = threading.Thread(target=process_exception_values, daemon=True)
    # thread2.start()
    # background_log("Background task (process_exception_values) started")
    
    # Start cleanup_duplicate_total_transactions thread
    thread_cleanup = threading.Thread(
        target=_run_background_job,
        args=(cleanup_duplicate_total_transactions,),
        daemon=True,
    )
    thread_cleanup.start()
    background_log("Background task (cleanup_duplicate_total_transactions) started")
    
    # Start cleanup_duplicate_revenue thread
    thread_cleanup_revenue = threading.Thread(
        target=_run_background_job,
        args=(cleanup_duplicate_revenue,),
        daemon=True,
    )
    thread_cleanup_revenue.start()
    background_log("Background task (cleanup_duplicate_revenue) started")
    
    # Start process_total_transactions thread
    thread3 = threading.Thread(
        target=_run_background_job,
        args=(process_total_transactions,),
        daemon=True,
    )
    thread3.start()
    background_log("Background task (process_total_transactions) started")
    
    # Start process_revenue thread
    thread4 = threading.Thread(target=process_revenue, daemon=True)
    thread4.start()
    background_log("Background task (process_revenue) started")


# ==================== FLASK ROUTES ====================

def create_dashboard_routes(app):
    """Create dashboard routes for Flask app"""
    
    @app.route('/api/dashboard-data', methods=['GET'])
    def get_dashboard_data():
        """
        API endpoint to fetch dashboard data.
        Returns: List of plazas with shifts processed and exceptions count
        Accepts optional query parameters: date_from and date_to (format: YYYY-MM-DD)
        """
        try:
            conn = get_db_connection()
            if not conn:
                return jsonify({'error': 'Database connection failed'}), 500
            
            cursor = conn.cursor()
            
            # Get date range parameters from query string
            date_from = request.args.get('date_from', None)
            date_to = request.args.get('date_to', None)
            
            # Build query with optional date filtering
            # Date filter should be in JOIN condition to maintain LEFT JOIN behavior
            join_condition = "ed.plaza_name = s.entity_name"
            query_params = []
            
            if date_from and date_to:
                join_condition += " AND s.date >= %s AND s.date <= %s"
                query_params = [date_from, date_to]
            elif date_from:
                join_condition += " AND s.date >= %s"
                query_params = [date_from]
            elif date_to:
                join_condition += " AND s.date <= %s"
                query_params = [date_to]
            
            query = """
                SELECT 
                    ed.plaza_name,
                    COUNT(CASE WHEN s.file_status = 1 THEN 1 END) as shifts_processed,
                    COALESCE(SUM(s.exceptions), 0) as total_exceptions,
                    COALESCE(SUM(CAST(s.exception_value AS NUMERIC)), 0) as total_exception_value,
                    COALESCE(SUM(s.total_transactions), 0) as total_transactions,
                    COALESCE(SUM(s.revenue), 0) as total_revenue,
                    COALESCE(SUM(s.violation_amt), 0) as total_violation_amt,
                    COALESCE(SUM(CAST(s.manual_violation AS NUMERIC)), 0) as total_manual_violation
                FROM 
                    public.email_data ed
                LEFT JOIN 
                    public.submissions s ON """ + join_condition + """
                GROUP BY 
                    ed.plaza_name
                ORDER BY 
                    ed.plaza_name
            """
            
            if query_params:
                cursor.execute(query, tuple(query_params))
            else:
                cursor.execute(query)
            columns = [desc[0] for desc in cursor.description]
            rows = cursor.fetchall()
            
            # Convert to list of dictionaries and calculate totals
            dashboard_data = []
            total_exception_value = 0.0
            total_shifts_processed = 0
            total_exceptions = 0
            total_transactions = 0
            total_revenue = 0
            total_violation_amt = 0
            total_manual_violation = 0.0
            
            for row in rows:
                exception_value_total = float(row[3]) if row[3] is not None else 0.0
                shifts_processed = int(row[1]) if row[1] is not None else 0
                exceptions = int(row[2]) if row[2] is not None else 0
                transactions = int(row[4]) if row[4] is not None else 0
                revenue = int(row[5]) if row[5] is not None else 0
                manual_violation = float(row[7]) if row[7] is not None else 0.0
                plaza_name = row[0]
                
                # Get round of acquisition for this plaza
                round_of_acquisition = get_plaza_round(plaza_name) or ''
                
                # Calculate capped violation_amt by processing individual rows
                # Fetch individual rows for this plaza to sum violation_amt row by row
                individual_query = """
                    SELECT 
                        s.violation_amt,
                        CAST(s.exception_value AS NUMERIC) as exception_value
                    FROM 
                        public.submissions s
                    WHERE 
                        s.entity_name = %s
                """
                individual_params = [plaza_name]
                
                # Add date filter if present
                if date_from and date_to:
                    individual_query += " AND s.date >= %s AND s.date <= %s"
                    individual_params.extend([date_from, date_to])
                elif date_from:
                    individual_query += " AND s.date >= %s"
                    individual_params.append(date_from)
                elif date_to:
                    individual_query += " AND s.date <= %s"
                    individual_params.append(date_to)
                
                individual_query += " ORDER BY s.id"
                
                cursor.execute(individual_query, tuple(individual_params))
                individual_rows = cursor.fetchall()
                
                # Sum violation_amt row by row, stopping when it exceeds exception_value_total
                # If it exceeds, subtract the last addition amount
                violation_amt_capped = 0.0
                for ind_row in individual_rows:
                    violation_amt_row = float(ind_row[0]) if ind_row[0] is not None else 0.0
                    
                    # Add the current row's violation_amt
                    violation_amt_capped += violation_amt_row
                    
                    # Check if we've exceeded the total exception_value
                    if violation_amt_capped > exception_value_total:
                        # Subtract the last addition (the current row's amount that caused the exceed)
                        violation_amt_capped -= violation_amt_row
                        break
                
                # Final safety check: ensure violation_amt never exceeds exception_value
                violation_amt = min(violation_amt_capped, exception_value_total)
                
                total_exception_value += exception_value_total
                total_shifts_processed += shifts_processed
                total_exceptions += exceptions
                total_transactions += transactions
                total_revenue += revenue
                total_violation_amt += violation_amt
                total_manual_violation += manual_violation
                
                dashboard_data.append({
                    'plaza_name': plaza_name,
                    'round_of_acquisition': round_of_acquisition,
                    'shifts_processed': shifts_processed,
                    'exceptions': exceptions,
                    'exception_value': exception_value_total,
                    'total_transactions': transactions,
                    'revenue': revenue,
                    'violation_amt': violation_amt,
                    'manual_violation': manual_violation
                })
            
            # Get min and max dates available in submissions table (for date filter initialization)
            cursor.execute("""
                SELECT MIN(date) as min_date, MAX(date) as max_date
                FROM public.submissions
                WHERE date IS NOT NULL
            """)
            date_range = cursor.fetchone()
            min_date = date_range[0].strftime('%Y-%m-%d') if date_range[0] else None
            max_date = date_range[1].strftime('%Y-%m-%d') if date_range[1] else None
            
            cursor.close()
            conn.close()
            
            return jsonify({
                'status': 'success',
                'data': dashboard_data,
                'total_plazas': len(dashboard_data),
                'total_shifts_processed': total_shifts_processed,
                'total_exceptions': total_exceptions,
                'total_exception_value': total_exception_value,
                'total_transactions': total_transactions,
                'total_revenue': total_revenue,
                'total_violation_amt': total_violation_amt,
                'total_manual_violation': total_manual_violation,
                'min_date': min_date,
                'max_date': max_date,
                'timestamp': datetime.now().isoformat()
            }), 200
        
        except Exception as e:
            print(f"Error fetching dashboard data: {e}")
            return jsonify({'error': str(e)}), 500
    
    
    @app.route('/dashboard2', methods=['GET'])
    def dashboard2():
        return render_template('dashboard2.html')

    @app.route('/exemption-violations', methods=['GET'])
    def exemption_violations():
        return render_template('exemption_violations.html')
    
