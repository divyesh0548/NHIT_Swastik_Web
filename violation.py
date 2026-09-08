import pandas as pd
import os
import time
import glob

def process_violation_amount_fast(excel_file_path):
    start_time = time.time()
    
    if not os.path.exists(excel_file_path):
        elapsed_time = time.time() - start_time
        return None, 0, 0, "❌ File not found", elapsed_time

    print("Reading Excel file (single pass)...")

    # Read only first 50 rows to detect header
    preview = pd.read_excel(
        excel_file_path,
        nrows=50,
        header=None,
        engine="openpyxl"
    )

    violation_col = None
    header_row = None

    for r in range(len(preview)):
        for c in range(len(preview.columns)):
            val = preview.iat[r, c]
            if pd.notna(val):
                text = str(val).lower()
                if "violation" in text and "amt" in text:
                    violation_col = c
                    header_row = r
                    break
        if violation_col is not None:
            break

    if violation_col is None:
        elapsed_time = time.time() - start_time
        return None, 0, 0, "❌ Violation Amount column not found", elapsed_time

    print(f"Found Violation Amount at column {violation_col}, row {header_row}")

    # Read ONLY the violation column
    df = pd.read_excel(
        excel_file_path,
        usecols=[violation_col],
        skiprows=header_row + 1,
        header=None,
        engine="openpyxl"
    )

    # Clean & convert
    series = (
        df.iloc[:, 0]
        .astype(str)
        .str.replace(r"[₹$,€]", "", regex=True)
        .str.replace(",", "")
        .str.strip()
    )

    numeric = pd.to_numeric(series, errors="coerce")

    total = numeric[numeric > 0].sum()
    valid_rows = numeric[numeric > 0].count()  # Rows with valid positive numbers
    total_rows = len(df)  # Total rows read
    
    elapsed_time = time.time() - start_time

    return int(total), int(valid_rows), int(total_rows), "✓ Success", elapsed_time


def process_folder_violations(folder_path):
    """
    Process all Excel files in a folder and calculate total violations across all files.
    
    Args:
        folder_path: Path to the folder containing Excel files
    
    Returns:
        Dictionary with aggregated results
    """
    start_time = time.time()
    
    if not os.path.exists(folder_path):
        return {
            'error': f"❌ Folder not found: {folder_path}",
            'total_violations': 0,
            'total_valid_rows': 0,
            'total_rows_processed': 0,
            'files_processed': 0,
            'files_failed': 0,
            'time_taken': 0
        }
    
    if not os.path.isdir(folder_path):
        return {
            'error': f"❌ Path is not a directory: {folder_path}",
            'total_violations': 0,
            'total_valid_rows': 0,
            'total_rows_processed': 0,
            'files_processed': 0,
            'files_failed': 0,
            'time_taken': 0
        }
    
    # Find all Excel files in the folder
    excel_files = []
    excel_files.extend(glob.glob(os.path.join(folder_path, "*.xlsx")))
    excel_files.extend(glob.glob(os.path.join(folder_path, "*.xls")))
    
    if not excel_files:
        elapsed_time = time.time() - start_time
        return {
            'error': f"❌ No Excel files found in folder: {folder_path}",
            'total_violations': 0,
            'total_valid_rows': 0,
            'total_rows_processed': 0,
            'files_processed': 0,
            'files_failed': 0,
            'time_taken': elapsed_time
        }
    
    print(f"\n{'='*60}")
    print(f"PROCESSING FOLDER: {folder_path}")
    print(f"Found {len(excel_files)} Excel file(s)")
    print(f"{'='*60}\n")
    
    # Aggregate totals
    total_violations = 0
    total_valid_rows = 0
    total_rows_processed = 0
    files_processed = 0
    files_failed = 0
    file_results = []
    
    # Process each file
    for idx, excel_file in enumerate(excel_files, 1):
        file_name = os.path.basename(excel_file)
        print(f"[{idx}/{len(excel_files)}] Processing: {file_name}")
        
        try:
            total, valid_rows, total_rows, message, file_time = process_violation_amount_fast(excel_file)
            
            if total is not None:
                total_violations += total
                total_valid_rows += valid_rows
                total_rows_processed += total_rows
                files_processed += 1
                
                file_results.append({
                    'file_name': file_name,
                    'violations': total,
                    'valid_rows': valid_rows,
                    'total_rows': total_rows,
                    'time_taken': file_time,
                    'status': '✓ Success'
                })
                
                print(f"  ✓ Violations: {total:,} | Valid Rows: {valid_rows:,} | Time: {file_time:.2f}s")
            else:
                files_failed += 1
                file_results.append({
                    'file_name': file_name,
                    'violations': 0,
                    'valid_rows': 0,
                    'total_rows': 0,
                    'time_taken': file_time,
                    'status': message
                })
                print(f"  {message}")
        except Exception as e:
            files_failed += 1
            file_results.append({
                'file_name': file_name,
                'violations': 0,
                'valid_rows': 0,
                'total_rows': 0,
                'time_taken': 0,
                'status': f"❌ Error: {str(e)}"
            })
            print(f"  ❌ Error processing file: {str(e)}")
        
        print()  # Empty line between files
    
    elapsed_time = time.time() - start_time
    
    return {
        'total_violations': total_violations,
        'total_valid_rows': total_valid_rows,
        'total_rows_processed': total_rows_processed,
        'files_processed': files_processed,
        'files_failed': files_failed,
        'total_files': len(excel_files),
        'time_taken': elapsed_time,
        'file_results': file_results
    }


# Main execution
if __name__ == "__main__":
    import sys
    
    # Check if folder path is provided as command line argument
    if len(sys.argv) > 1:
        folder_path = sys.argv[1]
    else:
        # Default: use current directory or prompt user
        folder_path = input("Enter folder path (or press Enter for current directory): ").strip()
        if not folder_path:
            folder_path = os.getcwd()
    
    # Process folder
    results = process_folder_violations(folder_path)
    
    # Display results
    print(f"\n{'='*60}")
    print(f"AGGREGATED RESULTS")
    print(f"{'='*60}")
    
    if 'error' in results:
        print(f"Error: {results['error']}")
    else:
        print(f"Total Files Processed: {results['files_processed']}/{results['total_files']}")
        if results['files_failed'] > 0:
            print(f"Files Failed: {results['files_failed']}")
        print(f"\nTotal Violation Amount: {results['total_violations']:,}")
        print(f"Total Rows with Valid Data: {results['total_valid_rows']:,}")
        print(f"Total Rows Processed: {results['total_rows_processed']:,}")
        print(f"Total Time Taken: {results['time_taken']:.2f} seconds ({results['time_taken']/60:.2f} minutes)")
        
        # Display per-file summary
        if results['file_results']:
            print(f"\n{'='*60}")
            print(f"PER-FILE SUMMARY")
            print(f"{'='*60}")
            for file_result in results['file_results']:
                status_icon = "✓" if file_result['status'] == '✓ Success' else "❌"
                print(f"{status_icon} {file_result['file_name']}")
                if file_result['status'] == '✓ Success':
                    print(f"   Violations: {file_result['violations']:,} | "
                          f"Valid Rows: {file_result['valid_rows']:,} | "
                          f"Time: {file_result['time_taken']:.2f}s")
                else:
                    print(f"   {file_result['status']}")
    
    print(f"{'='*60}\n")