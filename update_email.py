import pandas as pd
import psycopg2
import os
from dotenv import load_dotenv

load_dotenv()

DB_HOST = os.getenv("DB_HOST")
DB_PORT = int(os.getenv("DB_PORT", 5432))
DB_NAME = os.getenv("DB_NAME")
DB_USER = os.getenv("DB_USER")
DB_PASSWORD = os.getenv("DB_PASSWORD")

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
        print(f"Error connecting to database: {e}")
        return None


def update_emails_from_excel(excel_path):
    # Read Excel file
    print("Reading Excel file...")
    df = pd.read_excel(excel_path)
    
    # Convert plaza names to lowercase and clean whitespace
    df['plaza_name_lower'] = df['Name of Plazas'].str.lower().str.strip()
    
    print(f"Found {len(df)} plazas in Excel file")
    print("\nSample data:")
    print(df[['Name of Plazas', 'plaza_name_lower', 'Email ID']].head())
    
    # Connect to database
    print("\nConnecting to database...")
    conn = get_db_connection()
    
    if not conn:
        print("❌ Failed to connect to database")
        return
    
    cursor = conn.cursor()
    
    # Update email addresses
    updated_count = 0
    not_found_count = 0
    error_count = 0
    
    print("\nUpdating email addresses...\n")
    
    for index, row in df.iterrows():
        plaza_name_lower = row['plaza_name_lower']
        email = row['Email ID']
        
        try:
            # Check if plaza exists in database (case-insensitive)
            cursor.execute(
                "SELECT plaza_name FROM email_data WHERE LOWER(plaza_name) = %s",
                (plaza_name_lower,)
            )
            result = cursor.fetchone()
            
            if result:
                # Update email
                cursor.execute(
                    "UPDATE email_data SET email_id = %s WHERE LOWER(plaza_name) = %s",
                    (email, plaza_name_lower)
                )
                conn.commit()
                updated_count += 1
                print(f"✅ Updated: {row['Name of Plazas']} → {email}")
            else:
                not_found_count += 1
                print(f"⚠️  Not found in DB: {row['Name of Plazas']}")
                
        except Exception as e:
            error_count += 1
            print(f"❌ Error updating {row['Name of Plazas']}: {e}")
            conn.rollback()
    
    # Close connection
    cursor.close()
    conn.close()
    
    # Summary
    print("\n" + "="*60)
    print("UPDATE SUMMARY")
    print("="*60)
    print(f"✅ Successfully updated: {updated_count}")
    print(f"⚠️  Not found in database: {not_found_count}")
    print(f"❌ Errors: {error_count}")
    print(f"📊 Total processed: {len(df)}")
    print("="*60)


def preview_email_updates(excel_path):
    """
    Preview which emails would be updated (DRY RUN - no actual updates)
    """
    
    # Read Excel file
    print("Reading Excel file...")
    df = pd.read_excel(excel_path)
    
    # Convert plaza names to lowercase
    df['plaza_name_lower'] = df['Name of Plazas'].str.lower().str.strip()
    
    # Connect to database
    print("Connecting to database...")
    conn = get_db_connection()
    
    if not conn:
        print("❌ Failed to connect to database")
        return
    
    cursor = conn.cursor()
    
    # Preview changes
    updates = []
    not_found = []
    
    print("\n" + "="*80)
    print("DRY RUN - PREVIEW OF CHANGES")
    print("="*80 + "\n")
    
    for index, row in df.iterrows():
        plaza_name_lower = row['plaza_name_lower']
        new_email = row['Email ID']
        
        # Check if plaza exists and get current email
        cursor.execute(
            "SELECT plaza_name, email_id FROM email_data WHERE LOWER(plaza_name) = %s",
            (plaza_name_lower,)
        )
        result = cursor.fetchone()
        
        if result:
            current_plaza_name, current_email = result
            updates.append({
                'Plaza': row['Name of Plazas'],
                'DB Plaza Name': current_plaza_name,
                'Current Email': current_email or '(empty)',
                'New Email': new_email,
                'Changed': current_email != new_email
            })
        else:
            not_found.append(row['Name of Plazas'])
    
    cursor.close()
    conn.close()
    
    # Display updates
    if updates:
        updates_df = pd.DataFrame(updates)
        print("UPDATES TO BE MADE:")
        print(updates_df.to_string(index=False))
        print(f"\nTotal matches: {len(updates)}")
        print(f"Actual changes: {updates_df['Changed'].sum()}")
    
    # Display not found
    if not_found:
        print("\n" + "="*80)
        print("PLAZAS NOT FOUND IN DATABASE:")
        print("="*80)
        for plaza in not_found:
            print(f"  - {plaza}")
        print(f"\nTotal not found: {len(not_found)}")


def add_manual_violation_column():
    """Add file_status column to submissions table"""
    conn = get_db_connection()
    
    if conn is None:
        print("Failed to connect to database")
        return False
    
    try:
        with conn.cursor() as cursor:
            # SQL query to add the columns
            alter_query = """
                ALTER TABLE public.submissions
                ADD COLUMN manual_violation INTEGER NULL DEFAULT 0
            """
            
            cursor.execute(alter_query)
            conn.commit()
            
            print("✓ Column 'manual_violation' added successfully to 'submissions' table")
            return True
            
    except psycopg2.Error as e:
        conn.rollback()
        print(f"Error adding column: {e}")
        return False
    
    finally:
        conn.close()
        

if __name__ == "__main__":
    EXCEL_PATH = "nhit_emails.xlsx"
    
    # First preview the changes
    print("Running preview mode...\n")
    # preview_email_updates(EXCEL_PATH)
    
    add_manual_violation_column()
