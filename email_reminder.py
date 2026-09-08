import psycopg2
import pandas as pd
from apscheduler.schedulers.background import BackgroundScheduler
from datetime import datetime, timedelta
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import pytz
import re
import os
from dotenv import load_dotenv

load_dotenv()

# Email configuration
SMTP_SERVER = os.getenv("SMTP_SERVER", "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", 587))
SENDER_EMAIL = os.getenv("SENDER_EMAIL")
SENDER_PASSWORD = os.getenv("SENDER_PASSWORD")

DB_HOST = os.getenv("DB_HOST")
DB_PORT = int(os.getenv("DB_PORT", 5432))
DB_NAME = os.getenv("DB_NAME")
DB_USER = os.getenv("DB_USER")
DB_PASSWORD = os.getenv("DB_PASSWORD")

# Timezone (adjust to your timezone)
IST = pytz.timezone('Asia/Kolkata')

# Shift definitions
SHIFTS = {
    "12_8": {"start": 0, "end": 8, "check_time": "08:30"},
    "8_4": {"start": 8, "end": 16, "check_time": "16:30"},
    "4_12": {"start": 16, "end": 24, "check_time": "00:30"}
}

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


def get_all_plaza_emails():
    """Fetch all plaza names and email IDs as list of dicts"""
    conn = get_db_connection()
    if not conn:
        return []
    
    try:
        cursor = conn.cursor()
        query = "SELECT plaza_name, email_id FROM email_data"
        cursor.execute(query)
        results = cursor.fetchall()
        cursor.close()
        conn.close()
        
        # Return list of dicts
        return [{"plaza_name": row[0], "email_id": row[1]} for row in results]
    except psycopg2.Error as e:
        print(f"Error fetching emails: {e}")
        if conn:
            conn.close()
        return []


def get_check_date_for_shift(shift_name):
    """
    Get the correct date to check based on shift and current time.
    For night shifts (4_12), if current time is after midnight but before shift end,
    we need to check previous day's submissions.
    """
    now = datetime.now(IST)
    current_date = now.date()
    current_hour = now.hour
    
    # If it's the 4_12 shift and current time is between 00:00 and 01:00 (12:45 AM check time)
    # We should look for yesterday's submissions
    # if shift_name == "4_12" and current_hour < 4:  # Before 4 AM
    if shift_name == "4_12" :  # Before 4 AM
        check_date = current_date - timedelta(days=1)
        print(f"Night shift detected: Checking previous day {check_date} for shift {shift_name}")
        return check_date
    
    return current_date



def get_submitted_entities_for_shift(shift_name, check_date):
    """Get list of entities that have already submitted for given shift and date"""
    conn = get_db_connection()
    if not conn:
        return []
    
    try:
        # Convert string to date if necessary
        if isinstance(check_date, str):
            check_date = datetime.strptime(check_date, "%Y-%m-%d").date()
        
        cursor = conn.cursor()
        query = """
            SELECT DISTINCT entity_name 
            FROM submissions 
            WHERE shift = %s AND date = %s
        """
        cursor.execute(query, (shift_name, check_date))
        results = cursor.fetchall()
        cursor.close()
        conn.close()
        
        return [row[0] for row in results]
    except psycopg2.Error as e:
        print(f"Error fetching submissions: {e}")
        if conn:
            conn.close()
        return []

def format_entity_name(entity_name):
    """
    Format entity name: remove special characters and capitalize first letter of each word.
    Example: 'odhaki_paipkhar' -> 'Odhaki Paipkhar'
    """
    # Split by special characters (underscore, dash, etc.) and filter out empty strings
    words = re.split(r'[_\-\s]+', entity_name)
    words = [word for word in words if word]  # Remove empty strings
    
    # Capitalize first letter of each word
    formatted_words = [word.capitalize() for word in words]
    
    # Join with spaces
    return ' '.join(formatted_words)

def send_reminder_email(recipient_email, plaza_name, shift_name, shift_time, submission_date):
    try:
        # Define CC recipients
        # cc_emails = [
        #     "jyotibaghel@nhit.co.in",
        #     "vijaykumar@nhit.co.in",
        #     "rahulagrawal@nhit.co.in"
        # ]
        
        print(f"Original recipient : {recipient_email}")
        # cc_emails = [
        #     "divyeshparmar0548@gmail.com"
        # ]
        
        capital_plaza_name = format_entity_name(entity_name=plaza_name)
        
        # recipient_email = "divyeshparmar0909@gmail.com"
        
        # Create message
        msg = MIMEMultipart()
        msg['From'] = SENDER_EMAIL
        msg['To'] = recipient_email
        # msg['Cc'] = ', '.join(cc_emails)
        msg['Subject'] = f"Reminder: Form Submission Pending - {shift_time} Shift"
        
        # Email body - show the actual shift date, not current date
        body = f"""
Dear {capital_plaza_name} Team,

The VRN and ETC files are yet to be uploaded. Request you to upload them at the earliest.

Shift Details:
- Shift: {shift_time}
- Date: {submission_date}

If you have already submitted, please ignore this email.

Best regards,
Sharp and Tannan Associates
        """
        
        msg.attach(MIMEText(body, 'plain'))
        
        # Combine To and CC for actual sending
        all_recipients = [recipient_email]
        
        # Send email
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.sendmail(SENDER_EMAIL, all_recipients, msg.as_string())
        server.quit()
        
        print(f"Reminder email sent to {plaza_name} ({recipient_email}) for shift {shift_name} (date: {submission_date})")
        # print(f"   CC: {', '.join(cc_emails)}")
        return True
    except Exception as e:
        print(f"Error sending email to {plaza_name}: {e}")
        return False

# TEST_PLAZAS = ["aroli", "raibha", "hattargi", "hebbalu", "bahadrabad", "galia", "chhapar", "dhaneshwar", "khemana", "marripalem"] 

def check_and_send_reminders(shift_name, shift_time):
    try:
        # Get the correct date to check based on shift
        check_date = get_check_date_for_shift(shift_name)
        
        print(f"\n{'='*50}")
        print(f"Checking shift: {shift_name} ({shift_time})")
        print(f"Check date: {check_date}")
        print(f"Current time: {datetime.now(IST).strftime('%Y-%m-%d %H:%M:%S')}")
        print(f"{'='*50}\n")
        
        # Get list of entities that have already submitted
        submitted_entities = get_submitted_entities_for_shift(shift_name, check_date)
        print(f"Entities that submitted: {submitted_entities}")
        
        # Get all entities from email_data table
        all_entities = get_all_plaza_emails()
        
        if not all_entities:
            print("No entities found in email_data table")
            return
        
        submitted_lower = [s.lower() for s in submitted_entities]
        
        # Filter to test plazas who have not submitted yet
        pending_entities = [
            entity for entity in all_entities
            if entity["plaza_name"].lower() not in submitted_lower
        ]
        
        print(f"\nPending submissions: {len(pending_entities)}")
        
        # Send reminder emails
        for entity in pending_entities:
            plaza_name = entity['plaza_name']
            email = entity['email_id']
            print(f"Sending reminder to: {plaza_name} ({email})")
            send_reminder_email(email, plaza_name, shift_name, shift_time, check_date)
            
        print(f"\nReminder check completed for {shift_name} shift")
        
    except Exception as e:
        print(f"Error in check_and_send_reminders: {e}")


def check_shift_12_8():
    """Check for 12AM-8AM shift at 8:45 AM"""
    check_and_send_reminders("12_8", "12AM to 8AM")

def check_shift_8_4():
    """Check for 8AM-4PM shift at 4:45 PM"""
    check_and_send_reminders("8_4", "8AM to 4PM")

def check_shift_4_12():
    """Check for 4PM-12AM shift at 12:45 AM"""
    check_and_send_reminders("4_12", "4PM to 12AM")

def start_reminder_scheduler():
    scheduler = BackgroundScheduler(timezone=IST)
    
    # 12AM-8AM shift: Check at 8:45 AM
    scheduler.add_job(
        check_shift_12_8,
        'cron',
        hour=9,
        minute=30,
        id='shift_12_8_check',
        misfire_grace_time=60    
    )
    
    # 8AM-4PM shift: Check at 4:45 PM
    scheduler.add_job(
        check_shift_8_4,
        'cron',
        hour=15,
        minute=30,
        id='shift_8_4_check',
        misfire_grace_time=60 
    )
    
    # 4PM-12AM shift: Check at 12:45 AM
    scheduler.add_job(
        check_shift_4_12,
        'cron',
        hour=1,
        minute=30,
        id='shift_4_12_check',
        misfire_grace_time=60 
    )
    
    scheduler.start()
    print("Reminder scheduler started!")
    print("Scheduled checks:")
    print("- 12AM-8AM shift: Daily at 8:45 AM")
    print("- 8AM-4PM shift: Daily at 4:45 PM")
    print("- 4PM-12AM shift: Daily at 12:45 AM")
    
    return scheduler
