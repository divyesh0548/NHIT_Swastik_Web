from flask import Flask, render_template, request, redirect, url_for, flash, send_from_directory
from flask_wtf import FlaskForm
from flask_wtf.file import FileField, FileAllowed
from wtforms import StringField, EmailField, DateField, SubmitField, RadioField
from botocore.exceptions import NoCredentialsError, ClientError
from wtforms.validators import DataRequired, Email
from werkzeug.utils import secure_filename
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
import os
from dotenv import load_dotenv

load_dotenv()

import pandas as pd
import boto3
import psycopg2
from psycopg2.extras import RealDictCursor
from psycopg2 import sql
import pytz
import re
from email_reminder import start_reminder_scheduler
from dashboard_routes import create_dashboard_routes, start_background_task


current_time = datetime.now(ZoneInfo("Asia/Kolkata"))


DB_HOST = os.getenv("DB_HOST")
DB_PORT = int(os.getenv("DB_PORT", 5432))
DB_NAME = os.getenv("DB_NAME")
DB_USER = os.getenv("DB_USER")
DB_PASSWORD = os.getenv("DB_PASSWORD")

# NHIT Database configuration
NHIT_DB_NAME = os.getenv("NHIT_DB_NAME")
NHIT_DB_USER = os.getenv("NHIT_DB_USER")
NHIT_DB_PASSWORD = os.getenv("NHIT_DB_PASSWORD")
NHIT_DB_HOST = os.getenv("NHIT_DB_HOST")
NHIT_DB_PORT = int(os.getenv("NHIT_DB_PORT", 5432))

AWS_ACCESS_KEY_ID = os.getenv("AWS_ACCESS_KEY_ID")
AWS_SECRET_ACCESS_KEY = os.getenv("AWS_SECRET_ACCESS_KEY")
AWS_S3_BUCKET_NAME = os.getenv("AWS_S3_BUCKET_NAME")
AWS_REGION = os.getenv("AWS_REGION", "us-east-1")


app = Flask(__name__)


app.config['SECRET_KEY'] = os.getenv('SECRET_KEY', 'your-secret-key-change-this-in-production')
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = None


os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)


# Database connection function
def get_db_connection():
    """Create and return a PostgreSQL database connection for snt_form"""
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


# Database connection function for NHIT database
def get_nhit_db_connection():
    """Create and return a PostgreSQL database connection for nhit database"""
    try:
        conn = psycopg2.connect(
            host=NHIT_DB_HOST,
            port=NHIT_DB_PORT,
            database=NHIT_DB_NAME,
            user=NHIT_DB_USER,
            password=NHIT_DB_PASSWORD
        )
        return conn
    except psycopg2.Error as e:
        print(f"Error connecting to NHIT database: {e}")
        return None

# Initialize S3 client (with error handling)
s3_client = None

# Load entity names from Excel BEFORE creating models
VALID_ENTITIES = []
ENTITY_DISPLAY_NAMES = {}


# Function to create `email_data` table and insert plaza names + one email ID
def create_email_data_table():
    conn = get_db_connection()
    if not conn:
        return False

    try:
        cursor = conn.cursor()

        # Step 1: Create the table (if not exists)
        create_table_query = """
            CREATE TABLE IF NOT EXISTS email_data (
                id SERIAL PRIMARY KEY,
                plaza_name VARCHAR(100) NOT NULL,
                email_id VARCHAR(120) NOT NULL
            )
        """
        cursor.execute(create_table_query)

        # Step 2: Load plaza names from Excel (NO HEADER)
        df = pd.read_excel('Book1.xlsx', header=None)  # header=None is the key change
        plaza_names = df.iloc[:, 0].dropna().astype(str).tolist()

        # Step 3: Insert rows (all with same email for now)
        email_id = "divyeshparmar0909@gmail.com"
        insert_query = """
            INSERT INTO email_data (plaza_name, email_id)
            VALUES (%s, %s)
        """

        for plaza_name in plaza_names:
            cursor.execute(insert_query, (plaza_name, email_id))

        conn.commit()
        cursor.close()
        conn.close()
        print(f"Successfully inserted {len(plaza_names)} rows into email_data table.")
        return True

    except psycopg2.Error as e:
        print(f"Error: {e}")
        conn.rollback()
        conn.close()
        return False
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        if conn:
            conn.close()
        return False

# Usage:
# create_email_data_table()


# Function to create a single table for all submissions
def create_submissions_table():
    """Create a single PostgreSQL table for all form submissions"""
    conn = get_db_connection()
    if not conn:
        return False
    
    try:
        cursor = conn.cursor()
        
        # Create single table for all submissions with entity_name column
        create_table_query = """
            CREATE TABLE IF NOT EXISTS submissions (
                id SERIAL PRIMARY KEY,
                entity_name VARCHAR(100) NOT NULL,
                name VARCHAR(100) NOT NULL,
                email VARCHAR(120) NOT NULL,
                date DATE NOT NULL,
                shift VARCHAR(20) NOT NULL,
                vrn_file_url VARCHAR(500),
                etc_file_url VARCHAR(500),
                timestamp TIMESTAMP,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """
        
        cursor.execute(create_table_query)
        
        # Add timestamp column if it doesn't exist (for existing tables)
        try:
            cursor.execute("""
                ALTER TABLE submissions 
                ADD COLUMN IF NOT EXISTS timestamp TIMESTAMP
            """)
        except psycopg2.Error:
            # Column might already exist, ignore error
            pass
        
        conn.commit()
        cursor.close()
        conn.close()
        return True
    except psycopg2.Error as e:
        print(f"Error creating submissions table: {e}")
        conn.rollback()
        conn.close()
        return False


def initialize_app():
    """Initialize S3 client and load entities from Excel"""
    global s3_client, VALID_ENTITIES, ENTITY_DISPLAY_NAMES
    global AWS_ACCESS_KEY_ID, AWS_SECRET_ACCESS_KEY, AWS_S3_BUCKET_NAME, AWS_REGION

    # Re-read from environment at init time (needed for Docker --env-file / runtime env)
    AWS_ACCESS_KEY_ID = os.getenv("AWS_ACCESS_KEY_ID")
    AWS_SECRET_ACCESS_KEY = os.getenv("AWS_SECRET_ACCESS_KEY")
    AWS_S3_BUCKET_NAME = os.getenv("AWS_S3_BUCKET_NAME")
    AWS_REGION = os.getenv("AWS_REGION", "us-east-1")

    # Initialize S3 client
    try:
        if AWS_ACCESS_KEY_ID and AWS_SECRET_ACCESS_KEY and AWS_S3_BUCKET_NAME:
            s3_client = boto3.client(
                's3',
                aws_access_key_id=AWS_ACCESS_KEY_ID,
                aws_secret_access_key=AWS_SECRET_ACCESS_KEY,
                region_name=AWS_REGION
            )
            print("S3 client initialized successfully")
        else:
            missing = [
                name for name, val in [
                    ("AWS_ACCESS_KEY_ID", AWS_ACCESS_KEY_ID),
                    ("AWS_SECRET_ACCESS_KEY", AWS_SECRET_ACCESS_KEY),
                    ("AWS_S3_BUCKET_NAME", AWS_S3_BUCKET_NAME),
                ] if not val
            ]
            print(f"Warning: AWS credentials not configured (missing: {', '.join(missing)}). S3 uploads will fail.")
    except Exception as e:
        print(f"Warning: Could not initialize S3 client: {e}")

    # Load entity names from Excel
    try:
        # Read Excel file - no header, data starts from first row
        df = pd.read_excel('Book1.xlsx', header=None)
        # Get the first column (index 0) which contains entity names
        # Filter out NaN/empty values and get only valid entity names
        valid_df = df[0].dropna()  # Remove NaN values
        valid_df = valid_df[valid_df.astype(str).str.strip() != '']  # Remove empty strings
        
        # Create entity slugs and display names
        VALID_ENTITIES = valid_df.astype(str).str.lower().str.replace(' ', '_').tolist()
        ENTITY_DISPLAY_NAMES = dict(zip(
            valid_df.astype(str).str.lower().str.replace(' ', '_'),
            valid_df.astype(str)
        ))
        print(f"Loaded {len(VALID_ENTITIES)} entities from Excel")
    except FileNotFoundError:
        print("Error: Book1.xlsx file not found!")
    except Exception as e:
        print(f"Error loading Excel file: {e}")

    # Database tables will be created on-demand when needed


if os.environ.get('WERKZEUG_RUN_MAIN') == 'true':
    initialize_app()


# Function to upload file to S3
def upload_file_to_s3(file, entity_name, file_type, shift):
    try:
        # Generate secure filename with timestamp
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        original_filename = secure_filename(file.filename)
        filename = f"{timestamp}_{original_filename}"
        
        # Construct S3 key (path)
        s3_key = f"{entity_name}/{file_type}/{shift}/{filename}"
        
        # Upload file to S3
        if not s3_client:
            raise Exception("S3 client not initialized. Check AWS credentials.")
        
        s3_client.upload_fileobj(
            file,
            AWS_S3_BUCKET_NAME,
            s3_key,
            ExtraArgs={
                'ContentType': file.content_type,
                'ContentDisposition': 'inline'  # For viewing in browser
            }
        )
        
        # Generate S3 URL
        s3_url = f"https://{AWS_S3_BUCKET_NAME}.s3.{AWS_REGION}.amazonaws.com/{s3_key}"
        
        return s3_url
        
    except NoCredentialsError:
        print("AWS credentials not available")
        return None
    except ClientError as e:
        print(f"Error uploading to S3: {e}")
        return None
    except Exception as e:
        print(f"Unexpected error: {e}")
        return None


# Function to upload NHIT Vehicle file to S3
def upload_nhit_vehicle_file_to_s3(file):
    try:
        # Get original filename and preserve it
        original_filename = secure_filename(file.filename)
        
        # Extract filename and extension
        name, ext = os.path.splitext(original_filename)
        
        # Generate timestamp
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        
        # Create filename with timestamp appended: originalname_YYYYMMDD_HHMMSS.ext
        filename = f"{name}_{timestamp}{ext}"
        
        # Case-by-case keyword to S3 path mapping
        keyword_path_mapping = {
            "permit": "NHIT_Permit_Data/input/",
            "ihmcl": "NHIT_IHMCL/input/",
            "rerun": "NHIT_RE_RUN/input/",
        }
        
        # Default S3 key path
        default_path = "NHIT_Vehicles/input/"
        
        # Check filename against each keyword (case-insensitive)
        s3_path = default_path
        filename_lower = original_filename.lower()
        
        for keyword, path in keyword_path_mapping.items():
            if keyword.lower() in filename_lower:
                s3_path = path
                break  # Use first matching keyword
        
        # Construct S3 key (path) with determined path
        s3_key = f"{s3_path}{filename}"
        
        # Upload file to S3
        if not s3_client:
            raise Exception("S3 client not initialized. Check AWS credentials.")
        
        s3_client.upload_fileobj(
            file,
            AWS_S3_BUCKET_NAME,
            s3_key,
            ExtraArgs={
                'ContentType': file.content_type,
                'ContentDisposition': 'inline'  # For viewing in browser
            }
        )
        
        # Generate S3 URL
        s3_url = f"https://{AWS_S3_BUCKET_NAME}.s3.{AWS_REGION}.amazonaws.com/{s3_key}"
        
        return s3_url
        
    except NoCredentialsError:
        print("AWS credentials not available")
        return None
    except ClientError as e:
        print(f"Error uploading to S3: {e}")
        return None
    except Exception as e:
        print(f"Unexpected error: {e}")
        return None


# Function to create NHIT_Vehicles table
def create_nhit_vehicles_table():
    """Create NHIT_Vehicles table for storing vehicle processing data in nhit database"""
    conn = get_nhit_db_connection()
    if not conn:
        return False
    
    try:
        cursor = conn.cursor()
        
        create_table_query = """
            CREATE TABLE IF NOT EXISTS NHIT_Vehicles (
                id SERIAL PRIMARY KEY,
                timestamp_ist TIMESTAMP NOT NULL,
                input_file_s3_url VARCHAR(500) NOT NULL,
                output_file_s3_url VARCHAR(500)
            )
        """
        
        cursor.execute(create_table_query)
        
        # Drop created_at column if it exists (migration for existing tables)
        try:
            cursor.execute("""
                ALTER TABLE NHIT_Vehicles 
                DROP COLUMN IF EXISTS created_at
            """)
        except psycopg2.Error:
            # Column might not exist, which is fine
            pass
        
        conn.commit()
        cursor.close()
        conn.close()
        return True
    except psycopg2.Error as e:
        print(f"Error creating NHIT_Vehicles table: {e}")
        conn.rollback()
        conn.close()
        return False




# WTForms Form Class
class SubmissionForm(FlaskForm):
    name = StringField('Name', validators=[DataRequired()])
    email = EmailField('Email ID', validators=[DataRequired(), Email()])
    date = DateField('Date', default=datetime.today, validators=[DataRequired()])
    
    shift = RadioField(
        'Shift',
        choices=[
            ('12_8', '12AM to 8AM'),
            ('8_4', '8AM to 4PM'),
            ('4_12', '4PM to 12AM')
        ],
        validators=[DataRequired()]
    )
    
    vrn_file = FileField(
        'VRN File',
        validators=[FileAllowed(['xlsx', 'csv'], 'Only .xlsx and .csv files are allowed')]
    )
    etc_file = FileField(
        'ETC File',
        validators=[FileAllowed(['xlsx', 'csv'], 'Only .xlsx and .csv files are allowed')]
    )
    submit = SubmitField('Submit')


# WTForms Form Class for NHIT Vehicle Processing
class NHITVehicleForm(FlaskForm):
    vehicle_file = FileField(
        'Vehicle File',
        validators=[DataRequired(), FileAllowed(['xlsx', 'csv'], 'Only .xlsx and .csv files are allowed')]
    )
    submit = SubmitField('Upload and Process')


PLACEHOLDER_NAME_VALUES = {
    "enter your full name",
}

PLACEHOLDER_EMAIL_VALUES = {
    "your.email@example.com",
}


def is_placeholder_submission(name_value, email_value):
    """Reject known sample placeholder values posted as actual form data."""
    normalized_name = (name_value or "").strip().lower()
    normalized_email = (email_value or "").strip().lower()
    return (
        normalized_name in PLACEHOLDER_NAME_VALUES
        or normalized_email in PLACEHOLDER_EMAIL_VALUES
    )


def extract_datetime_from_link(file_link):
    if not file_link:
        return None, None
    
    try:
        # Extract timestamp (8 digits + underscore + 6 digits)
        match = re.search(r'/([0-9]{8}_[0-9]{6})_', file_link)
        if match:
            timestamp_str = match.group(1)
            # Parse: YYYYMMDD_HHMMSS
            dt = datetime.strptime(timestamp_str, '%Y%m%d_%H%M%S')
            formatted_date = dt.strftime('%Y-%m-%d')
            formatted_time = dt.strftime('%H:%M:%S')
            return formatted_date, formatted_time
    except Exception as e:
        print(f"Error extracting datetime from link: {e}")
    
    return None, None
# reminder_sceduler = start_reminder_scheduler()

@app.route('/assets/<path:filename>')
def assets(filename):
    """Serve static files from assets folder"""
    return send_from_directory('assets', filename)


@app.route('/')
def index():
    """Landing page showing all entities"""
    return render_template('index.html', entities=ENTITY_DISPLAY_NAMES)


@app.route('/dashboard')
def dashboard():
    # Get the date offset from query parameter (default is 0 for today)
    # Positive offset means going to PAST dates
    offset = int(request.args.get('offset', 0))
    
    # Calculate the three dates to display (going backwards in time)
    base_date = datetime.now().date() - timedelta(days=offset)
    dates = [
        base_date - timedelta(days=2),
        base_date - timedelta(days=1),
        base_date
    ]
    
    conn = get_db_connection()
    if not conn:
        return "Database connection failed", 500
    
    try:
        cursor = conn.cursor(cursor_factory=RealDictCursor)
        
        # Get all entity names from email_data table
        cursor.execute("SELECT DISTINCT plaza_name FROM email_data ORDER BY plaza_name")
        entities = [row['plaza_name'] for row in cursor.fetchall()]
        
        
        # Get all submissions for the three dates
        cursor.execute("""
            SELECT entity_name, date, shift, vrn_file_url, etc_file_url
            FROM submissions
            WHERE date IN %s
        """, (tuple(dates),))
        
        submissions = cursor.fetchall()
        
        # Build submission lookup dictionary
        submission_dict = {}
        for sub in submissions:
            entity = sub['entity_name']
            date = sub['date']
            shift = sub['shift']
            
            submission_dict[(entity, date, shift, 'VRN')] = bool(sub['vrn_file_url'])
            submission_dict[(entity, date, shift, 'ETC')] = bool(sub['etc_file_url'])
        
        cursor.close()
        conn.close()
        
        # Define shifts with display names
        shifts = [
            {'code': '12_8', 'display': '12 AM - 8 AM'},
            {'code': '8_4', 'display': '8 AM - 4 PM'},
            {'code': '4_12', 'display': '4 PM - 12 AM'}
        ]
        
        file_types = ['VRN', 'ETC']

        
        
        return render_template(
            'dashboard.html',
            entities=entities,
            dates=dates,
            shifts=shifts,
            file_types=file_types,
            submission_dict=submission_dict,
            offset=offset,
            has_data=len(submissions) > 0
        )
        
    except psycopg2.Error as e:
        print(f"Error querying database: {e}")
        return "Database query failed", 500


@app.route('/output')
def output_dashboard():
    # Get the date offset from query parameter (default is 0 for today)
    offset = int(request.args.get('offset', 0))
    
    # Calculate the three dates to display (going backwards in time)
    base_date = datetime.now().date() - timedelta(days=offset)
    dates = [
        base_date - timedelta(days=2),
        base_date - timedelta(days=1),
        base_date
    ]
    
    conn = get_db_connection()
    if not conn:
        return "Database connection failed", 500
    
    try:
        cursor = conn.cursor(cursor_factory=RealDictCursor)
        
        # Get all entity names
        cursor.execute("SELECT DISTINCT plaza_name FROM email_data ORDER BY plaza_name")
        entities = [row['plaza_name'].lower() for row in cursor.fetchall()]
        
        # Get all submissions for the three dates with file_link column
        cursor.execute("""
            SELECT entity_name, date, shift, file_link
            FROM submissions
            WHERE date IN %s
              AND email_sent = 1
            ORDER BY date DESC, shift DESC
        """, (tuple(dates),))

        
        submissions = cursor.fetchall()
        
        # Build submission lookup dictionary with file link data
        submission_dict = {}
        for sub in submissions:
            entity = sub['entity_name']
            date = sub['date']
            shift = sub['shift']
            file_link = sub['file_link']
            
            # Extract date and time from link
            if file_link:
                extracted_date, extracted_time = extract_datetime_from_link(file_link)
                submission_dict[(entity, date, shift)] = {
                    'has_link': True,
                    'file_link': file_link,
                    'extracted_date': extracted_date,
                    'extracted_time': extracted_time
                }
            else:
                submission_dict[(entity, date, shift)] = {
                    'has_link': False,
                    'file_link': None,
                    'extracted_date': None,
                    'extracted_time': None
                }
        
        cursor.close()
        conn.close()
        
        # Define shifts with display names
        shifts = [
            {'code': '12_8', 'display': '12 AM - 8 AM'},
            {'code': '8_4', 'display': '8 AM - 4 PM'},
            {'code': '4_12', 'display': '4 PM - 12 AM'}
        ]
        
        return render_template(
            'output_dashboard.html',
            entities=entities,
            dates=dates,
            shifts=shifts,
            submission_dict=submission_dict,
            offset=offset,
            has_data=len(submissions) > 0
        )
    
    except psycopg2.Error as e:
        print(f"Error querying database: {e}")
        conn.close()
        return "Database query failed", 500


# Dynamic Routes for each entity
@app.route('/<entity_name>', methods=['GET', 'POST'])
def entity_form(entity_name):
    # Validate entity name
    entity_slug = entity_name.lower()
    if entity_slug not in VALID_ENTITIES:
        return render_template("404.html"), 404
    
    # Get the display name
    display_name = ENTITY_DISPLAY_NAMES[entity_slug]
    
    form = SubmissionForm()
    
    if form.validate_on_submit():
        if is_placeholder_submission(form.name.data, form.email.data):
            flash('Invalid form submission. Please enter your actual name and email address.', 'error')
            return redirect(url_for('entity_form', entity_name=entity_name))

        # Get entity name from form data (sent from frontend) or use URL parameter as fallback
        form_entity_name = request.form.get('entity_name', '').lower()
        if form_entity_name and form_entity_name in VALID_ENTITIES:
            entity_slug = form_entity_name
        else:
            # Fallback to URL parameter if form data not available
            entity_slug = entity_name.lower()
        
        # Get shift value
        shift = form.shift.data
        
        # Upload VRN file to S3
        vrn_file_url = None
        if form.vrn_file.data:
            vrn_file_url = upload_file_to_s3(
                form.vrn_file.data,
                entity_slug,
                'VRN',
                shift
            )
            if not vrn_file_url:
                flash('Error uploading VRN file to S3', 'error')
                return redirect(url_for('entity_form', entity_name=entity_name))
        
        # Upload ETC file to S3
        etc_file_url = None
        if form.etc_file.data:
            etc_file_url = upload_file_to_s3(
                form.etc_file.data,
                entity_slug,
                'ETC',
                shift
            )
            if not etc_file_url:
                flash('Error uploading ETC file to S3', 'error')
                return redirect(url_for('entity_form', entity_name=entity_name))
        
        # Save to single submissions table with entity_name
        # Create table if it doesn't exist
        # create_submissions_table()
        
        conn = get_db_connection()
        if not conn:
            flash('Error connecting to database', 'error')
            return redirect(url_for('entity_form', entity_name=entity_name))
        
        try:
            cursor = conn.cursor()
            
            # Get current timestamp in IST and convert to naive datetime for PostgreSQL TIMESTAMP column
            # PostgreSQL TIMESTAMP stores time as-is, so we need to preserve IST time values
            ist_timezone = ZoneInfo("Asia/Kolkata")
            current_time_ist = datetime.now(ist_timezone)
            # Create naive datetime with IST time values (psycopg2 will store these values directly)
            current_time_naive = datetime(
                current_time_ist.year,
                current_time_ist.month,
                current_time_ist.day,
                current_time_ist.hour,
                current_time_ist.minute,
                current_time_ist.second,
                current_time_ist.microsecond
            )
            
            insert_query = """
                INSERT INTO submissions (entity_name, name, email, date, shift, vrn_file_url, etc_file_url, timestamp, created_at)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
            """
            
            cursor.execute(insert_query, (
                entity_slug,
                form.name.data,
                form.email.data,
                form.date.data,
                form.shift.data,
                vrn_file_url,
                etc_file_url,
                current_time_naive,
                current_time_naive
            ))
            
            conn.commit()
            cursor.close()
            conn.close()
            
            flash(f'Form submitted successfully for {display_name}! Files uploaded to S3.', 'success')
            return redirect(url_for('entity_form', entity_name=entity_name))
        except psycopg2.Error as e:
            conn.rollback()
            conn.close()
            flash(f'Error saving submission: {e}', 'error')
            return redirect(url_for('entity_form', entity_name=entity_name))
    
    return render_template('form.html', form=form, entity_name=display_name, entity_slug=entity_slug)

@app.route('/<entity_name>/submissions')
def entity_submissions(entity_name):
    """View submissions for a specific entity"""
    entity_slug = entity_name.lower()
    if entity_slug not in VALID_ENTITIES:
        return render_template("404.html"), 404
    
    display_name = ENTITY_DISPLAY_NAMES[entity_slug]
    
    conn = get_db_connection()
    if not conn:
        flash('Error connecting to database', 'error')
        return redirect(url_for('index'))
    
    try:
        cursor = conn.cursor(cursor_factory=RealDictCursor)
        
        select_query = """
            SELECT * FROM submissions
            WHERE entity_name = %s
            ORDER BY created_at DESC
        """
        
        cursor.execute(select_query, (entity_slug,))
        all_submissions = cursor.fetchall()
        
        # Convert RealDictRow objects to regular dicts for template compatibility
        submissions = [dict(row) for row in all_submissions]
        
        cursor.close()
        conn.close()
        
        return render_template('submissions.html', 
                             submissions=submissions, 
                             entity_name=display_name)
    except psycopg2.Error as e:
        conn.close()
        flash(f'Error fetching submissions: {e}', 'error')
        return redirect(url_for('index'))






#For us
@app.route('/nhit_vehicle_process', methods=['GET', 'POST'])
def nhit_vehicle_process():
    form = NHITVehicleForm()
    
    if form.validate_on_submit():
        # Create table if it doesn't exist
        # create_nhit_vehicles_table()
        
        # Upload file to S3
        input_file_url = upload_nhit_vehicle_file_to_s3(form.vehicle_file.data)
        
        if not input_file_url:
            flash('Error uploading file to S3. Please check AWS credentials.', 'error')
            return render_template('nhit_vehicle_form.html', form=form)
        
        # Get current timestamp in IST and convert to naive datetime for PostgreSQL TIMESTAMP column
        ist_timezone = ZoneInfo("Asia/Kolkata")
        current_time_ist = datetime.now(ist_timezone)
        # Create naive datetime with IST time values (psycopg2 will store these values directly)
        timestamp_ist_naive = datetime(
            current_time_ist.year,
            current_time_ist.month,
            current_time_ist.day,
            current_time_ist.hour,
            current_time_ist.minute,
            current_time_ist.second,
            current_time_ist.microsecond
        )
        
        # Save to NHIT database
        conn = get_nhit_db_connection()
        if not conn:
            flash('Error connecting to NHIT database', 'error')
            return render_template('nhit_vehicle_form.html', form=form)
        
        try:
            cursor = conn.cursor()
            
            insert_query = """
                INSERT INTO NHIT_Vehicles (timestamp_ist, input_file_s3_url, output_file_s3_url)
                VALUES (%s, %s, %s)
            """
            
            cursor.execute(insert_query, (
                timestamp_ist_naive,
                input_file_url,
                None  # output_file_s3_url will be set later
            ))
            
            conn.commit()
            cursor.close()
            conn.close()
            
            flash('File uploaded successfully! Processing will begin shortly.', 'success')
            return redirect(url_for('nhit_vehicle_process'))
        except psycopg2.Error as e:
            conn.rollback()
            conn.close()
            flash(f'Error saving to NHIT database: {e}', 'error')
            return render_template('nhit_vehicle_form.html', form=form)
    
    return render_template('nhit_vehicle_form.html', form=form)




if __name__ == '__main__':
    # If running directly (not via reloader), initialize now
    # Otherwise, initialization happens in the reloader child process above
    if os.environ.get('WERKZEUG_RUN_MAIN') != 'true':
        initialize_app()
    
    # start_reminder_scheduler()

    # start_background_task()

    create_dashboard_routes(app)
    
    print("\n" + "="*50)
    print("Starting Flask application...")
    print("="*50)
    print(f"Entities loaded: {len(VALID_ENTITIES)}")
    print(f"Database: {DB_HOST}:{DB_PORT}/{DB_NAME}")
    print(f"S3 Client: {' Initialized' if s3_client else ' Not initialized'}")
    print("="*50 + "\n")

    
    try:
        app.run(host="0.0.0.0", port=5000, debug=False)
    except Exception as e:
        print(f"Error starting Flask app: {e}")
        raise
