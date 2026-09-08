import psycopg2
import logging
import os
import boto3
from urllib.parse import urlparse
from botocore.exceptions import ClientError, NoCredentialsError

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

def export_rds_table_postgres_single_file(
    host,
    user,
    password,
    database,
    table_name,
    output_dir="./exports",
    output_filename=None
   ):
    """
    Export entire RDS PostgreSQL table to a single CSV file using COPY command
    
    Args:
        host: RDS endpoint
        user: Database username
        password: Database password
        database: Database name
        table_name: Table to export
        output_dir: Directory to save CSV file
        output_filename: Output filename (default: table_name.csv)
    """
    
    try:
        # Create output directory if it doesn't exist
        os.makedirs(output_dir, exist_ok=True)
        logger.info(f"Output directory: {os.path.abspath(output_dir)}")
        
        # Set default filename
        if output_filename is None:
            output_filename = f"{table_name}.csv"
        
        output_file = os.path.join(output_dir, output_filename)
        
        # Connect to RDS
        conn = psycopg2.connect(
            host=host,
            user=user,
            password=password,
            database=database,
            port=5432
        )
        
        cur = conn.cursor()
        
        # Get total row count
        cur.execute(f"SELECT COUNT(*) FROM {table_name}")
        total_rows = cur.fetchone()[0]
        
        logger.info(f"Total rows to export: {total_rows:,}")
        
        # Export entire table to CSV
        sql = f"""
        COPY {table_name} TO STDOUT WITH (
            FORMAT CSV,
            HEADER TRUE,
            DELIMITER ',',
            FORCE_QUOTE *
        )
        """
        
        logger.info(f"Starting export to {output_file}...")
        
        with open(output_file, 'w') as f:
            cur.copy_expert(sql, f)
        
        # Get file size
        file_size_mb = os.path.getsize(output_file) / (1024 * 1024)
        file_size_gb = file_size_mb / 1024
        
        logger.info(f"Export completed successfully!")
        logger.info(f"Output file: {output_file}")
        logger.info(f"Total rows exported: {total_rows:,}")
        logger.info(f"File size: {file_size_gb:.2f} GB ({file_size_mb:.2f} MB)")
        
        cur.close()
        conn.close()
        
    except Exception as e:
        logger.error(f"Error exporting table: {str(e)}")
        raise


def delete_file_from_s3(s3_url, aws_access_key_id=None, aws_secret_access_key=None, region_name="us-east-1"):
    """
    Delete a file from S3 bucket using the S3 URL
    
    Args:
        s3_url: Full S3 URL (e.g., https://snt-nhit-data.s3.us-east-1.amazonaws.com/NHIT_Vehicles/file.xlsx)
        aws_access_key_id: AWS Access Key ID (optional, will use environment variables if not provided)
        aws_secret_access_key: AWS Secret Access Key (optional, will use environment variables if not provided)
        region_name: AWS region (default: us-east-1)
    
    Returns:
        bool: True if deletion successful, False otherwise
    """
    bucket_name = None
    s3_key = None
    
    try:
        # Parse the S3 URL to extract bucket name and key
        parsed_url = urlparse(s3_url)
        
        # Extract bucket name from hostname (format: bucket-name.s3.region.amazonaws.com)
        hostname = parsed_url.hostname
        if not hostname:
            logger.error(f"Invalid S3 URL: {s3_url}")
            return False
        
        # Extract bucket name (everything before .s3.)
        if '.s3.' in hostname:
            bucket_name = hostname.split('.s3.')[0]
        else:
            logger.error(f"Could not extract bucket name from URL: {s3_url}")
            return False
        
        # Extract S3 key (path after bucket name)
        # Remove leading slash if present
        s3_key = parsed_url.path.lstrip('/')
        
        if not s3_key:
            logger.error(f"Could not extract S3 key from URL: {s3_url}")
            return False
        
        logger.info(f"Attempting to delete: s3://{bucket_name}/{s3_key}")
        
        # Initialize S3 client
        if aws_access_key_id and aws_secret_access_key:
            s3_client = boto3.client(
                's3',
                aws_access_key_id=aws_access_key_id,
                aws_secret_access_key=aws_secret_access_key,
                region_name=region_name
            )
        else:
            # Try to use default credentials (environment variables or IAM role)
            s3_client = boto3.client('s3', region_name=region_name)
        
        # Delete the file
        s3_client.delete_object(Bucket=bucket_name, Key=s3_key)
        
        logger.info(f"Successfully deleted file: s3://{bucket_name}/{s3_key}")
        return True
        
    except NoCredentialsError:
        logger.error("AWS credentials not found. Please provide credentials or configure AWS CLI.")
        return False
    except ClientError as e:
        error_code = e.response.get('Error', {}).get('Code', 'Unknown')
        if error_code == 'NoSuchKey':
            logger.warning(f"File does not exist in S3: s3://{bucket_name}/{s3_key}" if bucket_name and s3_key else f"File does not exist in S3: {s3_url}")
        else:
            logger.error(f"Error deleting file from S3: {e}")
        return False
    except Exception as e:
        logger.error(f"Unexpected error while deleting file from S3: {e}")
        return False


# Usage
# export_rds_table_postgres_single_file(
#     host=os.getenv("NHIT_DB_HOST"),
#     user=os.getenv("NHIT_DB_USER"),
#     password=os.getenv("NHIT_DB_PASSWORD"),
#     database=os.getenv("NHIT_DB_NAME"),
#     table_name="checkpostmaster",
#     output_dir="./exports",
#     output_filename="checkpostmaster_full_export.csv"
# )

def drop_column(
    host,
    user,
    password,
    database,
    table_name="submissions",
    column_name="settlement_amt"
    ):
    """
    Drop a column from a table
    
    Args:
        host: RDS endpoint
        user: Database username
        password: Database password
        database: Database name
        table_name: Table name (default: submissions)
        column_name: Column name to drop
    
    Returns:
        bool: True if successful, False otherwise
    """
    conn = None
    try:
        # Connect to RDS
        conn = psycopg2.connect(
            host=host,
            user=user,
            password=password,
            database=database,
            port=5432
        )
        
        cur = conn.cursor()
        
        # Check if column exists
        check_column_query = """
            SELECT column_name 
            FROM information_schema.columns 
            WHERE table_schema = 'public' 
            AND table_name = %s 
            AND column_name = %s
        """
        cur.execute(check_column_query, (table_name, column_name))
        column_exists = cur.fetchone()
        
        if not column_exists:
            logger.warning(f"Column '{column_name}' does not exist in table '{table_name}'")
            cur.close()
            conn.close()
            return False
        
        # Drop the column
        alter_query = f"""
            ALTER TABLE public.{table_name}
            DROP COLUMN IF EXISTS {column_name}
        """
        
        logger.info(f"Dropping column '{column_name}' from table '{table_name}'...")
        cur.execute(alter_query)
        conn.commit()
        
        logger.info(f"✓ Column '{column_name}' dropped successfully from '{table_name}' table")
        
        cur.close()
        conn.close()
        return True
        
    except psycopg2.Error as e:
        logger.error(f"Error dropping column: {e}")
        if conn:
            conn.rollback()
            conn.close()
        return False
    except Exception as e:
        logger.error(f"Unexpected error: {e}")
        if conn:
            conn.close()
        return False


def add_column(
    host,
    user,
    password,
    database,
    table_name="submissions",
    column_name="violation_amt",
    column_type="NUMERIC"
   ):
    """
    Add a new column to a table
    
    Args:
        host: RDS endpoint
        user: Database username
        password: Database password
        database: Database name
        table_name: Table name (default: submissions)
        column_name: Column name to add (default: violation_amt)
        column_type: Data type for the column (default: NUMERIC)
    
    Returns:
        bool: True if successful, False otherwise
    """
    conn = None
    try:
        # Connect to RDS
        conn = psycopg2.connect(
            host=host,
            user=user,
            password=password,
            database=database,
            port=5432
        )
        
        cur = conn.cursor()
        
        # Check if column already exists
        check_column_query = """
            SELECT column_name 
            FROM information_schema.columns 
            WHERE table_schema = 'public' 
            AND table_name = %s 
            AND column_name = %s
        """
        cur.execute(check_column_query, (table_name, column_name))
        column_exists = cur.fetchone()
        
        if column_exists:
            logger.warning(f"Column '{column_name}' already exists in table '{table_name}'")
            cur.close()
            conn.close()
            return False
        
        # Add the column
        alter_query = f"""
            ALTER TABLE public.{table_name}
            ADD COLUMN {column_name} {column_type} NULL
        """
        
        logger.info(f"Adding column '{column_name}' to table '{table_name}'...")
        cur.execute(alter_query)
        conn.commit()
        
        logger.info(f"✓ Column '{column_name}' added successfully to '{table_name}' table")
        
        cur.close()
        conn.close()
        return True
        
    except psycopg2.Error as e:
        logger.error(f"Error adding column: {e}")
        if conn:
            conn.rollback()
            conn.close()
        return False
    except Exception as e:
        logger.error(f"Unexpected error: {e}")
        if conn:
            conn.close()
        return False


# Usage - Remove settlement_amt column and add violation_amt column to submissions table
# Credentials are loaded from .env
import os
from dotenv import load_dotenv

load_dotenv()

_DB_HOST = os.getenv("DB_HOST")
_DB_USER = os.getenv("DB_USER")
_DB_PASSWORD = os.getenv("DB_PASSWORD")
_DB_NAME = os.getenv("DB_NAME")

# Step 1: Drop settlement_amt column
drop_column(
    host=_DB_HOST,
    user=_DB_USER,
    password=_DB_PASSWORD,
    database=_DB_NAME,
    table_name="submissions",
    column_name="settlement_amt"
)

# Step 2: Add violation_amt column
add_column(
    host=_DB_HOST,
    user=_DB_USER,
    password=_DB_PASSWORD,
    database=_DB_NAME,
    table_name="submissions",
    column_name="violation_amt",
    column_type="NUMERIC"
)

# Example usage for delete_file_from_s3:
# delete_file_from_s3(
#     s3_url="https://snt-nhit-data.s3.us-east-1.amazonaws.com/NHIT_Vehicles/input/vrn_file_20251217_100530.xlsx",
#     aws_access_key_id=os.getenv("AWS_ACCESS_KEY_ID"),
#     aws_secret_access_key=os.getenv("AWS_SECRET_ACCESS_KEY")
# )
