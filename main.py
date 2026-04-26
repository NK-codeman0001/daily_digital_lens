
import sys
import subprocess

def install_if_missing(pkgs):
    import importlib
    for pip_name, import_name in pkgs:
        try:
            importlib.import_module(import_name)
        except ImportError:
            print(f"Installing {pip_name} ...")
            subprocess.check_call([sys.executable, '-m', 'pip', 'install', pip_name])

# (pip install name, import name)
REQUIRED_PACKAGES = [
    ("trino", "trino"),
    ("snowflake-connector-python", "snowflake.connector"),
    ("openpyxl", "openpyxl"),
    ("psycopg2-binary", "psycopg2"),  # safer than plain psycopg2
    ("pandas", "pandas"),
    ("numpy", "numpy"),
    ("pywin32", "win32com"),  # win32com comes from pywin32
    ("Pillow", "PIL"),
    ("google-api-python-client", "googleapiclient"),
    ("google-auth-oauthlib", "google_auth_oauthlib"),
    ("requests", "requests"),
    ("openai", "openai"),
    ("gspread", "gspread"),
    ("gspread_dataframe", "gspread_dataframe"),
    ("oauth2client", "oauth2client"),
    ("tabulate", "tabulate")  # ✅ Added tabulate here
]

install_if_missing(REQUIRED_PACKAGES)

# ---- Imports ----
import trino
import urllib.parse
import snowflake.connector
import os
import json
import openpyxl
import os.path
import pickle
import psycopg2
import pandas as pd
import smtplib
import tempfile
import time
import re
import requests
import openai
import numpy as np
import warnings
from pathlib import Path
from trino.dbapi import connect
from trino.auth import BasicAuthentication

# Google APIs
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request

# Excel and formatting
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Font, Border, Side, Alignment, NamedStyle, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.styles.numbers import NumberFormat
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.drawing.image import Image as XLImage

# Windows + Image
import win32com.client
from PIL import ImageGrab

# Email
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
from email.mime.base import MIMEBase
from email import encoders
from email.header import Header
from email.utils import formataddr

# Date and Time
from datetime import date, datetime, timedelta
from io import BytesIO

warnings.filterwarnings("ignore")

base_path = ""

import calendar


def get_env(name, default=None):
    """Read config from environment to avoid committing secrets."""
    return os.getenv(name, default)


class postgres_conn:
    def getConn4(self):
        try:
            # Database credentials are read from environment variables.
            connection = psycopg2.connect(user=get_env("PGSQL_USER_1", "YOUR_PGSQL_USER_1"),
                                          password=get_env("PGSQL_PASSWORD_1", "YOUR_PGSQL_PASSWORD_1"),
                                          host=get_env("PGSQL_HOST_1", "YOUR_PGSQL_HOST_1"),
                                          port=get_env("PGSQL_PORT_1", "5432"),
                                          database=get_env("PGSQL_DB_1", "postgres"))
            cursor = connection.cursor()
            print(connection.get_dsn_parameters(), "\n")
            return cursor, connection
        except (Exception, psycopg2.Error) as error:
            print("Error while connecting to PostgreSQL", error)
            return error, error
        
    def getConn(self):
        try:
            connection = psycopg2.connect(user=get_env("PGSQL_USER_2", "YOUR_PGSQL_USER_2"),
                                          password=get_env("PGSQL_PASSWORD_2", "YOUR_PGSQL_PASSWORD_2"),
                                          host=get_env("PGSQL_HOST_2", "YOUR_PGSQL_HOST_2"),
                                          port=get_env("PGSQL_PORT_2", "5432"),
                                          database=get_env("PGSQL_DB_2", "postgres"))

            cursor = connection.cursor()
            # Print PostgreSQL Connection properties
            print(connection.get_dsn_parameters(), "\n")

            # Print PostgreSQL version
            return cursor, connection

        except (Exception, psycopg2.Error) as error:
            print("Error while connecting to PostgreSQL", error)
            return error, error
        
    def getConn2(self):
        try:
            connection = psycopg2.connect(user=get_env("PGSQL_USER_3", "YOUR_PGSQL_USER_3"),
                                          password=get_env("PGSQL_PASSWORD_3", "YOUR_PGSQL_PASSWORD_3"),
                                          host=get_env("PGSQL_HOST_3", "YOUR_PGSQL_HOST_3"),
                                          port=get_env("PGSQL_PORT_3", "5432"),
                                          database=get_env("PGSQL_DB_3", "postgres"))

            cursor = connection.cursor()
            # Print PostgreSQL Connection properties
            print(connection.get_dsn_parameters(), "\n")

            # Print PostgreSQL version
            return cursor, connection

        except (Exception, psycopg2.Error) as error:
            print("Error while connecting to PostgreSQL", error)
            return error, error


    def close_connection(self, cursor, connection):
        # closing database connection.
        if(connection):
            cursor.close()
            connection.close()
            print("connection is closed")
            
    def getConn3(self):
        try:
            connection = psycopg2.connect(user=get_env("PGSQL_USER_4", "YOUR_PGSQL_USER_4"),
                                          password=get_env("PGSQL_PASSWORD_4", "YOUR_PGSQL_PASSWORD_4"),
                                          host=get_env("PGSQL_HOST_4", "YOUR_PGSQL_HOST_4"),
                                          port=get_env("PGSQL_PORT_4", "5432"),
                                          database=get_env("PGSQL_DB_4", "postgres"))

            cursor = connection.cursor()
            # Print PostgreSQL Connection properties
            print(connection.get_dsn_parameters(), "\n")

            # Print PostgreSQL version
            return cursor, connection

        except (Exception, psycopg2.Error) as error:
            print("Error while connecting to PostgreSQL", error)
            return error, error
    def getConnTrino(self):
        try:
            conn = trino.dbapi.connect(
                host=get_env("TRINO_HOST", "YOUR_TRINO_HOST"),
                port=int(get_env("TRINO_PORT", "443")),
                user=get_env("TRINO_USER", "YOUR_TRINO_USER"),
                auth=BasicAuthentication(get_env("TRINO_AUTH_USER", "YOUR_TRINO_AUTH_USER"), get_env("TRINO_AUTH_PASSWORD", "YOUR_TRINO_AUTH_PASSWORD")),
                http_scheme=get_env("TRINO_HTTP_SCHEME", "https"),
                catalog=get_env("TRINO_CATALOG", "icebergrest") # Change to the appropriate catalog (e.g., 'hive', 'memory', etc.)
#                 schema="iceberg"  # Change to the desired schema if applicable
            )
            cursor = conn.cursor()
            print("Trino connection established successfully.")
            return cursor, conn
        except Exception as e:
            print("Error while connecting to Trino:", e)
            return e, e
        
    def getSnowflakeConn(self):
        try:
            conn = snowflake.connector.connect(
                user=get_env("SNOWFLAKE_USER_1", "YOUR_SNOWFLAKE_USER_1"),
                password=get_env("SNOWFLAKE_PASSWORD_1", "YOUR_SNOWFLAKE_PASSWORD_1"),
                account=get_env("SNOWFLAKE_ACCOUNT_1", "YOUR_SNOWFLAKE_ACCOUNT_1"),
                warehouse=get_env("SNOWFLAKE_WAREHOUSE_1", "YOUR_SNOWFLAKE_WAREHOUSE_1"),
                database=get_env("SNOWFLAKE_DATABASE_1", "YOUR_SNOWFLAKE_DATABASE_1"),
                schema=get_env("SNOWFLAKE_SCHEMA_1", "PUBLIC"),
                role=get_env("SNOWFLAKE_ROLE_1", "YOUR_SNOWFLAKE_ROLE_1")
            )
            cursor = conn.cursor()
            print("Snowflake connection established successfully.")
            return cursor, conn
        except Exception as e:
            print("Error while connecting to Trino:", e)
            return e, e
    def getSnowflakeConn2(self):
        try:
            conn = snowflake.connector.connect(
                user=get_env("SNOWFLAKE_USER_2", "YOUR_SNOWFLAKE_USER_2"),
                password=get_env("SNOWFLAKE_PASSWORD_2", "YOUR_SNOWFLAKE_PASSWORD_2"),
                account=get_env("SNOWFLAKE_ACCOUNT_2", "YOUR_SNOWFLAKE_ACCOUNT_2"),
                warehouse=get_env("SNOWFLAKE_WAREHOUSE_2", "YOUR_SNOWFLAKE_WAREHOUSE_2"),
                database=get_env("SNOWFLAKE_DATABASE_2", "YOUR_SNOWFLAKE_DATABASE_2"),
                schema=get_env("SNOWFLAKE_SCHEMA_2", "VENDOR"),
                role=get_env("SNOWFLAKE_ROLE_2", "YOUR_SNOWFLAKE_ROLE_2")
            )
            cursor = conn.cursor()
            print("Snowflake connection established successfully.")
            return cursor, conn
        except Exception as e:
            print("Error while connecting to Trino:", e)
            return e, e
        
        
def fetch_production_data(query):
    """
    Tries to use getConn3 first, falls back to getConn if needed.
    Retries up to 3 times if an error occurs.
    """
    max_retries = 3
    for attempt in range(1, max_retries + 1):
        conn = None
        try:
            # Try getConn3() first
            try:
                conn = postgres_conn().getConn3()
                print("Connected to production using getConn3")
                df = pd.read_sql_query(query, conn[1])
                print(f"Retrieved {len(df)} rows of data")
                return df
            except Exception as e3:
                print(f"getConn3 failed: {str(e3)} — falling back to getConn()")
                conn = postgres_conn().getConn()
                print("Connected to production using getConn")
                df = pd.read_sql_query(query, conn[1])
                print(f"Retrieved {len(df)} rows of data")
                return df

        except Exception as e:
            print(f"Error occurred in fetch_production_data (attempt {attempt}): {str(e)}")
            if attempt < max_retries:
                print("Retrying...")
                time.sleep(2)
            else:
                print("All retries failed. Returning empty DataFrame.")
                global is_okay
                is_okay = False
                return pd.DataFrame()

        finally:
            if conn:
                try:
                    conn[0].close()
                    conn[1].close()
                    print("Production connection closed")
                except Exception as close_err:
                    print(f"Error closing connection: {str(close_err)}")

def fetch_trino_data(query):
    """
    Fetches data from Trino with proper error handling and connection management.
    Retries up to 3 times if an error occurs.
    """
    max_retries = 3
    for attempt in range(1, max_retries + 1):
        conn = None
        try:
            conn = postgres_conn().getConnTrino()
            print("Connected to Trino successfully")
            df = pd.read_sql_query(query, conn[1])
            print(f"Retrieved {len(df)} rows of data")
            return df
        except Exception as e:
            print(f"Error occurred in fetch_trino_data (attempt {attempt}): {str(e)}")
            if attempt < max_retries:
                print("Retrying...")
                time.sleep(2)
            else:
                print("All retries failed. Returning empty DataFrame.")
                global is_okay
                is_okay = False
                return pd.DataFrame()
        finally:
            if conn:
                conn[0].close()
                conn[1].close()
                print("Trino connection closed")





def fetch_snowflake_data(query):
    """
   
    Retries up to 3 times if an error occurs.
    """
    max_retries = 3
    for attempt in range(1, max_retries + 1):
        conn = None
        try:
            conn = postgres_conn().getSnowflakeConn2()
            print("Connected to Snowflake successfully")
            
            df = pd.read_sql_query(query, conn[1])
            print(f"Retrieved {len(df)} rows of data")
            return df
        except Exception as e:
            print(f"Error occurred in fetch_snow_data (attempt {attempt}): {str(e)}")
            if attempt < max_retries:
                print("Retrying...")
                time.sleep(2)
            else:
                print("All retries failed. Returning empty DataFrame.")
                global is_okay
                is_okay = False
                return pd.DataFrame()
        finally:
            if conn:
                conn[0].close()
                conn[1].close()
                print("Snowflake connection closed")
                
def load_excel(path):
    """Load an Excel file into a pandas DataFrame."""
    try:
        df = pd.read_excel(path)
        print(f"Loaded Excel file: {path} ({df.shape[0]} rows)")
        return df
    except Exception as e:
        global is_okay
        is_okay = False
        print(f"Failed to load Excel {path}: {e}")
        return pd.DataFrame()
    
def load_gsheet_csv(url):
    """Load a public Google Sheet as CSV into pandas DataFrame."""
    try:
        df = pd.read_csv(url)
        print(f"Loaded Google Sheet: {url} ({df.shape[0]} rows)")
        return df
    except Exception as e:
        global is_okay
        is_okay = False
        print(f"Failed to load Google Sheet {url}: {e}")
        return pd.DataFrame()

client_id = int(get_env("CLIENT_ID", "109"))
test = False
date_neg = 0
is_okay = True
UNIVERSAL_CC = [email.strip() for email in get_env("UNIVERSAL_CC_EMAILS", "ops@example.com").split(",") if email.strip()]
UNIVERSAL_PHONE = [number.strip() for number in get_env("UNIVERSAL_PHONE_NUMBERS", "").split(",") if number.strip()]

today_date = date.today() - timedelta(1+date_neg)
previous_7_date = today_date - timedelta(7)
def first_of_relevant_month(today):
    # If today.day > 7, use current month
    if today.day > 7:
        return today.replace(day=1)
    else:
        # Go to the last day of previous month, then set day=1
        prev_month = today.month - 1 or 12
        prev_year = today.year if today.month != 1 else today.year - 1
        return date(prev_year,prev_month,1)

start_d = first_of_relevant_month(today_date)
diff_days = (today_date - start_d).days + 1
three_day_ago = today_date - timedelta(3)
three_day_ago_date = three_day_ago.strftime('%Y-%m-%d')
start_date = start_d.strftime('%Y-%m-%d')
end_date = today_date.strftime('%Y-%m-%d')

# Local output path (override via BASE_PATH env var for each machine)
base_path = get_env("BASE_PATH", "./")

image_path = os.path.join(base_path, get_env("LOGO_FILE_NAME", "logo.png"))
DISC_SKU_GSHEET = get_env("DISC_SKU_GSHEET_ID", "YOUR_DISC_SKU_GSHEET_ID")
DISC_SKU_GID = get_env("DISC_SKU_GID", "YOUR_DISC_SKU_GID")
DISC_GSHEET_URL = f"https://docs.google.com/spreadsheets/d/{DISC_SKU_GSHEET}/export?gid={DISC_SKU_GID}&format=csv"


# OpenAI key should be provided through environment variables.
api_key = get_env("OPENAI_API_KEY", "YOUR_OPENAI_API_KEY")


screen_shot_path = os.path.join(base_path, "screenshots") + os.sep
if not os.path.exists(screen_shot_path):
    os.makedirs(screen_shot_path)

export_path = os.path.join(base_path, "export") + os.sep
if not os.path.exists(export_path):
    os.makedirs(export_path)
    
base_export_path = os.path.join(base_path, "base_export") + os.sep
if not os.path.exists(base_export_path):
    os.makedirs(base_export_path)
### DRIVE API CREDS (load from env; do not hardcode private keys) #####
SCOPES = ["https://www.googleapis.com/auth/drive"]
SERVICE_ACCOUNT_INFO = json.loads(
    get_env(
        "GOOGLE_SERVICE_ACCOUNT_INFO_JSON",
        '{"type":"service_account","project_id":"YOUR_PROJECT_ID","private_key_id":"YOUR_PRIVATE_KEY_ID","private_key":"-----BEGIN PRIVATE KEY-----\\nYOUR_PRIVATE_KEY\\n-----END PRIVATE KEY-----\\n","client_email":"YOUR_CLIENT_EMAIL","client_id":"YOUR_CLIENT_ID","auth_uri":"https://accounts.google.com/o/oauth2/auth","token_uri":"https://oauth2.googleapis.com/token","auth_provider_x509_cert_url":"https://www.googleapis.com/oauth2/v1/certs","client_x509_cert_url":"YOUR_CLIENT_X509_CERT_URL","universe_domain":"googleapis.com"}'
    )
)
FOLDER_ID = get_env("GOOGLE_DRIVE_FOLDER_ID", "YOUR_GOOGLE_DRIVE_FOLDER_ID")
drive_link_folder = f"""https://drive.google.com/drive/folders/{FOLDER_ID}"""







### Generic sample portfolio config for public repositories.
### Replace with your own local config or load from a private source.
master = [{
    "portfolio": "Sample Portfolio",
    "brands": ["sample_brand_a", "sample_brand_b"],
    "sheet": [{"Sample Sheet": ["sample_brand_a", "sample_brand_b"]}],
    "to": [get_env("REPORT_TO_EMAIL", "recipient@example.com")],
    "cc": [get_env("REPORT_CC_EMAIL", "cc@example.com")],
    "phone_number": [get_env("REPORT_PHONE_NUMBER", "")]
}]
brands = []


# Legacy example block removed to keep this public version generic.





def date_colm_tostr(df):
    date_cols = [col for col in df.columns]
    col_rename = {col: col.strftime('%d %b') for col in date_cols}
    return df.rename(columns=col_rename)




def detailed_report(base,report_type,channel_map,column_map):
    print("detailed report")
    
    if report_type == 'sku':
        columns_ = ['sku','channel_id']
    elif report_type == 'city':
        columns_ = ['sku','channel_id','city']
    elif report_type == 'detailed':
        columns_ = ['sku','channel_id','city','pincode']
    
    master = base[['channel_id','sku','sku_title','brand','category','sub_category','sku_size']]
    pincode_counts = base.groupby(columns_).nunique().reset_index()
    pincode_counts.rename(columns={'pincode':'pincodes_crawled'},inplace = True)
    base['date'] = pd.to_datetime(base['date'])
    grouped_1 = base.groupby(columns_+['date']).agg(
            avail_count=('availability', 'count'),
            avail_sum=('availability', 'sum'),
            avg_price = ('price','mean'),
            avg_discount = ('discount','mean')
        )
    print('part1')
    grouped_1['avg_avail']=grouped_1['avail_sum']/grouped_1['avail_count']
    grouped_1.reset_index(inplace=True)
    grouped_1.sort_values(by='date',ascending=True,inplace=True)

    grouped_1_price = pd.pivot(grouped_1, index=columns_,columns='date',values=['avg_price']).droplevel(0, axis=1)
    grouped_1_discount = pd.pivot(grouped_1, index=columns_,columns='date',values=['avg_discount']).droplevel(0, axis=1)
    grouped_1_availability = pd.pivot(grouped_1, index=columns_,columns='date',values=['avg_avail']).droplevel(0, axis=1)

    grouped_1_price= date_colm_tostr(grouped_1_price)
    grouped_1_discount= date_colm_tostr(grouped_1_discount)
    grouped_1_availability= date_colm_tostr(grouped_1_availability)
    
    grouped_overall = base.groupby(columns_).agg(
            avail_count=('availability', 'count'),
            avail_sum=('availability', 'sum'),
            avg_price = ('price','mean'),
            avg_discount = ('discount','mean')
        )

    grouped_overall['avg_avail']=grouped_overall['avail_sum']/grouped_overall['avail_count']
    # Get the 7 most recent unique dates (sorted in descending order)
    recent_7_dates = base['date'].drop_duplicates().nlargest(7)
    # Filter the DataFrame to only include rows with these dates
    grouped_recent_7 = base[base['date'].isin(recent_7_dates)]

    grouped_recent_7 = grouped_recent_7.groupby(columns_).agg(
            avail_count=('availability', 'count'),
            avail_sum=('availability', 'sum')
            )
    grouped_recent_7['avg_avail_7']=grouped_recent_7['avail_sum']/grouped_recent_7['avail_count']
    
    grouped_overall.reset_index(inplace=True)
    grouped_1_price.reset_index(inplace=True)
    grouped_1_discount.reset_index(inplace=True)
    grouped_1_availability.reset_index(inplace=True)
    grouped_recent_7.reset_index(inplace=True)
    
    report = grouped_overall[columns_]
   
    if report_type == 'detailed':
        report = pd.merge(report, master[['channel_id','sku','sku_title','brand','category','sub_category','sku_size']].drop_duplicates(subset=['channel_id','sku']),on=['sku','channel_id'],how='left' )
        report = report[['channel_id','sku','sku_title','category','sub_category','sku_size','brand','city','pincode']]
    elif report_type == 'city':
        report = pd.merge(report, pincode_counts[columns_+['pincodes_crawled']],on=columns_,how='left')
        report = pd.merge(report, master[['channel_id','sku','sku_title','brand','category','sub_category','sku_size']].drop_duplicates(subset=['channel_id','sku']),on=['sku','channel_id'],how='left' )
        report = report[['channel_id','sku','sku_title','category','sub_category','sku_size','brand','city','pincodes_crawled']]
    elif report_type == 'sku':
        report = pd.merge(report, pincode_counts[columns_+['pincodes_crawled']],on=columns_,how='left')
        report = pd.merge(report, master[['channel_id','sku','sku_title','brand','category','sub_category','sku_size']].drop_duplicates(subset=['channel_id','sku']),on=['sku','channel_id'],how='left' )
        report = report[['channel_id','sku','sku_title','category','sub_category','sku_size','brand','pincodes_crawled']]

    report = pd.merge(report, grouped_1_price,on=columns_,how='left')
    report = pd.merge(report, grouped_overall[columns_+['avg_price']],on=columns_,how='left')
    report = pd.merge(report, grouped_1_discount,on=columns_,how='left')
    report = pd.merge(report, grouped_overall[columns_+['avg_discount']],on=columns_,how='left')
    report = pd.merge(report, grouped_1_availability,on=columns_,how='left')
    report = pd.merge(report, grouped_overall[columns_+['avg_avail']],on=columns_,how='left')
    report = pd.merge(report, grouped_recent_7[columns_+['avg_avail_7']],on=columns_,how='left')
    
    
    report=report.rename(columns=column_map)
    report.sort_values(by='Channel',inplace=True)
    report['Channel'] = report['Channel'].map(channel_map)
    report=report.reset_index(drop=True)
    report.fillna('PNA',inplace=True)
    renamed_columns = {}

    for col in report.columns:
        if col.endswith('_x'):
            new_name = col.replace('_x', '')
            renamed_columns[col] = new_name
        elif col.endswith('_y'):
            new_name = col.replace('_y', '')
            renamed_columns[col] = new_name

    # Step 3: Apply renaming
    report.rename(columns=renamed_columns, inplace=True)
    report['Brand'] = report['Brand'].str.title()
    report['Channel'] = report['Channel'].str.title()
    report['Category'] = report['Category'].str.title()
    if report_type != 'sku':
        report['City'] = report['City'].str.title()
    
    return report


def summary_report(base,channel_map,column_map):
    pincode_counts = base.groupby(['brand','channel_id','city']).nunique().reset_index()
    pincode_counts.rename(columns={'sku':'#SKU crawled','pincode':'#Pincodes Crawled'},inplace=True)

    grouped_overall = base.groupby(['brand','channel_id','city']).agg(
            avail_count=('availability', 'count'),
            avail_sum=('availability', 'sum'),
            avg_price = ('price','mean'),
            avg_discount = ('discount','mean')
        )

    grouped_overall['avg_avail']=grouped_overall['avail_sum']/grouped_overall['avail_count']
    
    # Get the 7 most recent unique dates (sorted in descending order)
    recent_7_dates = base['date'].drop_duplicates().nlargest(7)
    # Filter the DataFrame to only include rows with these dates
    base_recent_7 = base[base['date'].isin(recent_7_dates)]
    grouped_recent_7 = base_recent_7.groupby(['brand','channel_id','city']).agg(
            avail_count=('availability', 'count'),
            avail_sum=('availability', 'sum')
            )
    grouped_recent_7['avg_avail_7']=grouped_recent_7['avail_sum']/grouped_recent_7['avail_count']

    base_today = base_recent_7.loc[base_recent_7['date'].isin(base_recent_7['date'].nlargest())]

    grouped_current = base_today.groupby(['brand','channel_id','city']).agg(
            avail_count=('availability', 'count'),
            avail_sum=('availability', 'sum'),
            avg_active_sku = ('sku','nunique')
            )
    grouped_current['latest_avail']=grouped_current['avail_sum']/grouped_current['avail_count']


    grouped_overall.reset_index(inplace=True)
    grouped_recent_7.reset_index(inplace=True)
    grouped_current.reset_index(inplace=True)

    grouped_overall = pd.merge(grouped_overall, grouped_recent_7[['brand','channel_id','avg_avail_7','city']],on=['brand','city','channel_id'],how='left')
    grouped_overall = pd.merge(grouped_overall, grouped_current[['brand','channel_id','latest_avail','city','avg_active_sku']],on=['brand','city','channel_id'],how='left')
    grouped_overall = pd.merge(grouped_overall, pincode_counts[['brand','channel_id','#SKU crawled','city','#Pincodes Crawled']],on=['brand','city','channel_id'],how='left')
    # city_wise_data_consize = pd.merge(city_wise_data_consize, master[['channel_id','sku','Title','Brand','Category']].drop_duplicates(subset=['channel_id','sku']),on=['sku','channel_id'],how='left' )

    grouped_overall = grouped_overall[['brand','channel_id','city','#Pincodes Crawled','#SKU crawled','avg_active_sku','avg_avail','latest_avail','avg_avail_7']]
    # city_wise_summary.rename(columns={'channel_id':'Channel','avg_avail':'AVG Availability','latest_avail':'Latest Availability',avg_string_recent:'Last 7 Days','Sales_loss':'Sales Loss (last 7 days)','avg_active_sku':'#Avg Active SKUa'},inplace=True)
    report=grouped_overall.rename(columns=column_map)
    report['Channel'] = report['Channel'].map(channel_map)
    report.fillna('PNA',inplace=True)
    renamed_columns = {}

    for col in report.columns:
        if col.endswith('_x'):
            new_name = col.replace('_x', '')
            renamed_columns[col] = new_name
        elif col.endswith('_y'):
            new_name = col.replace('_y', '')
            renamed_columns[col] = new_name

    # Step 3: Apply renaming
    report.rename(columns=renamed_columns, inplace=True)
    report['Brand'] = report['Brand'].str.title()
    report['Channel'] = report['Channel'].str.title()
    report['City'] = report['City'].str.title()
    
    return report

def excel_writer(name,city_summary,sku_summary,sku_x_city_summary,detailed_summary):
    title = f"{name} Availability Report {today_date.strftime('%d %b')}.xlsx"
    path = export_path + title
    with pd.ExcelWriter(path) as writer:
        city_summary.to_excel(writer, sheet_name='City Wise Summary',startrow=9,startcol=1, index=False)
        sku_summary.to_excel(writer, sheet_name='SKU Wise Summary',startrow=9,startcol=1, index=False)
        sku_x_city_summary.to_excel(writer, sheet_name='SKU x City Summary',startrow=9,startcol=1, index=False)
        detailed_summary.to_excel(writer, sheet_name='Detailed Report',startrow=9,startcol=1, index=False)
        
    wb = load_workbook(path)
    for sheet_name in wb.sheetnames:
        print(sheet_name)
        ws = wb[sheet_name]
        last_column = ws.max_column
        img = XLImage(image_path)
        img.width = 60
        img.height = 40    
        ws.add_image(img, f"{get_column_letter(last_column)}3")
        apply_formatting(wb,path,sheet_name,name)
        
    # apply_formatting(path,'SKU x City Summary',name)
    wb.save(path)
    return path

def apply_formatting(work_book,path,sheet_name,name):
    date_len= diff_days
    rupee_accounting_format = u'₹   #,##0_);[Red](₹   #,##0)'
    thick_border = openpyxl.styles.Side(style='thick')
    dotted_border = openpyxl.styles.Side(style='hair')
    thin_border = openpyxl.styles.Side(style='thin')
    # color_scale_rule = ColorScaleRule(
    #     start_type='min', start_color='A3F7B1',   # green (low)
    #     mid_type='num', mid_value=4000, mid_color='FFF9CD',  # yellow (mid)
    #     end_type='max', end_color='F8A2A2'        # red (high)
    # )
    rule1=CellIsRule(operator='between', formula=[0.8, 1], stopIfTrue=True, fill=PatternFill(start_color="A3F7B1", end_color="A3F7B1", fill_type="solid"))
    rule2=CellIsRule(operator='between', formula=[0.5, 0.8],stopIfTrue=True, fill=PatternFill(start_color="FFF9CD", end_color="FFF9CD", fill_type="solid"))
    rule3=CellIsRule(operator='between', formula=[0, 0.5], stopIfTrue=True, fill=PatternFill(start_color="F8A2A2", end_color="F8A2A2", fill_type="solid"))
    rule4=CellIsRule(operator='equal',formula=['"PNA"'],stopIfTrue=True,fill=PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid"), font=Font(color="808080"))
    
    sheet = work_book[sheet_name]
    if sheet_name =='City Wise Summary':
        sheet.sheet_view.showGridLines = False
        last_column = sheet.max_column
        last_row = sheet.max_row


        fixed_row_height = 20

        sheet['B9'] = f'{name}'
        sheet['B9'].fill = PatternFill(start_color="A94438", end_color="A94438", fill_type="solid")
        sheet['B9'].font = Font(bold=True, color="FFFFFF")
        sheet.merge_cells(f'B9:G9')
        sheet['H9'] = f'Availability'
        sheet['H9'].fill = PatternFill(start_color="A94438", end_color="A94438", fill_type="solid")
        sheet['H9'].font = Font(bold=True, color="FFFFFF")
        sheet.merge_cells(f'H9:{get_column_letter(last_column)}9')

        for row in sheet.iter_rows(min_row=11, max_row=sheet.max_row):
            for cell in row:
                sheet.row_dimensions[cell.row].height = fixed_row_height

        sheet.row_dimensions[10].height = 30
        sheet.row_dimensions[9].height = 30

        for num in range(1,sheet.max_column+1):
            column_name = get_column_letter(num)
            if num in [3,6,last_column]:
                sheet.column_dimensions[f'{column_name}'].width = 14
            elif num in [3]:
                sheet.column_dimensions[f'{column_name}'].width = 35
            elif num in [5]:
                sheet.column_dimensions[f'{column_name}'].width = 13
            elif num in [2]:
                sheet.column_dimensions[f'{column_name}'].width = 35
            elif num in [4]:
                sheet.column_dimensions[f'{column_name}'].width = 15
            elif num in [1]:
                sheet.column_dimensions[f'{column_name}'].width = 2
            else:
                sheet.column_dimensions[f'{column_name}'].width = 12
            if num != 1:
                cell = sheet.cell(row= 10, column=num)
                cell.fill = PatternFill(start_color="A94438", end_color="A94438", fill_type="solid")
                cell.font = Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell2 = sheet.cell(row= 9, column=num)
                cell2.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                
        for row_number in range(11, last_row + 1):
            for column_number in range(1, last_column+1):
                cell = sheet.cell(row=row_number, column=column_number) 
                if column_number in range (8,last_column+1) and row_number>10: 
                    cell.number_format = '##0%'
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)
                else:
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)

        for row_number in range(9, last_row + 1):
            for column_number in range(2, last_column+1): 
                cell = sheet.cell(row=row_number, column=column_number) 
                if row_number == 9:
                    cell.border = openpyxl.styles.Border(
                        top=thin_border,
                        bottom=thin_border,
                        left=thin_border,
                        right=thin_border )
                elif row_number == 10:
                    cell.border = openpyxl.styles.Border(
                        top=thin_border,
                        bottom=thin_border,
                        left=thin_border if column_number == 2 or column_number == 4 or column_number == 8 else dotted_border,
                        right=thin_border if column_number == last_column-1 or column_number == last_column  else dotted_border )

                elif 11 <= row_number <= last_row:
                    cell.border = openpyxl.styles.Border(
                        top=thin_border if row_number==11 else dotted_border,
                        bottom=thin_border if row_number == last_row else dotted_border,
                        left=thin_border if column_number == 2 or column_number == 4 or column_number == 8 else dotted_border,
                        right=thin_border if column_number == last_column-1 or column_number == last_column  else dotted_border )

        sheet['B2'] = f'City Wise Availability Report'
        sheet['B2'].font = Font(bold=True, color="000000")
        sheet['B3'] = f'Data Through:'
        sheet['B3'].font = Font(bold=True, color="000000")
        sheet['C3'] = f'{today_date.strftime("%d %b")}'
        sheet['C3'].font = Font(bold=True, color="000000")
        sheet['B5'].fill = PatternFill(start_color="A3F7B1", end_color="A3F7B1", fill_type="solid")
        sheet['C5'] = 'Availablility >= 80%'
        sheet['B6'].fill = PatternFill(start_color="F8A2A2", end_color="F8A2A2", fill_type="solid")
        sheet['C6'] = 'Availablility < 50%'
        sheet['B7'].fill = PatternFill(start_color="FFF9CD", end_color="FFF9CD", fill_type="solid")
        sheet['C7'] = '50% <= Availablility < 80%'


        if last_column >= 8 and last_row >= 11:
           sheet.conditional_formatting.add(f'H11:{get_column_letter(last_column)}{last_row}', rule1)
           sheet.conditional_formatting.add(f'H11:{get_column_letter(last_column)}{last_row}', rule2)
           sheet.conditional_formatting.add(f'H11:{get_column_letter(last_column)}{last_row}', rule3)
           # sheet.conditional_formatting.add(f'{get_column_letter(last_column)}11:{get_column_letter(last_column)}{last_row}', color_scale_rule)
           sheet.conditional_formatting.add(f'G11:{get_column_letter(last_column)}{last_row}', rule4)

        sheet.sheet_properties.tabColor = "A3F7B1"
        sheet.sheet_view.zoomScale = 70
        # sheet.add_image(img, f"{get_column_letter(last_column)}3")
    else:
        if sheet_name =='SKU Wise Summary':
            print("got sku summary")
            tct = 9
        else:
            tct = 10
        last_row = sheet.max_row
        last_column = sheet.max_column
        # sheet.add_image(img, f"{get_column_letter(last_column)}1")
        sheet[f'{get_column_letter(tct+1)}9'] = f'Price'
        sheet[f'{get_column_letter(tct+1)}9'].border = openpyxl.styles.Border(top=thin_border, bottom=thin_border, left=thin_border , right=thin_border )
        sheet[f'{get_column_letter(tct+1)}9'].fill = PatternFill(start_color="A94438", end_color="A94438", fill_type="solid")
        sheet[f'{get_column_letter(tct+1)}9'].font = Font(bold=True, color="FFFFFF")
        sheet.merge_cells(f'{get_column_letter(tct+1)}9:{get_column_letter(tct+(date_len))}9')
        sheet[f'{get_column_letter(tct+(date_len)+2)}9'] = f'Discount'
        sheet[f'{get_column_letter(tct+(date_len)+2)}9'].border = openpyxl.styles.Border(top=thin_border, bottom=thin_border, left=thin_border , right=thin_border )
        sheet[f'{get_column_letter(tct+(date_len)+2)}9'].fill = PatternFill(start_color="A94438", end_color="A94438", fill_type="solid")
        sheet[f'{get_column_letter(tct+(date_len)+2)}9'].font = Font(bold=True, color="FFFFFF")
        sheet.merge_cells(f'{get_column_letter(tct+(date_len)+2)}9:{get_column_letter(tct+2*(date_len)+1)}9')
        sheet[f'{get_column_letter(tct+2*(date_len)+3)}9'] = f'Availability'
        sheet[f'{get_column_letter(tct+2*(date_len)+3)}9'].border = openpyxl.styles.Border(top=thin_border, bottom=thin_border, left=thin_border , right=thin_border )
        sheet[f'{get_column_letter(tct+2*(date_len)+3)}9'].fill = PatternFill(start_color="A94438", end_color="A94438", fill_type="solid")
        sheet[f'{get_column_letter(tct+2*(date_len)+3)}9'].font = Font(bold=True, color="FFFFFF")
        sheet.merge_cells(f'{get_column_letter(tct+2*(date_len)+3)}9:{get_column_letter(tct+3*(date_len)+2)}9')
        fixed_row_height = 20
        for row in sheet.iter_rows(min_row=11, max_row=sheet.max_row):
            for cell in row:
                sheet.row_dimensions[cell.row].height = fixed_row_height
        sheet.row_dimensions[10].height = 30
        sheet.row_dimensions[9].height = 20
        for num in range(1,sheet.max_column+1):
            column_name = get_column_letter(num)
            if num in [2]:
                sheet.column_dimensions[f'{column_name}'].width = 14
            elif num in [3,6]:
                sheet.column_dimensions[f'{column_name}'].width = 35
            elif num in [4]:
                sheet.column_dimensions[f'{column_name}'].width = 45
            elif num in [7,5]:
                sheet.column_dimensions[f'{column_name}'].width = 19
            elif num in [1]:
                sheet.column_dimensions[f'{column_name}'].width = 2
            elif num in [tct , tct+(date_len),tct+2*(date_len),tct+3*(date_len),tct+1+3*(date_len),last_column]:
                sheet.column_dimensions[f'{column_name}'].width = 15
            else:
                sheet.column_dimensions[f'{column_name}'].width = 12
            if num != 1:
                cell = sheet.cell(row= 10, column=num)
                cell.fill = PatternFill(start_color="A94438", end_color="A94438", fill_type="solid")
                cell.font = Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                cell2 = sheet.cell(row= 9, column=num)
                cell2.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        for row_number in range(11, last_row + 1):
            for column_number in range(1, last_column + 1):
                cell = sheet.cell(row=row_number, column=column_number)
                if column_number in range (tct+2+(date_len),last_column+1) and row_number>10:
                    cell.number_format = '##0%'
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)
                elif column_number in range (tct+1,tct+(date_len)+2) and row_number>10:
                    cell.number_format = rupee_accounting_format
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)
                elif column_number == 4 and row_number>10:
                    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=False)
                else:
                    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)
        for row_number in range(10, last_row + 1):
            for column_number in range(2, last_column+1): 
                cell = sheet.cell(row=row_number, column=column_number)
                thick_border = openpyxl.styles.Side(style='thin')
                thin_border = openpyxl.styles.Side(style='hair')
                if row_number == 9 and ((column_number>tct and column_number<tct+3*(date_len)) and column_number not in [tct+2*(date_len),tct+(date_len)]):
                    cell.border = openpyxl.styles.Border(top=thick_border, bottom=thick_border, left=thick_border , right=thick_border )
                elif row_number == 10 :
                    cell.border = openpyxl.styles.Border(
                        top=thick_border,
                        bottom=thick_border,
                        left=thick_border if column_number == 2 or column_number == 5 or column_number == tct+1 or column_number == tct+2+(date_len) or column_number == tct+3+2*(date_len) or column_number == tct+4+3*(date_len)  else thin_border,
                        right=thick_border if column_number == tct+(date_len) or column_number == last_column or column_number == tct+1+2*(date_len) or column_number == tct+2+3*(date_len) else thin_border )
                elif 11 <= row_number <= last_row + 1 :
                    cell.border = openpyxl.styles.Border(
                        top=thick_border if row_number==11 else thin_border,
                        bottom=thick_border if row_number == last_row else thin_border,
                        left=thick_border if column_number == 2 or column_number == 5 or column_number == tct+1 or column_number == tct+2+(date_len) or column_number == tct+3+2*(date_len) or column_number == tct+4+3*(date_len)  else thin_border,
                        right=thick_border if column_number == tct+(date_len) or column_number == last_column or column_number == tct+1+2*(date_len) or column_number == tct+2+3*(date_len) else thin_border )
        sheet['B2'] = f'{sheet_name} Pricing and Availability Report'
        sheet['B2'].font = Font(bold=True, color="000000")
        sheet['B3'] = f'Data Through:'
        sheet['B3'].font = Font(bold=True, color="000000")
        formatted_date = date
        sheet['C3'] = f'{today_date.strftime("%d %b")}'
        sheet['C3'].font = Font(bold=True, color="000000")
        sheet['B5'].fill = PatternFill(start_color="A3F7B1", end_color="A3F7B1", fill_type="solid")
        sheet['C5'] = 'Availablility >= 80%'
        sheet['B6'].fill = PatternFill(start_color="F8A2A2", end_color="F8A2A2", fill_type="solid")
        sheet['C6'] = 'Availablility < 50%'
        sheet['B7'].fill = PatternFill(start_color="FFF9CD", end_color="FFF9CD", fill_type="solid")
        sheet['C7'] = '50% <= Availablility < 80%'

        if last_column >= 8 and last_row >= 11:
           sheet.conditional_formatting.add(f'H11:{get_column_letter(last_column)}{last_row}', rule1)
           sheet.conditional_formatting.add(f'H11:{get_column_letter(last_column)}{last_row}', rule2)
           sheet.conditional_formatting.add(f'H11:{get_column_letter(last_column)}{last_row}', rule3)
           # sheet.conditional_formatting.add(f'{get_column_letter(last_column)}11:{get_column_letter(last_column)}{last_row}', color_scale_rule)
           sheet.conditional_formatting.add(f'G11:{get_column_letter(last_column)}{last_row}', rule4)
        sheet.column_dimensions.group(get_column_letter(tct+1), get_column_letter(tct+(date_len)), hidden=True)
        sheet.column_dimensions.group(get_column_letter(tct+(date_len)+2), get_column_letter(tct+(2*(date_len))+1), hidden=True)
        sheet.column_dimensions.group(get_column_letter(tct+2*(date_len)+3), get_column_letter(last_column-2), hidden=True)
        
        # column_sku = 'C'
        # column_title = 'D'
        # column_channel = 'B'
        # for row_number in range(11, last_row + 1):
        #     num = sheet[column_channel + str(row_number)].value
        #     sku_cell = sheet[column_sku + str(row_number)].value
        #     title_cell = sheet[column_title + str(row_number)]
        #     if num == "Amazon Fresh":
        #         if sku_cell:
        #             hyperlink_url = f"https://www.amazon.in/a/dp/{sku_cell}?fpw=alm&almBrandId=ctnow&th=1"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        #     elif num == "Flipkart Grocery":
        #         if sku_cell:
        #             hyperlink_url = f"https://www.flipkart.com/a/p/a?pid={sku_cell}&marketplace=GROCERY"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        #     elif num == "Jiomart":
        #         if sku_cell:
        #             hyperlink_url = f"https://www.jiomart.com/groceries"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        #     elif num == "Blinkit":
        #         url_base = "https://blinkit.com/prn/-/prid/"
        #         if sku_cell:
        #             hyperlink_url = f"{url_base}{sku_cell}"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        #     elif num == "Zepto":
        #         url_base = "https://www.zeptonow.com/pn/a/pvid/"
        #         if sku_cell:
        #             hyperlink_url = f"{url_base}{sku_cell}"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        #     elif num == "1Mg":
        #         url_base = "https://www.1mg.com/otc/"
        #         if sku_cell:
        #             hyperlink_url = f"{url_base}{sku_cell}"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        #     elif num == "Bigbasket":
        #         url_base = "https://www.bigbasket.com/pd/"
        #         if sku_cell:
        #             hyperlink_url = f"{url_base}{sku_cell}"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        #     elif num == "Myntra":
        #         url_base = "https://www.myntra.com/"
        #         if sku_cell:
        #             hyperlink_url = f"{url_base}{sku_cell}"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        #     elif num == "Amazon":
        #         url_base = "https://www.amazon.in/dp/"
        #         if sku_cell:
        #             hyperlink_url = f"{url_base}{sku_cell}"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        #     elif num == "Flipkart":
        #         url_base = "https://www.flipkart.com/a/p/a?pid="
        #         if sku_cell:
        #             hyperlink_url = f"{url_base}{sku_cell}"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        #     elif num == "Nykaa":
        #         url_base = "https://www.nykaa.com/-/p/"
        #         if sku_cell:
        #             hyperlink_url = f"{url_base}{sku_cell}"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        #     elif num == "Swiggy":
        #         url_base = "https://www.swiggy.com/instamart/search?query="
        #         if sku_cell:
        #             encoded_title = urllib.parse.quote(title_cell.value)
        #             hyperlink_url = f"{url_base}{encoded_title}"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        #     elif num == "Firstcry":
        #         if sku_cell:
        #             hyperlink_url = f"https://www.firstcry.com/pp/ppp/{sku_cell}/product-detail"
        #             title_cell.hyperlink = hyperlink_url
        #             title_cell.font = Font(underline='single',color="0563C1")
        sheet.sheet_properties.tabColor = "00FF00"
        sheet.sheet_view.zoomScale = 70
        sheet.sheet_view.showGridLines = False
        
def screenshot(path,name):
    o = win32com.client.DispatchEx('Excel.Application')
    wb = o.Workbooks.Open(path,CorruptLoad=1)
    o.Visible = True
    ws = wb.Worksheets['City Wise Summary']
    last_row = ws.UsedRange.Rows.Count
    ws.Range(ws.Cells(1,1),ws.Cells(last_row,12)).Copy() 
    time.sleep(1)
    img = ImageGrab.grabclipboard()
    imgFile = os.path.join(screen_shot_path,name+'.png')
    print(imgFile)
    img.save(imgFile)
    o.DisplayAlerts = False
    wb.Close(False)
    o.DisplayAlerts = True
    o.Quit()
    return imgFile

def mail(file_path,screenshot_path,brand_name,name,mail_to,mail_cc,insights,drive_link_file):
    # Email sender settings are environment-driven for safe source control.
    email_user = get_env("SMTP_FROM_EMAIL", "alerts@example.com")
    email_password = get_env("SMTP_PASSWORD", "")
    
    insights_html = markdown_to_html(insights)
    
    email_send = mail_to
    email_cc = mail_cc
    
    subject = f"{brand_name} Portfolio Pricing and Availability Report {today_date.strftime('%d %b')}"
    msg = MIMEMultipart('related')
    msg['From'] = email_user
    msg['To'] = ', '.join(email_send)
    msg['Cc'] = ', '.join(email_cc)
    msg['Subject'] = subject
    
    body = f"""\
    <html>
      <body>
          <div style="color: #000 !important; font-weight: normal !important; background: none !important; font-family: Arial, sans-serif !important;">
            <p>Hi,<br>
                Hope you are doing well!<br><br>
                Please find {name} Portfolio Pricing and Availability Report {today_date.strftime('%d %b')}.<br>
                You can access the file here please:<br>
                {drive_link_file}<br>
                <a href={drive_link_folder} target="_blank"> this is Google Drive Folder link</a>.<br><br>
                {insights_html}<br>
                <img src="cid:image1" style="width: 800px; height: auto;"><br><br>
                Kindly Let us know in case of any query.<br><br>
                Regards,<br>
                Team 1DS<br><br>
            </p>
          </div>
      </body>
    </html>
    """
    
    msg.attach(MIMEText(body, 'html'))

    # Agar Drive upload fail hua hai (humne simple text set kiya hai),
    # to local Excel file attach kar do.
    if drive_link_file == "File is attached in this email.":
        with open(file_path, "rb") as f:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(f.read())
        encoders.encode_base64(part)
        part.add_header(
            "Content-Disposition",
            f'attachment; filename="{os.path.basename(file_path)}"',
        )
        msg.attach(part)


    # Attach the first file
    # with open(file_path, 'rb') as attachment1:
    #     attachment = MIMEBase('application', 'vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    #     attachment.set_payload(attachment1.read())
    #     encoders.encode_base64(attachment)
    #     attachment.add_header('Content-Disposition', 
    #                         'attachment', 
    #                         filename=f"""{name} Portfolio Pricing and Availability Report {today_date.strftime('%d %b')}.xlsx""")
    #     msg.attach(attachment)
    
        # Attach the resized image to the email
    with open(screenshot_path, 'rb') as img:
        msgImage = MIMEImage(img.read())
        msgImage.add_header('Content-ID', '<image1>')
        msgImage.add_header('Content-Disposition', 'inline', filename='Availability_snapshot.png')
        msg.attach(msgImage)
    
    # Convert the message to a string
    text = msg.as_string()
    
    smtp_host = get_env("SMTP_HOST", "smtp.example.com")
    smtp_port = int(get_env("SMTP_PORT", "25"))
    server = smtplib.SMTP(smtp_host, smtp_port)
    # server.login(email_user, email_password)
    try:
        server.sendmail(email_user, email_send + email_cc, text)
    except Exception as e:
        print('Mail not sent: ',e)
        try:
            msg = MIMEMultipart('related')
            msg['From'] = email_user
            msg['To'] = ', '.join(email_send)
            msg['Cc'] = ', '.join(email_cc)
            msg['Subject'] = subject
            
            body = f"""\
            <html>
              <body>
                  <div style="color: #000 !important; font-weight: normal !important; background: none !important; font-family: Arial, sans-serif !important;">
                    <p>Hi,<br>
                        Hope you are doing well!<br><br>
                        Please find  {name} Portfolio Pricing and Availability Report {today_date.strftime('%d %b')} in the link 
                        You can access the file here please:<br>
                        <a href={drive_link_file} target="_blank"> this is Google Drive File link</a>.<br>
                        <a href={drive_link_folder} target="_blank"> this is Google Drive Folder link</a>.<br><br>
                        {insights_html}<br>
                        <img src="cid:image1" style="width: 800px; height: auto;"><br><br>
                        
                        Kindly Let us know in case of any query.<br><br>
                        Regards,<br>
                        Team 1DS<br><br>
                    </p>
                  </div>
              </body>
            </html>
            """
            
            msg.attach(MIMEText(body, 'html'))
            
            # Attach the first file
            # with open(file_path, 'rb') as attachment1:
            #     attachment = MIMEBase('application', 'vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            #     attachment.set_payload(attachment1.read())
            #     encoders.encode_base64(attachment)
            #     attachment.add_header('Content-Disposition', 
            #                         'attachment', 
            #                         filename=f"""{name} Pricing and Availability Report {end_date}.xlsx""")
            #     msg.attach(attachment)
            
                # Attach the resized image to the email
            with open(screenshot_path, 'rb') as img:
                msgImage = MIMEImage(img.read())
                msgImage.add_header('Content-ID', '<image1>')
                msgImage.add_header('Content-Disposition', 'inline', filename='Availability_snapshot.png')
                msg.attach(msgImage)
            
            # Convert the message to a string
            text = msg.as_string()
            
            server = smtplib.SMTP(smtp_host, smtp_port)
            server.sendmail(email_user, email_send + email_cc, text)
            
        except:
            msg = MIMEMultipart('related')
            msg['From'] = formataddr((str(Header('portfolio report for {name}', 'utf-8')), email_user))
            
            # Add your email recipients here
        
            email_send = [get_env("FAILOVER_TO_EMAIL", "ops@example.com")]
            email_cc = [get_env("FAILOVER_CC_EMAIL_1", "cc1@example.com"), get_env("FAILOVER_CC_EMAIL_2", "cc2@example.com")]
        
            # Create plain text body
        
            subject = f"Failed to send {brand_name} Pricing and Availability Report"
            body = f"""
        <html>
              <body>
                  <div style="color: #000 !important; font-weight: normal !important; background: none !important; font-family: Arial, sans-serif !important;">
                    <p>Hi Failed to mail todays report the report is at {file_path} ,<br>
                    </p>
                  </div>
              </body>
            </html>
        """
            
            msg['To'] = ', '.join(email_send)
            msg['CC'] = ', '.join(email_cc)
            msg['Subject'] = subject
            msg.attach(MIMEText(body, 'html'))
            try:
                server.sendmail(email_user, email_send + email_cc, msg.as_string())
            except:
                print('not send failed alert')
    server.quit()



# Insights
def markdown_to_whatsapp(msg):
    # Remove markdown headings, replace with text
    msg = re.sub(r'#+\s*', '', msg)
    # Bold **...** to nothing (or use ALL CAPS if you want)
    msg = re.sub(r'\*\*(.*?)\*\*', r'\1', msg)
    # Bullets: Replace '- ' with '• '
    msg = re.sub(r'^[\-\*]\s+', '• ', msg, flags=re.MULTILINE)
    # Optional: Replace '###' with '== ... =='
    msg = re.sub(r'### (.+)', r'== \1 ==', msg)
    msg = re.sub(r'## (.+)', r'\n\1\n', msg)
    # Remove extra spaces
    msg = re.sub(r'\n{3,}', '\n\n', msg)
    # Remove HTML tags if any
    msg = re.sub(r'<.*?>', '', msg)
    return msg.strip()

# Example usage:

def markdown_to_html(text):
    # Convert headings
    text = re.sub(r'^### (.*)', r'<h3>\1</h3>', text, flags=re.MULTILINE)
    text = re.sub(r'^## (.*)', r'<h2>\1</h2>', text, flags=re.MULTILINE)
    # Convert bold **text**
    text = re.sub(r'\*\*(.*?)\*\*', r'<b>\1</b>', text)
    text = re.sub(r'\*(.*?)\*', r'<i>\1</i>', text)
    # Optional: replace \n with <br> if you want extra line breaks in HTML
    text = text.replace('\n', '<br>')
    return text
def summary_for_prompt(df,base_df,n_extremes=20):
    n_extremes = min(len(df),n_extremes)
    # Replace PNA or non-numeric with NaN for calculations
    df = df.replace('PNA',np.nan)
    summary = []
    summary.append("**Biggest Rise in Availability:**")
    df['delta'] = df['Last 7 days Availability'] - df['AVG Availability']
    biggest_rise = df.nlargest(n_extremes, 'delta')[['Channel', 'SKU','AVG Price','AVG Discount', 'AVG Availability', 'Last 7 days Availability', 'delta']]
    biggest_rise = re.sub(r'\s*\|\s*', '|', biggest_rise.to_markdown(index=False))
    summary.append(biggest_rise)
    
    summary.append("**Biggest Drop in Availability:**")
    biggest_drop = df.nsmallest(n_extremes, 'delta')[['Channel', 'SKU','AVG Price','AVG Discount', 'AVG Availability', 'Last 7 days Availability', 'delta']]
    biggest_drop = re.sub(r'\s*\|\s*', '|', biggest_drop.to_markdown(index=False))
    summary.append(biggest_drop)
    base_df1 = base_df[base_df['date'] > pd.Timestamp(previous_7_date)]
    channel_stats = (
        base_df.groupby('Channel')
          .agg(
              Total_SKUs = ('sku', 'nunique'),
            Avg_Availability = ('availability', 'mean')
          )
          .reset_index()
    )
    channel_stats2 = (
        base_df1.groupby('Channel')
          .agg(
            Avg_Availability_last7days = ('availability', 'mean')
          )
          .reset_index()
    )
    channel_stats1 = (
        base_df.groupby(['Channel','sku'])
          .agg(
            availability = ('availability', 'mean')
          )
          .reset_index()
    )
    channel_stats3 =(
        channel_stats1.groupby('Channel')
          .agg(
            last7days_OOS_SKU_Count = ('availability', lambda x: (x < 0.1).sum())
          )
          .reset_index()
    )
    channel_stats = channel_stats.merge(channel_stats2, on = 'Channel')
    channel_stats = channel_stats.merge(channel_stats3, on = 'Channel')
    channel_stats['last7days_OOS_SKU_Rate'] = channel_stats['last7days_OOS_SKU_Count']/channel_stats['Total_SKUs']
    channel_stats = re.sub(r'\s*\|\s*', '|', channel_stats.to_markdown(index=False))
    summary.append("**Channel Stats:**")
    summary.append(channel_stats)
    print(summary)
    return "\n".join(summary)

def generate_ai_insights(df,base_df):
    summary_string = summary_for_prompt(df,base_df)
    prompt = (
    "Analyze the following summarized product availability data and present key insights for business leadership."
    + summary_string +
    "\n\nOrganize your response using these sections and headings (copy the headings as-is):"
    "\n\n Product Availability Insights"
    "\n\n Biggest Rise in Availability"
    "\n- Identify up to 3 SKUs (and their channels) with the largest increases in availability"
    "\n\n Biggest Drop in Availability"
    "\n- Identify up to 3 SKUs (and their channels) with the largest drops in availability "
    "\n\n Channel Stats"
    "\n-  Provide key insights on the performance on channels "
    "\n\n Conclusion"
    "\n- Provide 2–3 sentences summarizing the most urgent actions, main risks, and top-performing channels or SKUs. Use concise, professional language focused on insight and action."
    "\n\n**Output Rules:**"
    "\n- Use the section and heading structure exactly as above."
    "\n- Use bullet points for rise/drop/channel stats.Make neccesory things bold. Use short, clear, business-focused sentences."
    "\n- Always use numbers/percentages for impact (e.g., 'Amazon's OOS rate is 61.2%',abc sku has a 30% drop this week)."
    "\n- If a section has nothing notable, say so (e.g., 'No significant drops in availability this week')."

)
    
    client = openai.OpenAI(api_key=api_key)
    messages = [
        {"role": "system", "content": "You are a helpful data analyst."},
        {"role": "user", "content": prompt}
    ]
    try:
        response = client.chat.completions.create(messages=messages,model="gpt-4o")
        ai_output = response.choices[0].message.content
    except Exception:
        ai_output = "\n"
    time.sleep(10)
    return ai_output


def send_whatsapp_alert(number, message_text, path_to_img, test=False):
    upload_uri = get_env("WHATSAPP_UPLOAD_URI", "https://example.com/whatsapp/upload.php")

    try:
        with open(path_to_img, 'rb') as file:
            files = {'file': (path_to_img, file, 'image/png')}
            upload_response = requests.post(upload_uri, files=files, data={'key': get_env("WHATSAPP_UPLOAD_KEY", "YOUR_WHATSAPP_UPLOAD_KEY")}, verify=False)
    except Exception as e:
        print(f"Failed to open image file: {e}")
        return

    if upload_response.status_code == 200:
        link_data = upload_response.json()
        link = link_data.get('link', '')
        print(f"Uploaded image link: {link}")
    else:
        print(f"Failed to upload image. Status code: {upload_response.status_code}")
        print(f"Response content: {upload_response.text}")
        return

    # Send WhatsApp message using Maytapi
    maytapi_url = get_env("MAYTAPI_URL", "https://api.maytapi.com/api/YOUR_PRODUCT_ID/YOUR_PHONE_ID/sendMessage")
    headers = {
        'Content-Type': 'application/json',
        'x-maytapi-key': get_env("MAYTAPI_KEY", "YOUR_MAYTAPI_KEY")
    }

    # Send message to each number
    for num in number:
        message_data = {
            'message': link,
            'text': message_text,
            'to_number': f'{num}@c.us',
            'type': 'media'
        }

        whatsapp_response = requests.post(maytapi_url, headers=headers, json=message_data)

        print(f"WhatsApp API Response for {num}:")
        print("Status Code:", whatsapp_response.status_code)
        print("Response Content:", whatsapp_response.text)

        try:
            response_json = whatsapp_response.json()
            if response_json.get('success'):
                print(f"WhatsApp message sent successfully to {num}!")
            else:
                print(f"WhatsApp send failed for {num}: {response_json.get('error', 'Unknown error')}")
        except Exception as e:
            print(f"Error parsing WhatsApp response for {num}: {e}")

# def upload_to_drive(file_path: str, file_name: str, folder_id: str):
#     """
#     Uploads a file to Google Drive using a Service Account.
    
#     :param file_path: Local path to the file.
#     :param file_name: Name to save as in Google Drive.
#     :param folder_id: ID of the destination folder (prefer Shared Drive to avoid quota issues).
#     :return: Uploaded file metadata (id, name, parents)
#     """
#     # Authenticate
#     creds = service_account.Credentials.from_service_account_info(
#         SERVICE_ACCOUNT_INFO, scopes=SCOPES
#     )
#     service = build("drive", "v3", credentials=creds)

#     # Prepare file for upload
#     media = MediaFileUpload(
#         file_path,
#         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
#         resumable=True,
#     )

#     file_metadata = {"name": file_name, "parents": [folder_id]}

#     # Upload file
#     created = service.files().create(
#         body=file_metadata,
#         media_body=media,
#         fields="id,name,parents",
#         supportsAllDrives=True
#     ).execute()

#     print(f"✅ Uploaded: {created['name']} (id: {created['id']})")
#     file_id = created['id']
#     return f"https://drive.google.com/file/d/{file_id}/view?usp=sharing"


def upload_to_drive(file_path: str, file_name: str, folder_id: str):
    """
    Uploads a file to Google Drive using a Service Account.
    
    :param file_path: Local path to the file.
    :param file_name: Name to save as in Google Drive.
    :param folder_id: ID of the destination folder (prefer Shared Drive to avoid quota issues).
    :return: Uploaded file metadata (id, name, parents)
    """
    # Authenticate
    creds = service_account.Credentials.from_service_account_info(
        SERVICE_ACCOUNT_INFO, scopes=SCOPES
    )
    service = build("drive", "v3", credentials=creds)

    # Prepare file for upload
    
    media = MediaFileUpload(
        file_path,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        resumable=False,
    )

    file_metadata = {"name": file_name, "parents": [folder_id]}

    # Upload file
    try:
        created = (
            service.files()
            .create(
                body=file_metadata,
                media_body=media,
                fields="id,name,parents",
                supportsAllDrives=True,
            )
            .execute()
        )
        print(f"✅ Uploaded: {created['name']} (id: {created['id']})")
        file_id = created["id"]
        return f"https://drive.google.com/file/d/{file_id}/view?usp=sharing"
    
    except Exception as e:
        import traceback
        print("Drive upload failed:", repr(e))
        traceback.print_exc()
        return None



def create_excel_report(name,brands,base_data,channel_map):
    base_data = base_data[base_data['brand'].isin(brands)]
    if len(base_data) ==0:
        return None, {"reason": "no data"}
    else:
        column_map = {
                'channel_id':'Channel',
                'sku':'SKU',
                'sku_title':'Title',
                'brand':'Brand',
                'category':'Category',
                'sub_category':'Sub Category',
                'sku_size': 'SKU Size',
                'city':'City',
                'avg_price':'AVG Price',
                'avg_avail':'AVG Availability',
                'pincode_crawled':'# Pin Codes Crawled',
                'avg_discount':'AVG Discount',
                'avg_avail_7':'Last 7 days Availability',
                'pincode':'Pincode',
                'avg_active_sku':'AVG Active Pincode',
                'pincodes_crawled':'# Pin Codes Crawled',
                'latest_avail':'Latest Availability'
            } 
        channel_map = dict(zip(channel_map['channel_id'].astype(int), channel_map['name']))
        print('this is channel map')
        print(channel_map)
        city_summary = summary_report(base_data,channel_map,column_map)
        sku_summary = detailed_report(base_data, 'sku',channel_map,column_map)
        sku_x_city_summary = detailed_report(base_data, 'city',channel_map,column_map)
        detailed_summary = detailed_report(base_data, 'detailed',channel_map,column_map)
        base_data['Channel'] = base_data['channel_id'].map(channel_map)
        ai_insights = generate_ai_insights(sku_summary,base_data)
        # print('name hahaha')
        return excel_writer(name,city_summary,sku_summary,sku_x_city_summary,detailed_summary),ai_insights



def fill_and_backfill_missing_rows(group, reference_date, start_date=None):
    group = group.copy()
    group['date'] = pd.to_datetime(group['date'])
    if start_date is None:
        start_date = group['date'].min()
    full_dates = pd.date_range(start=start_date, end=reference_date, freq='D')
    group = group.set_index('date').reindex(full_dates)
    group.index.name = 'date'
    group = group.sort_index(ascending=False)
    group = group.reset_index()
    static_cols = [col for col in group.columns if col not in ['date', 'price', 'mrp', 'availability']]
    group[static_cols] = group[static_cols].ffill().bfill()
    target_cols = ['price', 'mrp', 'availability']
    existing_cols = [col for col in target_cols if col in group.columns]

    for col in existing_cols:
        values = group[col].values
        for i in range(len(values)):
            if pd.isna(values[i]):
                start_idx = i + 1
                end_idx = min(len(values), i+4)
                non_nulls = [v for v in values[start_idx:end_idx] if pd.notna(v)]
                if non_nulls:
                    values[i] = non_nulls[-1]
        group[col] = values

    return group

def fill_missing_all_groups(df, group_cols, reference_date, start_date=None):
    """
    df: input DataFrame (must contain 'date' column and columns to fill)
    group_cols: list of columns to group by, e.g. ['sku', 'channel_id', 'pincode']
    reference_date: last date to fill up to (string or Timestamp)
    start_date: (optional) first date to start from (string, Timestamp, or None)
    """
    results = []
    groupby_obj = df.groupby(group_cols)
    for keys, group in groupby_obj:
        filled_group = fill_and_backfill_missing_rows(group, reference_date, start_date)
        # Restore groupby columns for each group, if they were index
        if not all(col in filled_group.columns for col in group_cols):
            # Add the grouping columns back if dropped by reindexing
            for idx, col in enumerate(group_cols):
                filled_group[col] = keys[idx] if len(group_cols) > 1 else keys
        results.append(filled_group)
    final_df = pd.concat(results, ignore_index=True)
    # Optional: sort for tidy output
    final_df = final_df.sort_values(group_cols + ['date']).reset_index(drop=True)
    return final_df


def get_base_data(brands,start_date,end_date,path):
    
    discontinued_sku = load_gsheet_csv(DISC_GSHEET_URL)
    print(path)
    csv_path = Path(path)
    if csv_path.exists():
        print("File exists.")
        base_physical = pd.read_csv(path)
        base_physical['date'] = pd.to_datetime(base_physical['date'])
        base_data = pd.DataFrame()
        channel_map = pd.DataFrame()
        brand_str =  "({})".format(", ".join("'{}'".format(b.replace("'", "''")) for b in brands))
        print(brand_str)
        query = f"""
            select channel_sku_id as sku , channel_id,sku_title,category,sub_category,
                CASE WHEN sub_brand is NULL THEN brand ELSE sub_brand END as brand,
                case when feat_2 is null then coalesce(quantity_channel,'-') 
                else concat(feat_2,' ',feat_3)
                end as sku_size
            from icebergrest.entity.vw_pfm_vcm_master
                where
                    client_id = {client_id}
        """
        master = fetch_trino_data(query)
        master = master[master['brand'].isin(brands)]
        remove_pairs = set(zip(discontinued_sku['channel_id'], discontinued_sku['SKU'].astype(str)))
        # Use boolean indexing to keep only rows NOT in the set
        master = master[~master[['channel_id', 'sku']].apply(tuple, axis=1).isin(remove_pairs)]
        print('master')
        print(master[['sku','channel_id']])
        if len(master)!=0:
            asins = tuple(set(master['sku'].astype(str).str.strip().str.lower()))
            channel_ids = master['channel_id'].dropna().astype(int).unique()
            channel_id_list = "(" + ",".join(str(i) for i in channel_ids) + ")"
            # channel_id_list = tuple(set(master['channel_id'].dropna()))
        
            query = f"""
                select id as channel_id,
                    name
                from icebergrest.entity.channel_master
                    where id in {channel_id_list}
        
                """
            channel_map = fetch_trino_data(query)
        
        
        
        
            batch_size = 50000 # This Handles the size of query to not exceed limit if a lot of asins
            grocery_data = pd.DataFrame()
            marketplace_data = pd.DataFrame()
            for i in range(0, len(asins), batch_size):
                query = f""" 
                	select sku,
                	channel_id , 
                	date,
                    pincode,
                	price, mrp, 
                    case when availability = 'available' then 1 when availability = 'unavailable' then 0 else NULL end as availability
                from icebergrest.marico.MARICO_AVAILABILITY_GROCERY
                	where lower(trim(sku)) in {asins} and 
                        date >= DATE '{three_day_ago_date}' and
                        date <= DATE '{end_date}'
                        and channel_id not in (27,65,109)
                union
	        select sku,
	        sar.channel_id,
            crawl_date as date,
	        psm.pincode,
            round(avg(avg_price),0) as price,
            round(avg(avg_mrp),0) as mrp,
	        case
	        	when sum(availability_occurrences)>0 then 1
	        	else 0
	        end as availability
	        FROM icebergrest.gold.sku_analytics_regional sar
	   inner join icebergrest.entity.pincode_store_mapping psm on psm.channel_id = sar.channel_id and lower(trim(psm.store_id)) = lower(trim(sar.region_id))
                	where lower(trim(sku)) in {asins} and 
                        crawl_date >= DATE '{three_day_ago_date}' and
                        crawl_date <= DATE '{end_date}' 
                        and sar.client_subgroup_id = 162
	    group by 1,2,3,4
                    """
                temp = fetch_trino_data(query)
                grocery_data = pd.concat([grocery_data,temp])
                
                query = f"""
                    select sku,
                	channel_id , 
                	date,
                    pincode,
                	price, mrp, 
                    case when availability = 'available' then 1 when availability = 'unavailable' then 0 else NULL end as availability
                from icebergrest.marico.MARICO_AVAILABILITY_MARKETPLACE
                	where lower(trim(sku)) in {asins} and 
                        date >= DATE '{three_day_ago_date}' and
                        date <= DATE '{end_date}'                        
                        
                """
                temp = fetch_trino_data(query)
                marketplace_data = pd.concat([marketplace_data,temp])
                
            if len(marketplace_data)!= 0 and len(grocery_data)!= 0:
                grocery_data.columns = grocery_data.columns.astype(str).str.lower()
                marketplace_data.columns = marketplace_data.columns.astype(str).str.lower()
                marketplace_data['pincode'] = 'National'
                marketplace_data['city'] = 'National'
                marketplace_data = marketplace_data.drop_duplicates(subset=['sku','channel_id','pincode','date'])
                
            
                grocery_data = grocery_data.drop_duplicates(subset=['channel_id','sku','pincode','date'])
                pincodes = tuple(set(grocery_data['pincode'].dropna().astype(int)))
                query = f"""
                    select 
                        city_name as city , pincode 
                    from icebergrest.entity.pincode_store_mapping
                        where pincode in {pincodes}
            
                """
                pincode_city_map = fetch_trino_data(query)
                pincode_city_map = pincode_city_map.drop_duplicates(subset=['pincode'])
                grocery_data = grocery_data.merge(pincode_city_map,on='pincode',how='left')
                
                
                base_data = pd.concat([marketplace_data,grocery_data])
                
                base_data.columns = base_data.columns.str.lower()
                
                base_data = fill_missing_all_groups(
                    base_data,
                    group_cols=['sku', 'channel_id', 'pincode'],
                    reference_date=today_date,
                    start_date=three_day_ago  # or provide a fixed start_date if you want
                )
                end_datetime = pd.to_datetime(today_date)
                base_data = base_data[base_data['date']==end_datetime]
                base_data['discount'] = (base_data['mrp'] - base_data['price']) / base_data['mrp']
                base_data = pd.merge(base_data, master,on = ['sku','channel_id'], how ='inner')
                base_data = pd.concat([base_physical,base_data])
                base_data=base_data.drop_duplicates()
        
        
        print(channel_map)
        return base_data,channel_map
    else:
        print("❌ File does not exist.")
        base_data = pd.DataFrame()
        channel_map = pd.DataFrame()
        brand_str =  "({})".format(", ".join("'{}'".format(b.replace("'", "''")) for b in brands))
        print(brand_str)
        query = f"""
            select channel_sku_id as sku , channel_id,sku_title,category,sub_category,
                CASE WHEN sub_brand is NULL THEN brand ELSE sub_brand END as brand,
                case when feat_2 is null then coalesce(quantity_channel,'-') 
                else concat(feat_2,' ',feat_3)
                end as sku_size
            from icebergrest.entity.vw_pfm_vcm_master
                where
                    client_id = {client_id}
        """
        master = fetch_trino_data(query)
        master = master[master['brand'].isin(brands)]
        remove_pairs = set(zip(discontinued_sku['channel_id'], discontinued_sku['SKU'].astype(str)))
        # Use boolean indexing to keep only rows NOT in the set
        master = master[~master[['channel_id', 'sku']].apply(tuple, axis=1).isin(remove_pairs)]
        print('master')
        print(master[['sku','channel_id']])
        if len(master)!=0:
            asins = tuple(set(master['sku'].astype(str).str.strip().str.lower()))
            channel_ids = master['channel_id'].dropna().astype(int).unique()
            channel_id_list = "(" + ",".join(str(i) for i in channel_ids) + ")"
            # channel_id_list = tuple(set(master['channel_id'].dropna()))
        
            query = f"""
                select id as channel_id,
                    name
                from icebergrest.entity.channel_master
                    where id in {channel_id_list}
        
                """
            channel_map = fetch_trino_data(query)        
        
            batch_size = 50000 # This Handles the size of query to not exceed limit if a lot of asins
            grocery_data = pd.DataFrame()
            marketplace_data = pd.DataFrame()
            for i in range(0, len(asins), batch_size):
                query = f""" 
                	select sku,
                	channel_id , 
                	date,
                    pincode,
                	price, mrp, 
                    case when availability = 'available' then 1 when availability = 'unavailable' then 0 else NULL end as availability
                from icebergrest.marico.MARICO_AVAILABILITY_GROCERY
                	where lower(trim(sku)) in {asins} and 
                        date >= DATE '{start_date}' and
                        date <= DATE '{end_date}'
                        and channel_id not in (27,65,109)
                union
	        select sku,
	        sar.channel_id,
            crawl_date as date,
	        psm.pincode,
            round(avg(avg_price),0) as price,
            round(avg(avg_mrp),0) as mrp,
	        case
	        	when sum(availability_occurrences)>0 then 1
	        	else 0
	        end as availability
	        FROM icebergrest.gold.sku_analytics_regional sar
	   inner join icebergrest.entity.pincode_store_mapping psm on psm.channel_id = sar.channel_id and lower(trim(psm.store_id)) = lower(trim(sar.region_id))
                	where lower(trim(sku)) in {asins} and 
                        crawl_date >= DATE '{start_date}' and
                        crawl_date <= DATE '{end_date}' 
                        and sar.client_subgroup_id = 162
	    group by 1,2,3,4
                    """
                temp = fetch_trino_data(query)
                grocery_data = pd.concat([grocery_data,temp])
                
                query = f"""
                    select sku,
                	channel_id , 
                	date,
                    pincode,
                	price, mrp, 
                    case when availability = 'available' then 1 when availability = 'unavailable' then 0 else NULL end as availability
                from icebergrest.marico.MARICO_AVAILABILITY_MARKETPLACE
                	where lower(trim(sku)) in {asins} and 
                        date >= DATE '{start_date}' and
                        date <= DATE '{end_date}'                        
                        
                """                
                temp = fetch_trino_data(query)
                marketplace_data = pd.concat([marketplace_data,temp])
                
            if len(marketplace_data)!= 0 and len(grocery_data)!= 0:
                grocery_data.columns = grocery_data.columns.astype(str).str.lower()
                marketplace_data.columns = marketplace_data.columns.astype(str).str.lower()
                marketplace_data['pincode'] = 'National'
                marketplace_data['city'] = 'National'
                marketplace_data = marketplace_data.drop_duplicates(subset=['sku','channel_id','pincode','date'])
                
            
                grocery_data = grocery_data.drop_duplicates(subset=['channel_id','sku','pincode','date'])
                pincodes = tuple(set(grocery_data['pincode'].dropna().astype(int)))
                query = f"""
                    select 
                        city_name as city , pincode 
                    from icebergrest.entity.pincode_store_mapping
                        where pincode in {pincodes}
            
                """
                pincode_city_map = fetch_trino_data(query)
                pincode_city_map = pincode_city_map.drop_duplicates(subset=['pincode'])
                grocery_data = grocery_data.merge(pincode_city_map,on='pincode',how='left')
                
                
                base_data = pd.concat([marketplace_data,grocery_data])
                
                base_data.columns = base_data.columns.str.lower()
                
                base_data = fill_missing_all_groups(
                    base_data,
                    group_cols=['sku', 'channel_id', 'pincode'],
                    reference_date=today_date,
                    start_date=start_d  # or provide a fixed start_date if you want
                )
                base_data['discount'] = (base_data['mrp'] - base_data['price']) / base_data['mrp']
                base_data = pd.merge(base_data, master,on = ['sku','channel_id'], how ='inner')
                
        
        
        print(channel_map)
        return base_data,channel_map








class portfolio_maker:
    def __init__(self,portfolio):
        global test 
        self.brand_name = portfolio['portfolio']
        self.brands = portfolio['brands']
        self.sheet = portfolio['sheet']
        if test:
            self.mail_to = [get_env("TEST_TO_EMAIL", "test_to@example.com")]
            self.mail_cc = [get_env("TEST_CC_EMAIL", "test_cc@example.com")]
            self.phone_number = [number.strip() for number in get_env("TEST_PHONE_NUMBERS", "").split(",") if number.strip()]
        else:
            self.mail_to = portfolio['to']
            # self.mail_cc = portfolio['cc']
            self.mail_cc = (portfolio['cc'] if isinstance(portfolio['cc'], list) else [portfolio['cc']]) + UNIVERSAL_CC
            self.phone_number = ([portfolio['phone_number']] if isinstance(portfolio.get('phone_number'), str) and portfolio['phone_number'].strip() else (portfolio['phone_number'] if isinstance(portfolio.get('phone_number'), list) else [])) + UNIVERSAL_PHONE


        self.excel_path = []
        self.screen_shot = []
        


    
    def create(self,base_data,channel_map):
        for sheet in self.sheet:
            sheet_name, brands = list(sheet.items())[0]
            path,insights = create_excel_report(sheet_name,brands,base_data,channel_map)
            print(path)
            i = 0
            if not pd.isna(path):
                drive_link_file = upload_to_drive(path, f"""{sheet_name} Portfolio Pricing and Availability Report {today_date.strftime('%d %b')}.xlsx""", FOLDER_ID)
                sc_path = screenshot(path,sheet_name +f'{i}'+end_date)
                i += 1
                self.screen_shot.append(sc_path)
                
                if drive_link_file:
                    drive_link_html = (
                            f'<a href="{drive_link_file}" target="_blank">'
                            f"this is Google Drive File link</a>"
                        )
                else:
                    drive_link_html = "File is attached in this email."

                mail(path,sc_path,self.brand_name,sheet_name, self.mail_to,self.mail_cc,insights,drive_link_html)
                if len(self.phone_number) >0:
                    send_whatsapp_alert(self.phone_number,f"Hi all \nPlease find attached {sheet_name} Availability and Pricing Report\n " + markdown_to_whatsapp(insights) , sc_path)
            self.excel_path.append(path)
            print(self.excel_path)




class main:
    def __init__(self,master):
        self.master = master
        self.all_brands=[]
        self.base_data = pd.DataFrame()
        self.channel_map = pd.DataFrame()
        self.create_report(self.master)
        
    def create_report(self, master):

     # Ensure export directory exists (SAFE even if already exists)
        base_export_dir = Path(base_export_path)
        base_export_dir.mkdir(parents=True, exist_ok=True)

     # Collect all brands
        self.all_brands = []
        for portfolio in master:
            self.all_brands.extend(portfolio.get("brands", []))

        self.all_brands = sorted(set(self.all_brands))

     # Safe brand string for filenames
        brands_file_str = "ALL_BRANDS"

     # Build file paths SAFELY
        prev_file = base_export_dir / f"base_data_{brands_file_str}_{today_date - timedelta(1)}.csv"
        curr_file = base_export_dir / f"base_data_{brands_file_str}_{today_date}.csv"

     #  Get base data
        self.base_data, self.channel_map = get_base_data(
            self.all_brands,
            start_date,
            end_date,
            str(prev_file)
        )

     # Save CSV
        self.base_data.to_csv(curr_file, index=False)

     # Create portfolios
        for portfolio in master:
            maker = portfolio_maker(portfolio)
            maker.create(self.base_data, self.channel_map)

            
main(master)
# main.create_report(master)
