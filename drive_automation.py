import os
import io
import re
import json
import time
import zipfile
import httplib2
import pandas as pd
import base64
import pickle
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

# --- CONFIGURATION ---

# 1. AMAZON AUTOMATION (Original)
AMAZON_SOURCE_ID = "104ARgCkdAfalJQLO1_vIwAVmGwR-Yqul"
AMAZON_DEST_ID = "1HvxOOvh8kwMO1qHS1Vg5mI1sB2VlAA3g"

# 2. PRICING AUTOMATION
PRICING_SOURCE_ID = "1OLCSaeQTiBUKapL3_y-phslrmPDjULAy"
PRICING_DEST_ID = "1t1Rh5K3eLMh54xesHLNlIGIGmxEc36os"

# 3. ALL LISTING REPORT AUTOMATION (New)
LISTING_SOURCE_ID = "107U0aO9PbC-17Ni3qAJWEnxXmrVqa9vX"
LISTING_DEST_ID = "1_-EPg5_Pmqt7ZmYQf5El_0RowuKTKNj-"

SCOPES = ['https://www.googleapis.com/auth/drive']

# 🛑 SET TO FALSE FOR LIVE UPLOADS
DRY_RUN = False 

def get_drive_service():
    print("Authenticating with Google Drive via OAuth...")
    creds = None
    
    token_b64 = os.environ.get("GOOGLE_TOKEN_PICKLE_B64")
    
    if token_b64:
        print("Using OAuth token from Environment Variable...")
        creds = pickle.loads(base64.b64decode(token_b64))
        if not creds.valid:
            if creds.expired and creds.refresh_token:
                print("Token expired, refreshing...")
                creds.refresh(Request())
    else:
        if os.path.exists('token.pickle'):
            print("Using local token.pickle file...")
            with open('token.pickle', 'rb') as token:
                creds = pickle.load(token)
            if not creds.valid:
                if creds.expired and creds.refresh_token:
                    print("Token expired, refreshing...")
                    creds.refresh(Request())
        else:
            raise ValueError("❌ No OAuth token found! Please run generate_token.py first.")

    return build('drive', 'v3', credentials=creds)

def execute_resumable(request, max_attempts=6):
    response = None
    attempt = 0
    while response is None:
        try:
            status, response = request.next_chunk(num_retries=5)
            if status:
                print(f"   Upload progress: {int(status.progress() * 100)}%")
        except (OSError, httplib2.HttpLib2Error) as e:
            attempt += 1
            if attempt > max_attempts:
                raise
            wait = min(2 ** attempt, 30)
            print(f"⚠️ Connection problem ({type(e).__name__}); retry {attempt}/{max_attempts} in {wait}s...")
            time.sleep(wait)
    return response

def get_latest_file(service, folder_id, file_type="amazon", specific_file_name=None):
    """
    Fetches the specific file requested by Apps Script, or the newest matching file in the folder.
    file_type options: 'amazon' (.xlsb), 'pricing' (.xlsb/.xlsx/GSheet), 'listing' (.zip)
    """
    if file_type == "pricing":
        query = f"'{folder_id}' in parents and (name contains '.xlsb' or name contains '.xlsx' or mimeType='application/vnd.google-apps.spreadsheet') and trashed=false"
    elif file_type == "listing":
        query = f"'{folder_id}' in parents and name contains '.zip' and trashed=false"
    else:
        query = f"'{folder_id}' in parents and name contains '.xlsb' and trashed=false"
        
    if specific_file_name:
        safe_name = specific_file_name.replace("'", "\\'")
        query += f" and name = '{safe_name}'"
        print(f"🔍 Looking for specific file: {specific_file_name}")
        
    results = service.files().list(
        q=query,
        orderBy="modifiedTime desc",
        pageSize=1,
        fields="files(id, name, modifiedTime, mimeType)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True
    ).execute()
    
    files = results.get('files', [])
    return files[0] if files else None

def handle_upload(service, dest_folder_id, new_name, csv_bytes):
    print("Checking Destination Folder for existing files...")
    
    dest_results = service.files().list(
        q=f"'{dest_folder_id}' in parents and trashed=false",
        orderBy="modifiedTime desc",
        fields="files(id, name)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True
    ).execute()
    old_files = dest_results.get('files', [])

    if DRY_RUN:
        print(f"[DRY RUN] Would have CREATED a brand new file: {new_name}")
        for f in old_files:
            print(f"[DRY RUN] Would have TRASHED old file: {f['name']}")
        return

    media = MediaIoBaseUpload(
        io.BytesIO(csv_bytes),
        mimetype='text/csv',
        chunksize=8 * 1024 * 1024,
        resumable=True
    )

    print(f"Uploading NEW file: '{new_name}'...")
    execute_resumable(service.files().create(
        body={'name': new_name, 'parents': [dest_folder_id]},
        media_body=media,
        fields='id',
        supportsAllDrives=True
    ))
    print(f"✅ Successfully uploaded: {new_name}")

    # 🧹 CLEANUP: Trash all old files
    if old_files:
        for old_file in old_files:
            try:
                service.files().update(
                    fileId=old_file['id'],
                    body={'trashed': True},
                    supportsAllDrives=True
                ).execute()
                print(f"🗑️ Moved to Trash: {old_file['name']}")
            except Exception as e:
                print(f"⚠️ FAILED to trash {old_file['name']}: {e}")


# ==========================================
# AUTOMATION 1: AMAZON ORDER DATA
# ==========================================
def process_amazon_automation(service, specific_file_name=None):
    print("\n" + "="*50)
    print("🛒 RUNNING AUTOMATION 1: AMAZON ORDER DATA")
    print("="*50)
    
    latest_file = get_latest_file(service, AMAZON_SOURCE_ID, file_type="amazon", specific_file_name=specific_file_name)
    if not latest_file:
        print("❌ No matching .xlsb files found in Amazon Source folder.")
        return

    file_id = latest_file['id']
    print(f"✅ Processing file: {latest_file['name']}")

    print("Downloading file...")
    request = service.files().get_media(fileId=file_id, supportsAllDrives=True)
    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, request)
    done = False
    while done is False:
        status, done = downloader.next_chunk()
    fh.seek(0)

    print("Parsing Excel data...")
    try:
        raw_df = pd.read_excel(fh, sheet_name=0, engine='calamine', header=None, nrows=20)
        header_row_idx = None
        for i in range(len(raw_df)):
            row_vals = [str(val).strip().lower() for val in raw_df.iloc[i].values]
            if "date" in row_vals and ("brand" in row_vals or "sku" in row_vals):
                header_row_idx = i
                break

        if header_row_idx is None:
            header_row_idx = 0

        fh.seek(0)
        df = pd.read_excel(fh, sheet_name=0, engine='calamine', header=header_row_idx)
        print(f"✅ Found headers on row {header_row_idx + 1}.")
    except Exception as e:
        print(f"❌ Error reading Excel: {e}")
        return

    required_columns = [
        "Date", "BRAND", "amazon-order-id", "fulfillment-channel",
        "sku", "asin", "quantity", "item-price", "Fulfillment"
    ]
    actual_cols = {str(c).strip().lower(): c for c in df.columns}
    filtered_df = pd.DataFrame()

    for req_col in required_columns:
        if req_col in df.columns:
            filtered_df[req_col] = df[req_col]
        elif req_col.lower() in actual_cols:
            filtered_df[req_col] = df[actual_cols[req_col.lower()]]
        else:
            filtered_df[req_col] = ""

    print(f"✅ Filtered data! Shape: {filtered_df.shape[0]} rows, {filtered_df.shape[1]} columns.")

    csv_buffer = io.StringIO()
    filtered_df.to_csv(csv_buffer, index=False)
    csv_bytes = csv_buffer.getvalue().encode('utf-8')

    new_name = re.sub(r'\.xlsb$', ' - Extracted.csv', latest_file['name'], flags=re.IGNORECASE)
    print(f"📁 Target file name: {new_name}")

    handle_upload(service, AMAZON_DEST_ID, new_name, csv_bytes)


# ==========================================
# AUTOMATION 2: PRICING TEAM DATA
# ==========================================
def process_pricing_automation(service, specific_file_name=None):
    print("\n" + "="*50)
    print("🏷️ RUNNING AUTOMATION 2: PRICING TEAM DATA")
    print("="*50)
    
    latest_file = get_latest_file(service, PRICING_SOURCE_ID, file_type="pricing", specific_file_name=specific_file_name)
    if not latest_file:
        print("❌ No matching spreadsheet files found in Pricing Source folder (AE Export).")
        return

    file_id = latest_file['id']
    original_name = latest_file['name']
    mime_type = latest_file['mimeType']
    
    print(f"✅ Processing file: {original_name}")
    print(f"   (Uploaded/Modified: {latest_file['modifiedTime']})")

    print("Downloading file...")
    fh = io.BytesIO()
    
    if mime_type == 'application/vnd.google-apps.spreadsheet':
        print("   (Google Sheet detected. Exporting to .xlsx format...)")
        request = service.files().export_media(
            fileId=file_id, 
            mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
    else:
        request = service.files().get_media(fileId=file_id, supportsAllDrives=True)

    downloader = MediaIoBaseDownload(fh, request)
    done = False
    while done is False:
        status, done = downloader.next_chunk()
    fh.seek(0)

    print("Parsing Excel data...")
    try:
        df = pd.read_excel(fh, sheet_name=0, engine='calamine')
        df.columns = [str(c).strip().upper() for c in df.columns]
        print(f"✅ Successfully read file with {len(df)} rows.")
    except Exception as e:
        print(f"❌ Error reading Excel: {e}")
        return

    required_columns = [
        "SKU", "ITEM_ID", "COST", "MIN_PRICE", "MAX_PRICE", 
        "CURRENT_PRICE", "MANUAL_PRICE", "STRATEGY_ID", 
        "BUYBOX_PRICE", "BUYBOX_WINNER"
    ]
    filtered_df = pd.DataFrame()

    for req_col in required_columns:
        if req_col in df.columns:
            filtered_df[req_col] = df[req_col]
        else:
            filtered_df[req_col] = ""

    filtered_df = filtered_df.fillna("")
    print(f"✅ Filtered data! Shape: {filtered_df.shape[0]} rows, {filtered_df.shape[1]} columns.")

    csv_buffer = io.StringIO()
    filtered_df.to_csv(csv_buffer, index=False)
    csv_bytes = csv_buffer.getvalue().encode('utf-8')

    if mime_type == 'application/vnd.google-apps.spreadsheet':
        base_name = original_name
    else:
        base_name = re.sub(r'\.(xlsb|xlsx)$', '', original_name, flags=re.IGNORECASE)
        
    new_name = f"{base_name}_Trimmed.csv"
    print(f"📁 Target file name: {new_name}")

    handle_upload(service, PRICING_DEST_ID, new_name, csv_bytes)


# ==========================================
# AUTOMATION 3: ALL LISTING REPORT (ZIP)
# ==========================================
def extract_sku_qty_from_df(df):
    """Helper to safely extract seller-sku and quantity regardless of casing/whitespace."""
    actual_cols = {str(c).strip().lower(): c for c in df.columns}
    out_df = pd.DataFrame()
    
    for req_col in ["seller-sku", "quantity"]:
        if req_col in actual_cols:
            out_df[req_col] = df[actual_cols[req_col]]
        else:
            raise KeyError(f"Missing required column '{req_col}'. Found columns: {list(df.columns)}")
            
    out_df = out_df.dropna(subset=["seller-sku"])
    return out_df

def process_listing_automation(service, specific_file_name=None):
    print("\n" + "="*50)
    print("📦 RUNNING AUTOMATION 3: ALL LISTING REPORT (ZIP)")
    print("="*50)
    
    latest_file = get_latest_file(service, LISTING_SOURCE_ID, file_type="listing", specific_file_name=specific_file_name)
    if not latest_file:
        print("❌ No matching .zip files found in All Listing Source folder.")
        return

    file_id = latest_file['id']
    original_name = latest_file['name']
    print(f"✅ Processing ZIP file: {original_name}")

    print("Downloading ZIP file...")
    request = service.files().get_media(fileId=file_id, supportsAllDrives=True)
    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, request, chunksize=16 * 1024 * 1024)
    done = False
    while done is False:
        status, done = downloader.next_chunk()
        if status:
            print(f"   Download progress: {int(status.progress() * 100)}%")
    fh.seek(0)

    merged_dfs = []

    try:
        with zipfile.ZipFile(fh, 'r') as z:
            valid_files = [
                f for f in z.namelist() 
                if not f.startswith('__MACOSX') and not f.endswith('/') and not os.path.basename(f).startswith('.')
            ]
            print(f"📂 Files found inside ZIP: {valid_files}")

            for inner_name in valid_files:
                lower_name = inner_name.lower()
                with z.open(inner_name) as inner_file:
                    if lower_name.endswith(('.xlsx', '.xls', '.xlsb')):
                        excel_bytes = io.BytesIO(inner_file.read())
                        sheets_dict = pd.read_excel(excel_bytes, sheet_name=None, engine='calamine')
                        for sheet_name, sheet_df in sheets_dict.items():
                            print(f"   📄 Reading Excel '{inner_name}' -> Sheet '{sheet_name}' ({len(sheet_df)} rows)")
                            merged_dfs.append(extract_sku_qty_from_df(sheet_df))
                            
                    elif lower_name.endswith(('.txt', '.tsv', '.csv')):
                        raw_bytes = inner_file.read()
                        sep = '\t' if lower_name.endswith(('.txt', '.tsv')) else ','
                        df = pd.read_csv(io.BytesIO(raw_bytes), sep=sep, low_memory=False)
                        print(f"   📄 Reading Text/CSV '{inner_name}' ({len(df)} rows)")
                        merged_dfs.append(extract_sku_qty_from_df(df))

    except Exception as e:
        print(f"❌ Error extracting/parsing ZIP contents: {e}")
        return

    if not merged_dfs:
        print("❌ No valid data extracted from the ZIP archive.")
        return

    final_df = pd.concat(merged_dfs, ignore_index=True)
    final_df['quantity'] = pd.to_numeric(final_df['quantity'], errors='coerce').fillna(0).astype(int)
    
    print(f"✅ Merged data! Total rows: {len(final_df)}, Columns: {list(final_df.columns)}")

    csv_buffer = io.StringIO()
    final_df.to_csv(csv_buffer, index=False)
    csv_bytes = csv_buffer.getvalue().encode('utf-8')

    # Extract timestamp portion from "All+Listings+Report_12-07-2026 0215AM EST.zip"
    base_name = re.sub(r'\.zip$', '', original_name, flags=re.IGNORECASE)
    date_part = re.sub(r'^All[\+\s_]Listings[\+\s_]Report_', '', base_name, flags=re.IGNORECASE)
    new_name = f"Active_Listings_Report_US_{date_part}.csv"
    
    print(f"📁 Target file name: {new_name}")

    handle_upload(service, LISTING_DEST_ID, new_name, csv_bytes)


# ==========================================
# MAIN EXECUTION
# ==========================================
SCRIPT_VERSION = "v23-complete-targeted-listing"

if __name__ == "__main__":
    print(f"Script version: {SCRIPT_VERSION}")
    service = get_drive_service()
    
    # 1. Check if GitHub sent a specific folder and/or file to process
    target_file = os.environ.get("INPUT_FILE_NAME", "").strip()
    target_folder_id = os.environ.get("INPUT_FOLDER_ID", "").strip()
    
    if target_folder_id:
        print(f"🚀 Triggered for folder ID: {target_folder_id} (File: {target_file or 'Latest'})")
        specific_file = target_file if target_file else None
        
        if target_folder_id == AMAZON_SOURCE_ID:
            process_amazon_automation(service, specific_file_name=specific_file)
        elif target_folder_id == PRICING_SOURCE_ID:
            process_pricing_automation(service, specific_file_name=specific_file)
        elif target_folder_id == LISTING_SOURCE_ID:
            process_listing_automation(service, specific_file_name=specific_file)
        else:
            print(f"⚠️ Unknown folder ID received: {target_folder_id}")
    else:
        print("⏰ Triggered without folder ID. Running all default latest-file checks...")
        process_amazon_automation(service)
        process_pricing_automation(service)
        process_listing_automation(service)
        
    print("\n✅ All automations finished successfully!")
