import os
import re
import time
from datetime import datetime
from zoneinfo import ZoneInfo

import openpyxl
from playwright.sync_api import sync_playwright
from google.oauth2.credentials import Credentials
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload

# ==============================================================================
# CONFIGURATION
# ==============================================================================
PHT = ZoneInfo("Asia/Manila")
TODAY_STR = datetime.now(PHT).strftime("%m/%d/%Y")

YARA_URL = "https://yara.example.com"          # Replace with your YARA URL
YARA_USER = os.getenv("YARA_USER", "")
YARA_PASS = os.getenv("YARA_PASS", "")

BASECAMP_USER = os.getenv("BASECAMP_USER", "")
BASECAMP_PASS = os.getenv("BASECAMP_PASS", "")

# Google Drive Settings
ROOT_DRIVE_FOLDER_ID = "YOUR_ROOT_DRIVE_FOLDER_ID"
GOOGLE_CREDS_FILE = "token.json"               # Or "service_account.json"
USE_SERVICE_ACCOUNT = False                    # Set True if using service_account.json

DOWNLOAD_DIR = "./downloads"
RESULTS_DIR = "./yara_results"
MAX_TASKS = 15

# Filtering Rules
SKIP_TASK_KEYWORDS = ["ll result", "listing loader"]
EXCLUDED_FILE_KEYWORDS = ["masterlist", "ll result", "listing loader"]


# ==============================================================================
# 1. GOOGLE DRIVE AUTH & UPLOAD HELPERS
# ==============================================================================
def get_drive_service():
    scopes = ["https://www.googleapis.com/auth/drive"]
    if USE_SERVICE_ACCOUNT:
        creds = service_account.Credentials.from_service_account_file(
            GOOGLE_CREDS_FILE, scopes=scopes
        )
    else:
        creds = Credentials.from_authorized_user_file(GOOGLE_CREDS_FILE, scopes)
    return build("drive", "v3", credentials=creds)


def get_or_create_drive_folder(drive_service, folder_name: str, parent_id: str) -> str:
    safe_name = folder_name.replace("'", "\\'")
    query = (
        f"name = '{safe_name}' and "
        f"'{parent_id}' in parents and "
        f"mimeType = 'application/vnd.google-apps.folder' and "
        f"trashed = false"
    )
    res = drive_service.files().list(q=query, fields="files(id, name)").execute()
    files = res.get("files", [])
    if files:
        return files[0]["id"]

    meta = {
        "name": folder_name,
        "mimeType": "application/vnd.google-apps.folder",
        "parents": [parent_id],
    }
    folder = drive_service.files().create(body=meta, fields="id").execute()
    print(f"📁 Created Drive folder: {folder_name}")
    return folder["id"]


def upload_results_to_drive(drive_service, file_paths: dict, brand: str, po: str):
    """
    Uploads downloaded LL and AP result files to:
    ROOT_DRIVE_FOLDER_ID -> Brand Folder -> PO Folder
    """
    brand_folder_id = get_or_create_drive_folder(drive_service, brand, ROOT_DRIVE_FOLDER_ID)
    po_folder_id = get_or_create_drive_folder(drive_service, po, brand_folder_id)

    for imp_name, local_path in file_paths.items():
        fname = os.path.basename(local_path)
        meta = {"name": fname, "parents": [po_folder_id]}
        media = MediaFileUpload(local_path, resumable=True)
        uploaded = (
            drive_service.files()
            .create(body=meta, media_body=media, fields="id, webViewLink")
            .execute()
        )
        print(f"☁️ Uploaded [{imp_name}] to Drive ({brand}/{po}): {fname} -> {uploaded.get('webViewLink')}")


# ==============================================================================
# 2. TRACKER & BASECAMP PARSING HELPERS
# ==============================================================================
def should_skip_task(task_title: str, task_notes: str = "") -> bool:
    text = f"{task_title} {task_notes}".lower()
    return any(kw in text for kw in SKIP_TASK_KEYWORDS)


def extract_dd_from_basecamp(page, bc_url: str, download_dir: str):
    """
    Opens the Basecamp To-do, finds the specific post/comment block defining
    'Column X' and 'PO# ...', and downloads the attached DD Excel file
    while ignoring Masterlist / LL files.
    """
    page.goto(bc_url, wait_until="networkidle")

    # Locate all post/comment blocks in Basecamp
    blocks = page.locator(".todo__details, .recording-content, .comment__content, .formatted_content, article")
    count = blocks.count()

    for i in range(count):
        block = blocks.nth(i)
        text = block.inner_text()

        col_match = re.search(r"Column\s*[:#]?\s*([A-Z]{1,3})\b", text, re.IGNORECASE)
        po_match = re.search(r"PO\s*#?\s*[:\-]?\s*([A-Za-z0-9\-_]+)", text, re.IGNORECASE)

        if not col_match:
            continue

        target_col = col_match.group(1).upper()
        po_num = po_match.group(1).upper() if po_match else "UNKNOWN_PO"

        # Search attachments strictly inside THIS message block
        attachments = block.locator("a[href*='download'], a[href*='/blobs/'], .attachment a")
        att_count = attachments.count()

        valid_candidates = []
        for j in range(att_count):
            att = attachments.nth(j)
            parent_text = att.locator("..").inner_text()
            combined = f"{att.inner_text()} {parent_text}"

            fn_match = re.search(r"([\w\s\.\-\(\)#]+\.xlsx?)", combined, re.IGNORECASE)
            file_name = fn_match.group(1).strip() if fn_match else ""

            if not file_name:
                continue

            # Exclude Masterlist, LL Result, Listing Loader
            if any(bad in file_name.lower() for bad in EXCLUDED_FILE_KEYWORDS):
                continue

            valid_candidates.append((file_name, att))

        if valid_candidates:
            # Prioritize files explicitly containing 'DD' (e.g., 'Full DD')
            dd_matches = [c for c in valid_candidates if "dd" in c[0].lower()]
            chosen_name, chosen_locator = dd_matches[0] if dd_matches else valid_candidates[0]

            with page.expect_download() as dl_info:
                chosen_locator.click()

            download = dl_info.value
            save_path = os.path.join(download_dir, chosen_name)
            download.save_as(save_path)

            print(f"📥 Downloaded DD file: {chosen_name} (Target Column: {target_col}, PO: {po_num})")
            return {
                "file_path": save_path,
                "file_name": chosen_name,
                "column": target_col,
                "po": po_num,
            }

    return None


# ==============================================================================
# 3. EXCEL UPC EXTRACTION
# ==============================================================================
def extract_upcs_from_excel(file_path: str, target_col: str) -> list:
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active

    upcs = []
    col_idx = openpyxl.utils.column_index_from_string(target_col)

    # Scan rows for valid numeric UPCs (10–14 digits) where quantity/flag exists in target_col
    # Adjust 'upc_col_idx' if your DD sheets always store UPCs in a fixed column (e.g., Col A or B)
    upc_col_idx = None
    for row in ws.iter_rows(min_row=1, max_row=15):
        for cell in row:
            val = str(cell.value or "").strip().lower()
            if val in ("upc", "upc code", "barcode", "ean"):
                upc_col_idx = cell.column
                break
        if upc_col_idx:
            break

    if not upc_col_idx:
        upc_col_idx = 1  # Fallback to Column A

    for r in range(2, ws.max_row + 1):
        flag_val = ws.cell(row=r, column=col_idx).value
        if flag_val is not None and str(flag_val).strip() not in ("", "0", "0.0"):
            raw_upc = str(ws.cell(row=r, column=upc_col_idx).value or "").strip()
            clean_upc = re.sub(r"\.0$", "", raw_upc)
            if clean_upc.isdigit() and len(clean_upc) >= 10:
                upcs.append(clean_upc)

    return list(dict.fromkeys(upcs))  # Deduplicate while preserving order


# ==============================================================================
# 4. YARA SUBMISSION & RESULT DOWNLOAD
# ==============================================================================
def submit_to_yara(page, po_num: str, upcs: list):
    """
    Submits UPCs to Listing Loader V2 and Add Product V2 in YARA.
    Update the selectors below to match your YARA form inputs.
    """
    ll_name = f"LL-{po_num}"
    ap_name = f"AP-{po_num}"
    upc_blob = "\n".join(upcs)

    # --- Submit Listing Loader V2 ---
    print(f"🚀 Submitting to Listing Loader V2 | Import Name: '{ll_name}' | UPCs: {len(upcs)}")
    page.goto(f"{YARA_URL}/listing-loader-v2", wait_until="networkidle")
    page.fill("input[name='import_name']", ll_name)
    page.fill("textarea[name='upcs']", upc_blob)
    page.click("button[type='submit']")
    page.wait_for_load_state("networkidle")

    # --- Submit Add Product V2 ---
    print(f"🚀 Submitting to Add Product V2 | Import Name: '{ap_name}' | UPCs: {len(upcs)}")
    page.goto(f"{YARA_URL}/add-product-v2", wait_until="networkidle")
    page.fill("input[name='import_name']", ap_name)
    page.fill("textarea[name='upcs']", upc_blob)
    page.click("button[type='submit']")
    page.wait_for_load_state("networkidle")

    return [ll_name, ap_name]


def wait_and_download_yara_results(page, import_names: list, results_dir: str, timeout: int = 300) -> dict:
    """
    Polls the YARA Import History table until both LL-{PO} and AP-{PO}
    reach 'Completed', then clicks the download action and saves each file.
    """
    os.makedirs(results_dir, exist_ok=True)
    pending = set(import_names)
    downloaded_files = {}
    start_time = time.time()

    print(f"⏳ Waiting for YARA imports to complete: {', '.join(pending)}")

    while pending and (time.time() - start_time) < timeout:
        page.goto(f"{YARA_URL}/imports", wait_until="networkidle")
        rows = page.locator("table tbody tr")

        for i in range(rows.count()):
            row = rows.nth(i)
            row_text = row.inner_text()

            for imp_name in list(pending):
                if imp_name in row_text and "Completed" in row_text:
                    print(f"✅ {imp_name} Completed! Downloading result file...")
                    with page.expect_download() as dl_info:
                        row.locator("td:last-child a, td:last-child button").first.click()

                    download = dl_info.value
                    out_name = f"{imp_name}_{download.suggested_filename}"
                    save_path = os.path.join(results_dir, out_name)
                    download.save_as(save_path)

                    print(f"📥 Saved YARA result: {save_path}")
                    downloaded_files[imp_name] = save_path
                    pending.remove(imp_name)

        if pending:
            time.sleep(5)

    if pending:
        print(f"⚠️ Timed out waiting for YARA results: {', '.join(pending)}")

    return downloaded_files


# ==============================================================================
# 5. MAIN EXECUTION PIPELINE
# ==============================================================================
def run_pipeline(tracker_tasks: list):
    os.makedirs(DOWNLOAD_DIR, exist_ok=True)
    os.makedirs(RESULTS_DIR, exist_ok=True)

    print(f"📅 Today's Date (PHT): {TODAY_STR}")
    drive_service = get_drive_service()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(accept_downloads=True)
        bc_page = context.new_page()
        yara_page = context.new_page()

        # NOTE: Insert your existing YARA & Basecamp login calls here
        # login_yara(yara_page, YARA_USER, YARA_PASS)
        # login_basecamp(bc_page, BASECAMP_USER, BASECAMP_PASS)

        inspected = 0
        for task in tracker_tasks:
            if inspected >= MAX_TASKS:
                break

            title = task.get("title", "")
            brand = task.get("brand", "Unknown Brand")
            assignee = task.get("assignee", "")
            assigned_date = task.get("assigned_date", "")
            due_date = task.get("due_date", "")
            bc_url = task.get("basecamp_url", "")

            # Step 1: Skip LL Result & Listing Loader tasks
            if should_skip_task(title):
                print(f"⏭️ Skipping non-DD task: {title}")
                continue

            inspected += 1
            print(
                f"🌐 Opening Basecamp To-do for [{assignee}] ({brand}) | "
                f"Assigned: {assigned_date} | Due: {due_date} -> {bc_url}"
            )

            # Step 2: Find DD attachment inside the matching Column/PO message block
            dd_data = extract_dd_from_basecamp(bc_page, bc_url, DOWNLOAD_DIR)
            if not dd_data:
                print(f"⚠️ No valid DD file / target column found in Basecamp thread for {bc_url}. Skipping.")
                continue

            # Step 3: Extract UPCs from target column
            upcs = extract_upcs_from_excel(dd_data["file_path"], dd_data["column"])
            if not upcs:
                print(f"⚠️ 0 UPCs found in Column {dd_data['column']} for {dd_data['po']}.")
                continue

            # Step 4: Submit to YARA (Listing Loader V2 & Add Product V2)
            import_names = submit_to_yara(yara_page, dd_data["po"], upcs)

            # Step 5: Wait for completion & download result files
            result_files = wait_and_download_yara_results(yara_page, import_names, RESULTS_DIR)

            # Step 6: Upload downloaded result files to Google Drive
            if result_files:
                upload_results_to_drive(drive_service, result_files, brand, dd_data["po"])

        browser.close()


if __name__ == "__main__":
    # Example task list structure fed from your Tracker sheet/scraper
    sample_tasks = [
        {
            "title": "Dovetail S27 PBs",
            "brand": "Dovetail Workwear",
            "assignee": "Mark Vincen",
            "assigned_date": "12/16/2026",
            "due_date": "1/1/2027",
            "basecamp_url": "https://3.basecamp.com/3354094/buckets/4749225/todos/10025423238",
        }
    ]
    run_pipeline(sample_tasks)
