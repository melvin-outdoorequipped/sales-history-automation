import os
import io
import re
import json
import time
import base64
import pickle
import openpyxl
from datetime import datetime
from zoneinfo import ZoneInfo
from playwright.sync_api import sync_playwright
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

# --- CONFIGURATION ---
TRACKER_SPREADSHEET_ID = "1aBOYH2ShWyW8ASamH23WAFdoi0NR8bIebsQGuAnU67A"
TRACKER_SHEET_NAME = "Copy of Task Masterlist - Operations"

LISTING_LOADER_FOLDER_ID = "1_v_AhjYeMMya5f0_OYJoPnv3nYeKZ0f5"
ADD_PRODUCT_FOLDER_ID = "1J_EXklQzEzfN9lv5478Lr6A2lP1DHtMp"
STATE_FILE_NAME = "_yara_po_processed_state.json"

YARA_BASE_URL = "https://yara.outdoorequippedservice.com"
LL_TOOL_URL = f"{YARA_BASE_URL}/tools/listing-loader-v2"
AP_TOOL_URL = f"{YARA_BASE_URL}/tools/add-product-v2"
DOWNLOADS_URL = f"{YARA_BASE_URL}/downloads?page=1&filter=&category=&status="

# Optional: Set AGENT_FILTER = "Melvin" to run only Melvin's POs, or "" to run ALL agents
AGENT_FILTER = os.environ.get("AGENT_FILTER", "").strip()

# US Eastern Time (handles EST/EDT automatically)
US_TZ = ZoneInfo("America/New_York")
REFRESH_WINDOW_HOURS = 3.0


def get_google_services():
    token_b64 = os.environ.get("GOOGLE_TOKEN_PICKLE_B64")
    if not token_b64:
        raise ValueError("❌ GOOGLE_TOKEN_PICKLE_B64 environment variable is missing!")

    creds = pickle.loads(base64.b64decode(token_b64))
    if not creds.valid and creds.expired and creds.refresh_token:
        creds.refresh(Request())

    drive_service = build("drive", "v3", credentials=creds)
    sheets_service = build("sheets", "v4", credentials=creds)
    return drive_service, sheets_service


def load_processed_state(drive_service):
    query = f"name='{STATE_FILE_NAME}' and '{LISTING_LOADER_FOLDER_ID}' in parents and trashed=false"
    res = drive_service.files().list(
        q=query,
        fields="files(id, name)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True
    ).execute()
    files = res.get("files", [])
    if not files:
        return None, {}
    file_id = files[0]["id"]
    raw = drive_service.files().get_media(fileId=file_id).execute().decode("utf-8")
    try:
        return file_id, json.loads(raw)
    except Exception:
        return file_id, {}


def save_processed_state(drive_service, file_id, state_dict):
    media = MediaIoBaseUpload(
        io.BytesIO(json.dumps(state_dict, indent=2).encode("utf-8")),
        mimetype="application/json"
    )
    if file_id:
        drive_service.files().update(
            fileId=file_id,
            media_body=media,
            supportsAllDrives=True
        ).execute()
        return file_id

    created = drive_service.files().create(
        body={"name": STATE_FILE_NAME, "parents": [LISTING_LOADER_FOLDER_ID]},
        media_body=media,
        fields="id",
        supportsAllDrives=True
    ).execute()
    return created.get("id")


def get_pending_tracker_tasks(sheets_service):
    """
    Reads Tracker Sheet:
    Col D (idx 3): Task
    Col E (idx 4): Brand
    Col F (idx 5): Date Assigned
    Col G (idx 6): Agent
    Col J (idx 9): Remarks
    Col L (idx 11): Status
    Col M (idx 12): Basecamp URL / ID

    Only returns open tasks assigned TODAY in US Eastern Time.
    """
    range_name = f"'{TRACKER_SHEET_NAME}'!A2:M"
    result = sheets_service.spreadsheets().values().get(
        spreadsheetId=TRACKER_SPREADSHEET_ID,
        range=range_name
    ).execute()
    rows = result.get("values", [])

    now_us = datetime.now(US_TZ)
    today_formats = (
        now_us.strftime("%Y-%m-%d"),                     # e.g. 2026-12-17
        now_us.strftime("%m/%d/%Y"),                     # e.g. 12/17/2026
        f"{now_us.month}/{now_us.day}/{now_us.year}",    # e.g. 12/17/2026 (no leading zeros)
    )

    tasks = []
    for idx, row in enumerate(rows, start=2):
        def col(i):
            return str(row[i]).strip() if len(row) > i and row[i] is not None else ""

        task_type = col(3)
        brand = col(4)
        date_assigned = col(5)  # Col F: Date Assigned
        agent = col(6) or "Unassigned"
        remarks = col(9)
        status = col(11).lower()
        bc_url = col(12)

        if not bc_url or "basecamp.com" not in bc_url:
            continue
        if "complete" in status or "cancel" in status:
            continue
        if date_assigned not in today_formats:
            continue
        if AGENT_FILTER and AGENT_FILTER.lower() not in agent.lower():
            continue

        todo_match = re.search(r"/todos/(\d+)", bc_url)
        todo_id = todo_match.group(1) if todo_match else str(idx)

        tasks.append({
            "row_num": idx,
            "todo_id": todo_id,
            "bc_url": bc_url,
            "agent": agent,
            "brand": brand or "UnknownBrand",
            "date_assigned": date_assigned,
            "task_type": task_type,
            "remarks": remarks,
        })
    return tasks


def col_letter_to_index(col_str):
    """Converts Excel column letters like 'KW' or 'H' to 0-based index."""
    col_str = col_str.strip().upper()
    exp = 0
    col_num = 0
    for char in reversed(col_str):
        col_num += (ord(char) - ord("A") + 1) * (26 ** exp)
        exp += 1
    return col_num - 1


def extract_upcs_from_dd(xlsx_path, target_col_letter):
    """
    Finds the 'UPC' header row and extracts all UPCs where target_col_letter has > 0 or non-empty value.
    """
    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    target_idx = col_letter_to_index(target_col_letter)
    extracted_upcs = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        upc_idx = None
        header_row_num = None

        for r_idx, row in enumerate(ws.iter_rows(max_row=25, values_only=True), start=1):
            if not row:
                continue
            for c_idx, val in enumerate(row):
                if val is not None and str(val).strip().upper() in ("UPC", "UPC CODE", "UPC/EAN"):
                    upc_idx = c_idx
                    header_row_num = r_idx
                    break
            if upc_idx is not None:
                break

        if upc_idx is None:
            continue

        for row in ws.iter_rows(min_row=header_row_num + 1, values_only=True):
            if not row or len(row) <= max(upc_idx, target_idx):
                continue
            raw_upc = row[upc_idx]
            flag_val = row[target_idx]

            if raw_upc is None or flag_val is None:
                continue

            flag_str = str(flag_val).strip()
            if not flag_str or flag_str in ("0", "0.0", "-", "N/A", "FALSE", "False"):
                continue
            try:
                if float(flag_str) <= 0:
                    continue
            except ValueError:
                pass

            upc_clean = re.sub(r"\.0$", "", str(raw_upc).strip())
            if upc_clean and upc_clean not in extracted_upcs:
                extracted_upcs.append(upc_clean)

        if extracted_upcs:
            break

    wb.close()
    return extracted_upcs


def parse_basecamp_po_details(page, task):
    """
    Opens Basecamp To-do URL, extracts Column Letter, PO #, and downloads the DD .xlsx file.
    """
    print(f"🌐 Opening Basecamp To-do for [{task['agent']}] ({task['brand']}): {task['bc_url']}")
    page.goto(task["bc_url"], wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(3000)

    if page.locator("input[type='password'], input#username").count() > 0:
        bc_email = os.environ.get("BASECAMP_EMAIL", "").strip()
        bc_pass = os.environ.get("BASECAMP_PASSWORD", "").strip()
        if not bc_email or not bc_pass:
            raise ValueError("❌ BASECAMP_EMAIL / BASECAMP_PASSWORD secrets are missing!")
        page.locator("input[type='email'], input#username, input[type='text']").first.fill(bc_email)
        if page.locator("input[type='password']").count() == 0:
            page.locator("button[type='submit'], input[type='submit']").first.click()
            page.locator("input[type='password']").wait_for(state="visible", timeout=20000)
        page.locator("input[type='password']").first.fill(bc_pass)
        page.locator("button[type='submit'], input[type='submit']").first.click()
        page.wait_for_timeout(4000)

    body_text = page.locator("body").inner_text()

    col_matches = re.findall(r"\bColumn\s+([A-Z]{1,3})\b", body_text, flags=re.IGNORECASE)
    if not col_matches and task["remarks"]:
        col_matches = re.findall(r"\bColumn\s+([A-Z]{1,3})\b", task["remarks"], flags=re.IGNORECASE)
    if not col_matches:
        print(f"⚠️ No target column found in Basecamp thread for {task['todo_id']}. Skipping.")
        return None

    target_col = col_matches[-1].upper()

    po_matches = re.findall(r"\bPO\s*#?:?\s*([A-Z0-9_-]{5,})\b", body_text, flags=re.IGNORECASE)
    po_number = po_matches[-1].upper() if po_matches else f"TODO-{task['todo_id']}"

    xlsx_links = page.locator("a[href*='.xlsx' i], a:has-text('.xlsx'), a:has-text('Download')")
    dd_path = None
    count = xlsx_links.count()
    for i in range(count - 1, -1, -1):
        link = xlsx_links.nth(i)
        parent_txt = link.locator("..").inner_text()
        if ".xlsx" in parent_txt.lower() or ".xlsx" in (link.get_attribute("href") or "").lower():
            with page.expect_download(timeout=120000) as dl_info:
                link.click(force=True)
            dl = dl_info.value
            dd_path = f"/tmp/{dl.suggested_filename}"
            dl.save_as(dd_path)
            print(f"📥 Downloaded DD file: {dl.suggested_filename} (Target Column: {target_col}, PO: {po_number})")
            break

    if not dd_path:
        print(f"⚠️ No .xlsx DD attachment found on Basecamp thread {task['todo_id']}. Skipping.")
        return None

    return {
        "target_col": target_col,
        "po_number": po_number,
        "dd_path": dd_path,
    }


def login_yara_if_needed(page):
    email = os.environ.get("YARA_EMAIL", "").strip()
    password = os.environ.get("YARA_PASSWORD", "").strip()
    page.goto(LL_TOOL_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(2000)
    if page.locator("input[type='password']").count() > 0:
        print("🔐 Signing into YARA...")
        page.locator("input[type='email'], input[name='email'], input[type='text']").first.fill(email)
        page.locator("input[type='password']").first.fill(password)
        page.locator("button[type='submit'], button:has-text('Sign In'), button:has-text('Login')").first.click()
        page.locator("input[type='password']").wait_for(state="detached", timeout=30000)
        page.wait_for_timeout(1500)


def submit_yara_upc_tool(page, tool_url, tool_label, import_name, upc_list):
    print(f"🚀 Submitting to {tool_label} | Import Name: '{import_name}' | UPCs: {len(upc_list)}")
    page.goto(tool_url, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(2000)

    import_input = page.locator("input[placeholder*='Import' i], input[type='text']").first
    import_input.fill(import_name)

    selects = page.locator("select")
    if selects.count() > 0:
        selects.first.select_option(label="UPC")

    textarea = page.locator("textarea").first
    textarea.fill("\n".join(upc_list))

    page.locator("button:has-text('Submit'), button[type='submit']").first.click()
    page.wait_for_timeout(4000)


def wait_and_download_yara_batch(page, import_name):
    page.goto(DOWNLOADS_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_timeout(3000)

    max_wait = 900
    elapsed = 0
    while elapsed < max_wait:
        row = page.locator("tr, [role='row'], div").filter(has_text=import_name).filter(
            has_text=re.compile(r"(Completed|Processing|Pending|Queued|Failed|Error)", re.IGNORECASE)
        ).last

        if row.count() > 0:
            txt = row.inner_text()
            if "Completed" in txt:
                clickable = row.locator("a, button, [role='button']")
                btn = clickable.last if clickable.count() > 0 else row.locator("svg").last
                with page.expect_download(timeout=120000) as dl_info:
                    btn.click(force=True)
                dl = dl_info.value
                local_path = f"/tmp/{dl.suggested_filename}"
                dl.save_as(local_path)
                return local_path, dl.suggested_filename
            elif "Failed" in txt or "Error" in txt:
                raise RuntimeError(f"❌ YARA batch failed for '{import_name}': {txt}")

        time.sleep(15)
        elapsed += 15
        page.reload(wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(2000)

    raise TimeoutError(f"❌ Timed out waiting for YARA batch: {import_name}")


def upload_labeled_file_to_drive(drive_service, local_path, folder_id, labeled_name):
    with open(local_path, "rb") as f:
        data = f.read()

    mimetype = (
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        if labeled_name.lower().endswith(".xlsx")
        else "text/csv"
    )
    media = MediaIoBaseUpload(io.BytesIO(data), mimetype=mimetype, chunksize=8 * 1024 * 1024, resumable=True)

    escaped_name = labeled_name.replace("'", "\\'")
    query = f"name='{escaped_name}' and '{folder_id}' in parents and trashed=false"
    existing = drive_service.files().list(
        q=query,
        fields="files(id, name)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True
    ).execute().get("files", [])

    if existing:
        file_id = existing[0]["id"]
        drive_service.files().update(
            fileId=file_id,
            media_body=media,
            supportsAllDrives=True
        ).execute()
        print(f"🔄 Updated existing file in Drive Hub: {labeled_name}")
    else:
        drive_service.files().create(
            body={"name": labeled_name, "parents": [folder_id]},
            media_body=media,
            fields="id",
            supportsAllDrives=True
        ).execute()
        print(f"✅ Uploaded new file to Drive Hub: {labeled_name}")


def run_po_yara_pipeline():
    drive_service, sheets_service = get_google_services()
    state_file_id, processed_state = load_processed_state(drive_service)

    tasks = get_pending_tracker_tasks(sheets_service)
    print(f"📋 Found {len(tasks)} open Tracker tasks assigned today (ET).")
    if not tasks:
        return

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(accept_downloads=True, viewport={"width": 1440, "height": 900})
        page = context.new_page()

        login_yara_if_needed(page)

        for task in tasks:
            po_info = parse_basecamp_po_details(page, task)
            if not po_info:
                continue

            now_us = datetime.now(US_TZ)
            now_str = now_us.strftime("%Y-%m-%d %H:%M:%S")
            unique_key = f"{task['todo_id']}_{po_info['po_number']}_{po_info['target_col']}"

            if unique_key in processed_state:
                entry = processed_state[unique_key]
                first_seen_str = entry.get("first_seen_at") or entry.get("processed_at", "")
                first_seen_clean = re.sub(r"\s+[A-Z]{2,4}$", "", first_seen_str).strip()
                try:
                    first_seen = datetime.strptime(first_seen_clean, "%Y-%m-%d %H:%M:%S").replace(tzinfo=US_TZ)
                    hours_elapsed = (now_us - first_seen).total_seconds() / 3600.0
                except Exception:
                    hours_elapsed = 999.0

                if hours_elapsed >= REFRESH_WINDOW_HOURS:
                    print(f"⏭️ {unique_key} is past the {REFRESH_WINDOW_HOURS:.0f}-hour window ({hours_elapsed:.1f}h elapsed). Skipping.")
                    continue
                print(f"🔄 Re-running {unique_key} ({hours_elapsed:.1f}h / {REFRESH_WINDOW_HOURS:.0f}.0h refresh window).")
            else:
                print(f"🆕 New PO assigned today: {unique_key}. Running now.")

            upcs = extract_upcs_from_dd(po_info["dd_path"], po_info["target_col"])
            if not upcs:
                print(f"⚠️ 0 UPCs found in Column {po_info['target_col']} for {po_info['po_number']}.")
                continue

            base_label = f"{task['agent']} - {po_info['po_number']} - {task['brand']}"
            ll_import_name = f"{base_label} [LL]"
            ap_import_name = f"{base_label} [AP]"

            # 1. Run Listing Loader V2
            submit_yara_upc_tool(page, LL_TOOL_URL, "Listing Loader V2", ll_import_name, upcs)
            ll_path, ll_orig_name = wait_and_download_yara_batch(page, ll_import_name)
            upload_labeled_file_to_drive(
                drive_service,
                ll_path,
                LISTING_LOADER_FOLDER_ID,
                f"{base_label}_{ll_orig_name}"
            )

            # 2. Run Add Product V2 (Product ID Type = UPC)
            submit_yara_upc_tool(page, AP_TOOL_URL, "Add Product V2", ap_import_name, upcs)
            ap_path, ap_orig_name = wait_and_download_yara_batch(page, ap_import_name)
            upload_labeled_file_to_drive(
                drive_service,
                ap_path,
                ADD_PRODUCT_FOLDER_ID,
                f"{base_label}_{ap_orig_name}"
            )

            existing_first_seen = processed_state.get(unique_key, {}).get("first_seen_at", now_str)
            processed_state[unique_key] = {
                "agent": task["agent"],
                "po": po_info["po_number"],
                "column": po_info["target_col"],
                "upc_count": len(upcs),
                "date_assigned": task["date_assigned"],
                "first_seen_at": existing_first_seen,
                "processed_at": now_str
            }
            state_file_id = save_processed_state(drive_service, state_file_id, processed_state)

        browser.close()


if __name__ == "__main__":
    run_po_yara_pipeline()
