import os
import io
import re
import csv
import json
import time
import random
import base64
import pickle
import hashlib
import openpyxl
import httplib2
from datetime import datetime
from urllib.parse import urlparse
from zoneinfo import ZoneInfo
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

# --- CONFIGURATION ---
TRACKER_SPREADSHEET_ID = "1aBOYH2ShWyW8ASamH23WAFdoi0NR8bIebsQGuAnU67A"
TRACKER_SHEET_NAME = "Copy of Task Masterlist - Operations"

LISTING_LOADER_FOLDER_ID = "1_v_AhjYeMMya5f0_OYJoPnv3nYeKZ0f5"
ADD_PRODUCT_FOLDER_ID = "1J_EXklQzEzfN9lv5478Lr6A2lP1DHtMp"
ALL_LISTING_FOLDER_ID = "1uUX2OBEJJXBz2m6bmXuI6fLVLlyVdM-E"

# Dedicated Drive folders for the 3 ASIN tools
GET_DIM_FOLDER_ID = "1eELoZYJRL3umGMgs2Ju4RDPtvRE_2KSS"
AMZ_PAGE_FOLDER_ID = "1w7usPGHfwyxNm_PVTOwQKF6Xicg2FkOj"
ASIN_CHECK_FOLDER_ID = "126Bx-B7Cvtk-2XosGCYsLSlWfTWTuV_D"

STATE_FILE_NAME = "_yara_po_processed_state.json"
SESSION_FILE_NAME = "_yara_basecamp_session.json"

YARA_BASE_URL = "https://yara.outdoorequippedservice.com"
LL_TOOL_URL = f"{YARA_BASE_URL}/tools/listing-loader-v2"
AP_TOOL_URL = f"{YARA_BASE_URL}/tools/add-product-v2"
GET_DIM_TOOL_URL = f"{YARA_BASE_URL}/tools/get-dimensions"
AMZ_PAGE_TOOL_URL = f"{YARA_BASE_URL}/tools/amazon-page"
ASIN_CHECK_TOOL_URL = f"{YARA_BASE_URL}/tools/asin-checker-lite-v2"
DOWNLOADS_URL = f"{YARA_BASE_URL}/downloads?page=1&filter=&category=&status="

# Optional: Set AGENT_FILTER = "Melvin" to run only Melvin's Assigned POs, or "" to run ALL agents
AGENT_FILTER = os.environ.get("AGENT_FILTER", "").strip()

# Run mode passed from GitHub Actions workflow_dispatch ("edit" or "refresh")
RUN_MODE = os.environ.get("RUN_MODE", "edit").strip().lower()

# Blocking YARA's Socket.io traffic can push the SPA into a reload loop (ERR_ABORTED / fill timeouts).
# Leave OFF unless you have proof you need it. Enable with YARA_BLOCK_SOCKETIO=1.
BLOCK_SOCKETIO = os.environ.get("YARA_BLOCK_SOCKETIO", "0").strip() == "1"

# Safety & Batch Settings
MAX_TASKS_PER_RUN = 15     # Hard cap per run to avoid burst traffic on Basecamp/YARA
MIN_DELAY_SEC = 1.5        # Safe human-like pause between Basecamp requests
MAX_DELAY_SEC = 3.0        # Safe human-like pause between Basecamp requests
REFRESH_WINDOW_HOURS = 3.0 # In "refresh" mode, re-run today's assigned POs for 3 hours, then skip unless UPCs change

# US Eastern Time (handles EST/EDT automatically)
US_TZ = ZoneInfo("America/New_York")

# Controls we must never click on YARA Downloads page: delete/trash, refresh/re-run, and view (eye) icon
DELETE_HINT = re.compile(
    r"delete|trash|remove|destroy|text-red|danger"
    r"|refresh|rotate|retry|rerun|re-run|reprocess|sync|redo"
    r"|lucide-eye|fa-eye|\beye\b|bi-eye",
    re.IGNORECASE,
)
DOWNLOAD_HINT = re.compile(r"download|export|\.csv|\.xlsx|file-down|arrow-down", re.IGNORECASE)


def human_pause(min_sec=MIN_DELAY_SEC, max_sec=MAX_DELAY_SEC):
    """Randomized delay to prevent bot/rate-limit flags."""
    time.sleep(random.uniform(min_sec, max_sec))


def dump_diagnostics(page, label):
    """Prints URL + body snippet and saves a screenshot to /tmp/yara_diag_<label>.png (uploaded by the workflow)."""
    slug = re.sub(r"[^A-Za-z0-9]+", "_", str(label)).strip("_")[:40] or "page"
    try:
        print(f"🧪 [{label}] Page URL: {page.url}")
    except Exception:
        pass
    try:
        snippet = page.locator("body").inner_text(timeout=5000)[:300]
        print(f"🧪 [{label}] Body snippet: {snippet!r}")
    except Exception:
        pass
    try:
        page.screenshot(path=f"/tmp/yara_diag_{slug}.png", timeout=10000)
        print(f"🧪 [{label}] Screenshot saved: /tmp/yara_diag_{slug}.png")
    except Exception:
        pass


def attach_yara_diagnostics(page):
    """Logs main-frame navigations (capped) and failed requests so reload loops are visible in the log."""
    nav = {"n": 0}
    failed = {"n": 0}

    def on_nav(frame):
        try:
            if frame == page.main_frame:
                nav["n"] += 1
                if nav["n"] <= 25:
                    print(f"🧭 YARA navigated #{nav['n']} -> {frame.url}")
        except Exception:
            pass

    def on_request_failed(req):
        try:
            failed["n"] += 1
            if failed["n"] <= 15:
                print(f"🚫 YARA request failed: {req.method} {req.url} ({req.failure})")
        except Exception:
            pass

    counters = {"console": 0, "http": 0}

    def on_console(msg):
        try:
            if msg.type in ("error", "warning") and counters["console"] < 20:
                counters["console"] += 1
                print(f"🖥️ YARA console {msg.type}: {msg.text[:300]}")
        except Exception:
            pass

    def on_page_error(err):
        try:
            print(f"💥 YARA page JS error: {str(err)[:300]}")
        except Exception:
            pass

    def on_response(resp):
        try:
            if resp.status >= 400 and counters["http"] < 20:
                counters["http"] += 1
                print(f"🚧 YARA HTTP {resp.status}: {resp.request.method} {resp.url}")
        except Exception:
            pass

    page.on("framenavigated", on_nav)
    page.on("requestfailed", on_request_failed)
    page.on("console", on_console)
    page.on("pageerror", on_page_error)
    page.on("response", on_response)


def handle_dialog(dialog):
    if re.search(r"delete|remove|trash", dialog.message, re.IGNORECASE):
        dialog.dismiss()
    else:
        dialog.accept()


def new_yara_page(context):
    """Creates a fresh YARA tab (shares the logged-in cookies of the context)."""
    page = context.new_page()
    if BLOCK_SOCKETIO:
        page.route("**/socket.io/**", lambda route: route.abort())
    page.on("dialog", handle_dialog)
    attach_yara_diagnostics(page)
    return page


def _settle(page):
    try:
        page.wait_for_load_state("domcontentloaded", timeout=20000)
    except PWTimeout:
        pass  # SPA may still be usable
    page.wait_for_timeout(3000)


def safe_goto(page, url, label="page", attempts=3, timeout=60000):
    """
    Resilient navigation for the YARA SPA. Retries on ANY navigation error (not just timeouts).
    net::ERR_ABORTED means another navigation superseded ours (SPA redirect/reload); if we ended up
    on the same host we treat the page as loaded and let the caller wait for its form.
    On final failure, dumps diagnostics (URL, body snippet, screenshot) before raising.
    """
    last_err = None
    target_host = urlparse(url).netloc

    for attempt in range(1, attempts + 1):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=timeout)
            _settle(page)
            return
        except Exception as e:
            last_err = e
            first_line = str(e).splitlines()[0] if str(e) else type(e).__name__
            if "ERR_ABORTED" in first_line:
                page.wait_for_timeout(3000)
                try:
                    if urlparse(page.url).netloc == target_host:
                        print(f"ℹ️ {label}: navigation superseded (ERR_ABORTED) but page is on {target_host}; continuing.")
                        _settle(page)
                        return
                except Exception:
                    pass
            print(f"⚠️ {label} load failed (attempt {attempt}/{attempts}): {first_line}")
            if attempt == attempts:
                dump_diagnostics(page, f"goto-{label}")
                raise
            time.sleep(5)

    if last_err:
        raise last_err


def safe_reload(page, timeout=60000):
    """Reload tolerant of SPAs that never fire DOMContentLoaded in headless CI."""
    try:
        page.reload(wait_until="domcontentloaded", timeout=timeout)
    except Exception as e:
        print(f"⚠️ Reload problem ({str(e).splitlines()[0]}); continuing with current page state.")
    try:
        page.wait_for_load_state("domcontentloaded", timeout=15000)
    except PWTimeout:
        pass
    page.wait_for_timeout(3000)


def open_yara_tool(page, tool_url, tool_label, attempts=3):
    """
    Opens a YARA tool by direct URL and waits until its form (textarea) is actually usable.
    Retries with a fresh load if the SPA is stuck re-navigating. If the login form shows up,
    returns immediately so the caller can raise its session-expired error.
    """
    for attempt in range(1, attempts + 1):
        safe_goto(page, tool_url, tool_label)

        try:
            if page.locator("input[type='password']").is_visible():
                return
        except Exception:
            pass

        try:
            page.wait_for_selector("textarea", state="visible", timeout=25000)
            page.wait_for_timeout(1000)
            return
        except PWTimeout:
            print(f"⚠️ {tool_label}: form not ready (attempt {attempt}/{attempts}).")
            dump_diagnostics(page, f"form-{tool_label}-{attempt}")

    raise TimeoutError(f"{tool_label}: form never became ready after {attempts} attempts.")


def normalize_basecamp_url(url):
    """Normalizes app.basecamp.com to 3.basecamp.com so session cookies stay on one host."""
    return re.sub(r"^https?://app\.basecamp\.com", "https://3.basecamp.com", url.strip(), flags=re.IGNORECASE)


def parse_sheet_date(date_str):
    """Parses sheet date strings like '12/16/2026' or '2026-12-16' into a date object."""
    if not date_str:
        return None
    clean = str(date_str).strip().split(" ")[0]
    for fmt in ("%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(clean, fmt).date()
        except ValueError:
            continue
    return None


def get_google_services():
    token_b64 = os.environ.get("GOOGLE_TOKEN_PICKLE_B64")
    if not token_b64:
        raise ValueError("❌ GOOGLE_TOKEN_PICKLE_B64 environment variable is missing!")

    creds = pickle.loads(base64.b64decode(token_b64))
    if creds.valid is False and creds.expired and creds.refresh_token:
        creds.refresh(Request())

    drive_service = build("drive", "v3", credentials=creds)
    sheets_service = build("sheets", "v4", credentials=creds)
    gmail_service = build("gmail", "v1", credentials=creds)
    return drive_service, sheets_service, gmail_service


def load_drive_json(drive_service, filename):
    """Loads a JSON helper file (state or saved cookies) from the Listing Loader Drive folder."""
    query = f"name='{filename}' and '{LISTING_LOADER_FOLDER_ID}' in parents and trashed=false"
    res = drive_service.files().list(
        q=query,
        fields="files(id, name)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
    ).execute()
    files = res.get("files", [])
    if not files:
        return None, None
    file_id = files[0]["id"]
    raw = drive_service.files().get_media(fileId=file_id).execute().decode("utf-8")
    try:
        return file_id, json.loads(raw)
    except Exception:
        return file_id, None


def save_drive_json(drive_service, file_id, filename, data_dict):
    """Saves or updates a JSON helper file in the Listing Loader Drive folder."""
    media = MediaIoBaseUpload(
        io.BytesIO(json.dumps(data_dict, indent=2).encode("utf-8")),
        mimetype="application/json",
    )
    if file_id:
        drive_service.files().update(
            fileId=file_id,
            media_body=media,
            supportsAllDrives=True,
        ).execute()
        return file_id
    else:
        created = drive_service.files().create(
            body={"name": filename, "parents": [LISTING_LOADER_FOLDER_ID]},
            media_body=media,
            fields="id",
            supportsAllDrives=True,
        ).execute()
        return created.get("id")


def load_latest_all_listing_asins(drive_service):
    """
    Finds the newest 'All Listing*.csv' in ALL_LISTING_FOLDER_ID (by modifiedTime desc),
    downloads it, and returns a set of all existing uppercase ASINs in Manage Inventory.
    """
    query = (
        f"'{ALL_LISTING_FOLDER_ID}' in parents "
        f"and name contains 'All Listing' "
        f"and name contains '.csv' "
        f"and trashed=false"
    )
    res = drive_service.files().list(
        q=query,
        orderBy="modifiedTime desc",
        pageSize=5,
        fields="files(id, name, modifiedTime)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
    ).execute()

    files = res.get("files", [])
    if not files:
        print("⚠️ No 'All Listing*.csv' found in All Listing Converted folder.")
        return set()

    latest = files[0]
    print(f"📂 Loading latest All Listing CSV: {latest['name']} (modified {latest['modifiedTime']})")
    raw_bytes = drive_service.files().get_media(fileId=latest["id"]).execute()
    text = raw_bytes.decode("utf-8", errors="ignore")

    asins = set()
    reader = csv.DictReader(io.StringIO(text))
    if not reader.fieldnames:
        return asins

    asin_col = None
    for col in reader.fieldnames:
        if col and col.strip().lower() in ("asin1", "asin", "product-id", "asin 1"):
            asin_col = col
            break
    if not asin_col:
        for col in reader.fieldnames:
            if col and "asin" in col.strip().lower():
                asin_col = col
                break

    if not asin_col:
        print(f"⚠️ Could not find ASIN column in {latest['name']} (headers: {reader.fieldnames[:10]})")
        return asins

    for row in reader:
        val = (row.get(asin_col) or "").strip().upper()
        if re.fullmatch(r"B[0-9A-Z]{9}", val) or len(val) == 10:
            asins.add(val)

    print(f"✅ Loaded {len(asins):,} existing ASINs from Manage Inventory ({latest['name']}).")
    return asins


def extract_combined_asins_from_ll(ll_xlsx_path, existing_inventory_asins):
    """
    Reads the downloaded Listing Loader .xlsx file and returns ONE combined, deduplicated
    list of ASINs to run across Get Dimensions, Amazon Page, and ASIN Checker lite V2:
      - 'UPC Match' tab: include all ASINs.
      - 'Non UPC Match' tab: SKIP completely.
      - 'Multiple Matches' tab: for each UPC, include ONLY the ASIN that exists in
        Manage Inventory (existing_inventory_asins).
    """
    wb = openpyxl.load_workbook(ll_xlsx_path, data_only=True, read_only=True)
    combined_asins = []
    seen = set()

    def add_asin(val):
        a = str(val or "").strip().upper()
        if a and a not in ("-", "N/A", "NONE") and a not in seen:
            seen.add(a)
            combined_asins.append(a)

    for sheet_name in wb.sheetnames:
        name_l = sheet_name.strip().lower()

        if "non" in name_l and "match" in name_l:
            print(f"⏭️ Skipping Listing Loader tab: '{sheet_name}'")
            continue

        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue

        headers = [str(h or "").strip().upper() for h in rows[0]]
        asin_idx = next((i for i, h in enumerate(headers) if h == "ASIN" or "ASIN" in h), None)
        id_idx = next(
            (i for i, h in enumerate(headers) if h in ("PRODUCT ID", "UPC", "EAN", "PRODUCT ID ")),
            0,
        )
        if asin_idx is None:
            continue

        if "multiple" in name_l:
            upc_groups = {}
            for r in rows[1:]:
                if not r or len(r) <= max(asin_idx, id_idx):
                    continue
                upc_val = str(r[id_idx] or "").strip()
                asin_val = str(r[asin_idx] or "").strip().upper()
                if not upc_val or not asin_val:
                    continue
                upc_groups.setdefault(upc_val, []).append(asin_val)

            matched_count = 0
            for upc_val, candidates in upc_groups.items():
                in_inventory = [a for a in candidates if a in existing_inventory_asins]
                if in_inventory:
                    add_asin(in_inventory[0])
                    matched_count += 1
            print(f"🔎 '{sheet_name}': resolved {matched_count}/{len(upc_groups)} UPCs from Manage Inventory.")
        else:
            before = len(combined_asins)
            for r in rows[1:]:
                if not r or len(r) <= asin_idx:
                    continue
                add_asin(r[asin_idx])
            print(f"📋 '{sheet_name}': added {len(combined_asins) - before} ASINs.")

    wb.close()
    return combined_asins


def fetch_basecamp_verification_code(gmail_service, sent_after_epoch, timeout_sec=120):
    """
    Polls Gmail for 'Your Basecamp 5 verification code' and extracts the exact
    6-character alphanumeric code (e.g. DAGZHV) from the newest message.
    """
    profile = gmail_service.users().getProfile(userId="me").execute()
    print(f"📧 Checking Gmail ({profile.get('emailAddress')}) for Basecamp verification code...")

    deadline = time.time() + timeout_sec
    query = 'subject:"Your Basecamp 5 verification code" OR from:support@basecamp.com'

    while time.time() < deadline:
        try:
            res = gmail_service.users().messages().list(
                userId="me",
                q=query,
                includeSpamTrash=True,
                maxResults=5,
            ).execute()
            messages = res.get("messages", [])

            for msg_meta in messages:
                msg = gmail_service.users().messages().get(userId="me", id=msg_meta["id"], format="full").execute()
                internal_date_sec = int(msg.get("internalDate", 0)) / 1000.0

                if internal_date_sec < (sent_after_epoch - 20):
                    continue

                snippet = msg.get("snippet", "")
                match = re.search(
                    r"verification code in Basecamp\.?\s*([A-Z0-9]{6})\b",
                    snippet,
                    flags=re.IGNORECASE,
                )
                if match:
                    code = match.group(1).upper()
                    print(f"🔑 Found Basecamp verification code: {code}")
                    return code
        except Exception as e:
            raise RuntimeError(f"🛑 Error reading Gmail: {e}")

        time.sleep(4)

    raise TimeoutError("🛑 Timed out waiting 120s for Basecamp verification code email in Gmail.")


def get_pending_tracker_tasks(sheets_service):
    """
    Reads Tracker Sheet and processes ONLY rows where:
    - Status (Col L) == 'Assigned'
    - Date Assigned (Col F) == Today (US Eastern Time)
    - Excludes 'LL Result', 'Listing Loader', and 'Listing Concern'
    """
    range_name = f"'{TRACKER_SHEET_NAME}'!A2:M"
    result = sheets_service.spreadsheets().values().get(
        spreadsheetId=TRACKER_SPREADSHEET_ID,
        range=range_name,
    ).execute()
    rows = result.get("values", [])

    today_us = datetime.now(US_TZ).date()
    print(f"📅 Today's Date (US Eastern): {today_us.strftime('%m/%d/%Y')} | Run Mode: {RUN_MODE}")

    tasks = []
    for idx, row in enumerate(rows, start=2):
        def col(i):
            return str(row[i]).strip() if len(row) > i and row[i] is not None else ""

        task_type = col(3)          # Col D: Task
        brand = col(4)              # Col E: Brand
        date_assigned_str = col(5)  # Col F: Date Assigned
        agent = col(6)              # Col G: Agent
        due_date_str = col(7)       # Col H: Due Date
        remarks = col(9)            # Col J: Remarks
        status = col(11).lower()    # Col L: Status
        bc_url = col(12)            # Col M: BC Links

        if not bc_url or "basecamp.com" not in bc_url:
            continue

        if status != "assigned":
            continue

        assigned_date = parse_sheet_date(date_assigned_str)
        if assigned_date != today_us:
            continue

        task_lower = task_type.lower()
        if any(skip in task_lower for skip in ("ll result", "listing loader", "listing concern")):
            continue

        if not agent:
            continue
        if AGENT_FILTER and AGENT_FILTER.lower() not in agent.lower():
            continue

        normalized_url = normalize_basecamp_url(bc_url)
        todo_match = re.search(r"/todos/(\d+)", normalized_url)
        todo_id = todo_match.group(1) if todo_match else str(idx)
        force_rerun = "rerun" in remarks.lower() or "re-run" in remarks.lower()

        tasks.append({
            "row_num": idx,
            "todo_id": todo_id,
            "bc_url": normalized_url,
            "agent": agent,
            "brand": brand or "UnknownBrand",
            "task_type": task_type,
            "remarks": remarks,
            "date_assigned": date_assigned_str,
            "due_date": due_date_str,
            "force_rerun": force_rerun,
        })

    tasks.sort(key=lambda t: t["row_num"])
    return tasks[:MAX_TASKS_PER_RUN]


def col_letter_to_index(col_str):
    """Converts Excel column letters like 'KW' or 'H' to 0-based index."""
    col_str = col_str.strip().upper()
    exp = 0
    col_num = 0
    for char in reversed(col_str):
        col_num += (ord(char) - ord("A") + 1) * (26 ** exp)
        exp += 1
    return col_num - 1


def clean_product_id(raw_val, id_type):
    """
    Python equivalent of Excel =TEXT(A1, "000000000000") for UPCs.
    Strips .0 / spaces / dashes and zero-pads UPCs to 12 digits (EANs to 13 digits).
    """
    if raw_val is None:
        return ""
    if isinstance(raw_val, (int, float)):
        s = f"{int(raw_val)}"
    else:
        s = re.sub(r"\.0$", "", str(raw_val).strip())
        digits_only = re.sub(r"\D", "", s)
        if digits_only:
            s = digits_only

    if not s:
        return ""

    if id_type == "EAN":
        return s.zfill(13) if len(s) <= 13 else s
    return s.zfill(12) if len(s) <= 12 else s


def extract_upcs_from_dd(xlsx_path, target_col_letter):
    """
    Finds the 'UPC' or 'EAN' header row and extracts all IDs where target_col_letter
    has > 0 or a non-empty value. Zero-pads UPCs to 12 digits and auto-detects EAN.
    Returns: (extracted_ids, id_type)
    """
    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    target_idx = col_letter_to_index(target_col_letter)
    extracted_ids = []
    detected_type = "UPC"

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        id_idx = None
        header_row_num = None

        for r_idx, row in enumerate(ws.iter_rows(max_row=25, values_only=True), start=1):
            if not row:
                continue
            for c_idx, val in enumerate(row):
                if val is None:
                    continue
                hdr = str(val).strip().upper()
                if hdr in ("UPC", "UPC CODE", "UPC/EAN", "EAN", "EAN CODE", "EAN-13"):
                    id_idx = c_idx
                    header_row_num = r_idx
                    if "EAN" in hdr and "UPC" not in hdr:
                        detected_type = "EAN"
                    break
            if id_idx is not None:
                break

        if id_idx is None:
            continue

        raw_values = []
        for row in ws.iter_rows(min_row=header_row_num + 1, values_only=True):
            if not row or len(row) <= max(id_idx, target_idx):
                continue
            raw_id = row[id_idx]
            flag_val = row[target_idx]

            if raw_id is None or flag_val is None:
                continue

            flag_str = str(flag_val).strip()
            if not flag_str or flag_str in ("0", "0.0", "-", "N/A", "FALSE", "False"):
                continue
            try:
                if float(flag_str) <= 0:
                    continue
            except ValueError:
                pass

            raw_values.append(raw_id)

        if raw_values and detected_type == "UPC":
            len_13 = sum(
                1 for v in raw_values
                if len(re.sub(r"\D", "", f"{int(v)}" if isinstance(v, (int, float)) else re.sub(r"\.0$", "", str(v)))) == 13
            )
            if len_13 > len(raw_values) / 2:
                detected_type = "EAN"

        for raw_id in raw_values:
            cleaned = clean_product_id(raw_id, detected_type)
            if cleaned and cleaned not in extracted_ids:
                extracted_ids.append(cleaned)

        if extracted_ids:
            break

    wb.close()
    return extracted_ids, detected_type


def ensure_basecamp_session(context, page, gmail_service, drive_service, session_file_id, had_saved_session):
    """
    Tests if saved Basecamp cookies are still active. If active, skips login & 2FA completely!
    If expired or missing, signs in once, auto-verifies via Gmail if needed, and saves the
    refreshed cookies back to Google Drive for future runs.
    """
    if had_saved_session:
        print("🍪 Testing saved Basecamp session cookies...")
        page.goto("https://3.basecamp.com/", wait_until="domcontentloaded", timeout=60000)
        human_pause(1.5, 2.5)
        if "launchpad.37signals.com" not in page.url and not page.locator("input[type='password']").is_visible():
            print("✅ Saved Basecamp session active! Skipped login & email verification.")
            return session_file_id
        print("🔄 Saved Basecamp session expired—refreshing login once...")

    bc_email = os.environ.get("BASECAMP_EMAIL", "").strip()
    bc_pass = os.environ.get("BASECAMP_PASSWORD", "").strip()
    if not bc_email or not bc_pass:
        raise ValueError("❌ BASECAMP_EMAIL / BASECAMP_PASSWORD secrets are missing!")

    print("🔐 Signing into Basecamp (single session login)...")
    page.goto("https://launchpad.37signals.com/signin", wait_until="domcontentloaded", timeout=60000)
    human_pause(1.0, 2.0)

    email_locator = page.locator("input#username, input[name='username'], input[type='email']").first
    password_locator = page.locator("input[type='password']").first

    if email_locator.is_visible():
        email_locator.fill(bc_email)
        human_pause(0.5, 1.0)
        if not password_locator.is_visible():
            next_btn = page.get_by_role("button", name="Next")
            if next_btn.is_visible():
                next_btn.click()
            else:
                page.locator("button[type='submit'], input[type='submit']").first.click()

    password_locator.wait_for(state="visible", timeout=15000)
    password_locator.fill(bc_pass)
    human_pause(0.5, 1.0)

    login_sent_epoch = time.time()
    login_btn = page.get_by_role("button", name="Log in")
    if login_btn.is_visible():
        login_btn.click()
    else:
        page.locator("button[type='submit'], input[type='submit']").first.click()

    page.wait_for_timeout(3500)

    if "email_verification" in page.url:
        code = fetch_basecamp_verification_code(gmail_service, login_sent_epoch, timeout_sec=120)
        code_input = page.locator("input[type='text'], input[name*='code' i]").first
        code_input.wait_for(state="visible", timeout=10000)
        code_input.click()
        page.keyboard.type(code, delay=100)
        human_pause(0.5, 1.0)

        submit_btn = page.locator("button[type='submit'], input[type='submit']").first
        if submit_btn.is_visible():
            submit_btn.click()
        else:
            code_input.press("Enter")

        page.wait_for_timeout(3500)

    if "launchpad.37signals.com" in page.url:
        snippet = page.locator("body").inner_text()[:250].replace("\n", " ")
        raise RuntimeError(
            f"🛑 Halting immediately to protect account: Basecamp did not complete login (URL: {page.url}). "
            f"Page says: {snippet}"
        )

    storage_state = context.storage_state()
    session_file_id = save_drive_json(drive_service, session_file_id, SESSION_FILE_NAME, storage_state)
    print("✅ Basecamp session verified and cookies saved to Drive for future runs!")
    return session_file_id


def download_basecamp_dd_xlsx(page, body_text="", target_col="", po_number=""):
    """
    Finds and downloads the target DD / order .xlsx attachment on a Basecamp To-do page:
    1. Highest priority: an .xlsx attachment inside the exact Basecamp message/comment
       matching the PO pattern (Column [X] + PO# [Y] / units / $amount).
    2. Next priority: an .xlsx filename explicitly mentioned in the thread text.
    3. Next priority: filenames containing 'DD', 'Demand Data', 'Test Order', or 'DFBA'.
    4. Explicitly ignores 'Masterlist', 'LL Result', 'Listing Loader', and 'Listing Data'.
    """
    bad_keywords = ("masterlist", "ll result", "listing loader", "listing data")

    def try_download_from_locator(link_locator):
        count = link_locator.count()
        for i in range(count - 1, -1, -1):
            link = link_locator.nth(i)
            href = (link.get_attribute("href") or "").lower()
            dl_attr = (link.get_attribute("download") or "").lower()
            link_txt = link.inner_text().lower()
            parent_txt = link.locator("..").inner_text().lower()
            combined_info = f"{href} {dl_attr} {link_txt} {parent_txt}"

            if ".xlsx" not in combined_info:
                continue
            if any(bad in combined_info for bad in bad_keywords):
                continue

            try:
                with page.expect_download(timeout=120000) as dl_info:
                    link.click(force=True)
                dl = dl_info.value
                filename = dl.suggested_filename
                fname_lower = filename.lower()
                if not fname_lower.endswith(".xlsx"):
                    continue
                if any(bad in fname_lower for bad in bad_keywords):
                    continue
                dd_path = f"/tmp/{filename}"
                dl.save_as(dd_path)
                return dd_path, filename
            except Exception:
                continue
        return None, None

    # PRIORITY 1: Attachment inside the exact post/comment matching Column + PO# / units / $amount
    if target_col:
        col_re = re.compile(rf"\bColumn\s+{re.escape(target_col)}\b", re.IGNORECASE)
        po_pattern_re = re.compile(
            rf"(PO\s*#?:?\s*{re.escape(po_number)})|(\b\d+\s+units?\b)|(\$[\d,]+\.\d{{2}})",
            re.IGNORECASE,
        ) if po_number and not po_number.startswith("TODO-") else re.compile(
            r"(\b\d+\s+units?\b)|(\$[\d,]+\.\d{2})", re.IGNORECASE
        )

        blocks = page.locator("article, .todo__description, .comment, .formatted_content, .message__body")
        for i in range(blocks.count() - 1, -1, -1):
            blk = blocks.nth(i)
            txt = blk.inner_text()
            if col_re.search(txt) and po_pattern_re.search(txt):
                block_links = blk.locator(
                    "a[href*='.xlsx' i], a[download*='.xlsx' i], "
                    "a[href*='/attachments/'][href*='download'], figure.attachment a, .attachment a"
                )
                dd_path, fname = try_download_from_locator(block_links)
                if dd_path:
                    return dd_path, fname

    # PRIORITY 2 & 3: Fallback page-wide search
    mentioned_files = [
        m.strip().lower()
        for m in re.findall(r"([A-Za-z0-9][A-Za-z0-9 _()&#.,-]*\.xlsx)\b", body_text or "", flags=re.IGNORECASE)
        if not any(bad in m.lower() for bad in bad_keywords)
    ]

    candidates = page.locator(
        "a[href*='.xlsx' i], "
        "a[download*='.xlsx' i], "
        "a[href*='/attachments/'][href*='download'], "
        "figure.attachment a, "
        ".attachment a"
    )
    count = candidates.count()

    mentioned_links, dd_links, other_valid_links = [], [], []
    for i in range(count):
        link = candidates.nth(i)
        href = (link.get_attribute("href") or "").lower()
        dl_attr = (link.get_attribute("download") or "").lower()
        link_txt = link.inner_text().lower()
        parent_txt = link.locator("..").inner_text().lower()
        combined_info = f"{href} {dl_attr} {link_txt} {parent_txt}"

        if ".xlsx" not in combined_info:
            continue
        if any(bad in combined_info for bad in bad_keywords):
            continue

        if any(mf in combined_info for mf in mentioned_files):
            mentioned_links.append(link)
        elif re.search(r"\bdd\b|demand\s*data|test\s*order|dfba", combined_info):
            dd_links.append(link)
        else:
            other_valid_links.append(link)

    for link in list(reversed(mentioned_links)) + list(reversed(dd_links)) + list(reversed(other_valid_links)):
        try:
            with page.expect_download(timeout=120000) as dl_info:
                link.click(force=True)
            dl = dl_info.value
            filename = dl.suggested_filename
            fname_lower = filename.lower()
            if not fname_lower.endswith(".xlsx"):
                continue
            if any(bad in fname_lower for bad in bad_keywords):
                continue
            dd_path = f"/tmp/{filename}"
            dl.save_as(dd_path)
            return dd_path, filename
        except Exception:
            continue

    return None, None


def parse_basecamp_po_details(page, task):
    """
    Opens Basecamp To-do URL using the existing authenticated session,
    extracts Column Letter, PO #, and downloads the DD .xlsx file.
    """
    print(
        f"🌐 [Assigned Today] Opening Basecamp To-do for [{task['agent']}] ({task['brand']}) "
        f"| Task: {task['task_type']} | Assigned: {task['date_assigned']} | Due: {task['due_date'] or 'N/A'} -> {task['bc_url']}"
    )

    if "/todos/" not in task["bc_url"]:
        print(f"⚠️ Link is not a Basecamp to-do (e.g. a to-do list URL) for row {task['row_num']}. Skipping.")
        return None

    page.goto(task["bc_url"], wait_until="domcontentloaded", timeout=60000)
    # Comments/attachments load after DOMContentLoaded; give them a chance before reading the thread.
    try:
        page.wait_for_load_state("networkidle", timeout=10000)
    except Exception:
        pass
    human_pause(MIN_DELAY_SEC, MAX_DELAY_SEC)

    if "launchpad.37signals.com" in page.url or page.locator("input[type='password']").is_visible():
        raise RuntimeError("🛑 Session expired or redirected to Basecamp login—stopping safely without retrying.")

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

    dd_path, dd_filename = download_basecamp_dd_xlsx(page, body_text, target_col, po_number)
    if not dd_path:
        print(f"⚠️ No valid DD .xlsx attachment found on Basecamp thread {task['todo_id']}. Skipping.")
        return None

    print(f"📥 Downloaded DD file: {dd_filename} (Target Column: {target_col}, PO: {po_number})")
    return {
        "target_col": target_col,
        "po_number": po_number,
        "dd_path": dd_path,
        "dd_filename": dd_filename,
    }


def login_yara_once(page):
    """Logs into YARA if not already authenticated via saved session state."""
    email = os.environ.get("YARA_EMAIL", "").strip()
    password = os.environ.get("YARA_PASSWORD", "").strip()
    if not email or not password:
        raise ValueError("❌ YARA_EMAIL / YARA_PASSWORD secrets are missing!")

    safe_goto(page, LL_TOOL_URL, "YARA")
    print(f"🧪 YARA landed on: {page.url}")

    # Wait until the SPA actually renders either the login form or the tool form.
    # A blank body here means the app did not render (JS error / blocked API / bot protection).
    rendered = False
    for _ in range(3):
        try:
            page.wait_for_selector("input[type='password'], textarea", state="visible", timeout=20000)
            rendered = True
            break
        except PWTimeout:
            print("⚠️ YARA rendered neither a login form nor a tool form; reloading...")
            dump_diagnostics(page, "yara-initial-render")
            safe_reload(page)
    if not rendered:
        raise RuntimeError(
            "🛑 YARA never rendered (blank page). Check the 'YARA console/JS error/HTTP' log lines "
            "and the yara-diagnostics screenshot."
        )
    human_pause(1.0, 2.0)

    if page.locator("input[type='password']").is_visible():
        print("🔐 Signing into YARA (single session login)...")
        page.locator("input[type='email'], input[name='email'], input[type='text']").first.fill(email)
        page.locator("input[type='password']").first.fill(password)
        page.locator("button[type='submit'], button:has-text('Sign In'), button:has-text('Login')").first.click()
        page.locator("input[type='password']").wait_for(state="detached", timeout=30000)
        human_pause(1.0, 1.5)
        print("✅ YARA session verified!")


def _fill_tool_form(page, tool_url, tool_label, import_name, id_list, id_type, marketplace):
    """Shared form filler for all YARA tools (Import Name, optional dropdowns, IDs textarea, Submit)."""
    open_yara_tool(page, tool_url, tool_label)
    human_pause(1.0, 2.0)

    if page.locator("input[type='password']").is_visible():
        raise RuntimeError("🛑 YARA session expired mid-run—halting safely without re-login loop.")

    import_input = page.locator("input[placeholder*='Import' i], input[type='text']").first
    import_input.wait_for(state="visible", timeout=20000)
    import_input.fill(import_name)

    selects = page.locator("select")
    if selects.count() > 0:
        try:
            selects.nth(0).select_option(label=id_type)
        except Exception:
            if id_type != "ASIN":
                raise

    if selects.count() > 1:
        mp_select = selects.nth(1)
        candidates = ("CA", "Canada") if marketplace == "CA" else ("US", "United States")
        for candidate in candidates:
            try:
                mp_select.select_option(label=candidate)
                break
            except Exception:
                continue

    textarea = page.locator("textarea").first
    textarea.fill("\n".join(id_list))

    page.locator("button:has-text('Submit'), button[type='submit']").first.click()
    human_pause(2.0, 3.0)


def submit_yara_upc_tool(page, tool_url, tool_label, import_name, id_list, id_type="UPC", marketplace="US"):
    """Submits UPC/EAN list to Listing Loader V2 or Add Product V2 with the right ID Type & Marketplace."""
    print(
        f"🚀 Submitting to {tool_label} | Import Name: '{import_name}' | "
        f"Type: {id_type} | Market: {marketplace} | IDs: {len(id_list)}"
    )
    _fill_tool_form(page, tool_url, tool_label, import_name, id_list, id_type, marketplace)


def submit_yara_asin_tool(page, tool_url, tool_label, import_name, asin_list, marketplace="US"):
    """
    Submits a single combined ASIN batch to Get Dimensions, Amazon Page, or ASIN Checker lite V2.
    - Amazon Page has no dropdowns (only Import Name + Product IDs textarea).
    - Get Dimensions & ASIN Checker lite V2 have Product ID Type (ASIN) + Marketplace (US/CA) dropdowns.
    """
    print(
        f"🚀 Submitting to {tool_label} | Import Name: '{import_name}' | "
        f"Market: {marketplace} | ASINs: {len(asin_list)}"
    )
    _fill_tool_form(page, tool_url, tool_label, import_name, asin_list, "ASIN", marketplace)


def find_yara_batch_row(page, import_name):
    """Finds the newest download row/card matching import_name across <tr>, [role='row'], or <div> cards."""
    row_pattern = re.compile(re.escape(import_name), re.IGNORECASE)
    status_pattern = re.compile(r"(Completed|Processing|Pending|Queued|Failed|Error)", re.IGNORECASE)

    for selector in ["tr", "[role='row']"]:
        loc = page.locator(selector).filter(has_text=row_pattern)
        if loc.count() > 0:
            return loc.first

    div_rows = page.locator("div").filter(has_text=row_pattern).filter(has_text=status_pattern)
    count = div_rows.count()
    if count > 0:
        for i in range(count - 1, -1, -1):
            candidate = div_rows.nth(i)
            if len(candidate.inner_text()) < 600:
                return candidate

    return None


def try_download_from_yara_row(page, row):
    """
    Safely inspects all clickable controls and bare <svg> icons inside a completed YARA row,
    skipping delete/refresh/eye icons, and clicks candidates until one triggers a download.
    """
    loc = row.locator("a, button, [role='button'], svg, [onclick], .cursor-pointer")
    n = loc.count()
    candidates = []

    for i in range(n):
        el = loc.nth(i)
        try:
            meta = el.evaluate(
                """e => {
                    const p = e.closest('a,button,[role=button],[onclick],.cursor-pointer') || e.parentElement;
                    const pa = p ? [
                        p.tagName,
                        p.getAttribute('title') || '',
                        p.getAttribute('aria-label') || '',
                        p.getAttribute('href') || '',
                        (p.getAttribute('class') || '')
                    ].join(' ') : '';
                    return [e.tagName, pa, e.outerHTML].join(' | ');
                }"""
            )
        except Exception:
            continue

        is_delete = bool(DELETE_HINT.search(meta))
        is_download = bool(DOWNLOAD_HINT.search(meta))
        if not is_delete:
            candidates.append({"el": el, "download": is_download})

    ordered = (
        [c for c in candidates if c["download"]]
        + [c for c in candidates if not c["download"]]
    )

    for c in ordered:
        try:
            with page.expect_download(timeout=10000) as info:
                c["el"].click(force=True)
            return info.value
        except PWTimeout:
            continue
        except Exception:
            continue

    return None


def wait_and_download_yara_batch(page, import_name):
    """Polls YARA Downloads page every 6 seconds until the batch matching import_name completes."""
    safe_goto(page, DOWNLOADS_URL, "YARA Downloads")
    try:
        page.wait_for_load_state("networkidle", timeout=10000)
    except Exception:
        pass
    human_pause(1.5, 2.5)

    max_wait = 600
    elapsed = 0
    while elapsed < max_wait:
        target_row = find_yara_batch_row(page, import_name)

        if target_row is not None:
            row_text = " | ".join(line.strip() for line in target_row.inner_text().splitlines() if line.strip())
            if "Completed" in row_text:
                print(f"✅ Batch '{import_name}' Completed! Downloading...")
                download = try_download_from_yara_row(page, target_row)
                if download is None:
                    raise RuntimeError(f"❌ Batch '{import_name}' completed, but no icon triggered a file download.")

                local_path = f"/tmp/{download.suggested_filename}"
                download.save_as(local_path)
                print(f"📦 Downloaded YARA result for '{import_name}': {download.suggested_filename}")
                return local_path, download.suggested_filename
            elif "Failed" in row_text or "Error" in row_text:
                raise RuntimeError(f"❌ YARA batch failed for '{import_name}': {row_text}")

        time.sleep(6)
        elapsed += 6
        safe_reload(page)
        try:
            page.wait_for_load_state("networkidle", timeout=10000)
        except Exception:
            pass

    raise TimeoutError(f"❌ Timed out waiting for YARA batch: {import_name}")


def execute_resumable(request, max_attempts=6):
    response = None
    attempt = 0
    while response is None:
        try:
            _, response = request.next_chunk(num_retries=5)
        except (OSError, httplib2.HttpLib2Error) as e:
            attempt += 1
            if attempt > max_attempts:
                raise
            wait = min(2 ** attempt, 30)
            print(f"⚠️ Drive connection problem ({type(e).__name__}); retry {attempt}/{max_attempts} in {wait}s...")
            time.sleep(wait)
    return response


def upload_labeled_file_to_drive(drive_service, local_path, folder_id, base_prefix, orig_filename):
    """
    Trashes any previous outdated file for the same '{Agent} - {PO} - {Brand}' in folder_id,
    then uploads the fresh file cleanly so agents always get the latest version.
    """
    labeled_name = f"{base_prefix}_{orig_filename}"
    safe_prefix = base_prefix.replace("'", "\\'")

    try:
        existing = drive_service.files().list(
            q=f"name contains '{safe_prefix}_' and '{folder_id}' in parents and trashed=false",
            fields="files(id, name)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute().get("files", [])
        for old_file in existing:
            drive_service.files().update(
                fileId=old_file["id"],
                body={"trashed": True},
                supportsAllDrives=True,
            ).execute()
            print(f"♻️ Replaced outdated Drive file: {old_file['name']}")
    except Exception as e:
        print(f"⚠️ Could not clean old file for '{base_prefix}': {e}")

    with open(local_path, "rb") as f:
        data = f.read()

    if labeled_name.lower().endswith(".csv"):
        data = data.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")
        mimetype = "text/csv"
    elif labeled_name.lower().endswith(".xlsx"):
        mimetype = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    else:
        mimetype = "application/octet-stream"

    media = MediaIoBaseUpload(io.BytesIO(data), mimetype=mimetype, chunksize=8 * 1024 * 1024, resumable=True)

    execute_resumable(
        drive_service.files().create(
            body={"name": labeled_name, "parents": [folder_id]},
            media_body=media,
            fields="id",
            supportsAllDrives=True,
        )
    )
    print(f"✅ Uploaded to Drive Hub: {labeled_name}")


def run_po_yara_pipeline():
    drive_service, sheets_service, gmail_service = get_google_services()
    state_file_id, processed_state = load_drive_json(drive_service, STATE_FILE_NAME)
    if processed_state is None:
        processed_state = {}

    session_file_id, saved_storage_state = load_drive_json(drive_service, SESSION_FILE_NAME)

    tasks = get_pending_tracker_tasks(sheets_service)
    print(f"📋 Found {len(tasks)} 'Assigned' Tracker tasks for today (US Eastern, cap={MAX_TASKS_PER_RUN}).")
    if not tasks:
        return

    # Load latest Manage Inventory ASINs once per run (for resolving Multiple Matches)
    existing_inventory_asins = load_latest_all_listing_asins(drive_service)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context_kwargs = {
            "accept_downloads": True,
            "viewport": {"width": 1440, "height": 900},
            "user_agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
            ),
        }
        if saved_storage_state:
            context_kwargs["storage_state"] = saved_storage_state

        context = browser.new_context(**context_kwargs)
        # ONE tab for both Basecamp and YARA (same as the last known-good version).
        # A second background tab can leave the YARA SPA un-rendered in headless Chromium.
        bc_page = new_yara_page(context)
        yara_page = bc_page

        session_file_id = ensure_basecamp_session(
            context,
            bc_page,
            gmail_service,
            drive_service,
            session_file_id,
            had_saved_session=bool(saved_storage_state),
        )
        login_yara_once(yara_page)

        for task in tasks:
            try:
                po_info = parse_basecamp_po_details(bc_page, task)
                if not po_info:
                    continue

                upcs, id_type = extract_upcs_from_dd(po_info["dd_path"], po_info["target_col"])
                if not upcs:
                    print(f"⚠️ 0 {id_type}s found in Column {po_info['target_col']} for {po_info['po_number']}.")
                    continue

                marketplace = "CA" if re.search(r"\bCA\b", task["task_type"], re.IGNORECASE) else "US"

                now_us = datetime.now(US_TZ)
                now_str = now_us.strftime("%Y-%m-%d %H:%M:%S")

                upc_fingerprint = hashlib.md5(
                    f"{id_type}:{marketplace}:".encode("utf-8") + ",".join(sorted(upcs)).encode("utf-8")
                ).hexdigest()
                unique_key = f"{task['todo_id']}_{po_info['po_number']}_{po_info['target_col']}"
                prev_record = processed_state.get(unique_key)

                if prev_record and not task["force_rerun"]:
                    upc_changed = prev_record.get("upc_hash") != upc_fingerprint

                    if RUN_MODE != "refresh" and not upc_changed:
                        print(f"⏭️ [edit mode] {unique_key} already processed. Skipping existing PO.")
                        continue

                    first_seen_raw = prev_record.get("first_seen_at") or prev_record.get("processed_at", "")
                    first_seen_clean = re.sub(r"\s+[A-Z]{2,4}$", "", first_seen_raw).strip()
                    try:
                        first_seen_dt = datetime.strptime(first_seen_clean, "%Y-%m-%d %H:%M:%S").replace(tzinfo=US_TZ)
                        hours_elapsed = (now_us - first_seen_dt).total_seconds() / 3600.0
                    except Exception:
                        hours_elapsed = 999.0

                    in_refresh_window = hours_elapsed < REFRESH_WINDOW_HOURS

                    if not upc_changed and not in_refresh_window:
                        print(f"⏭️ {unique_key} unchanged & past {REFRESH_WINDOW_HOURS:.0f}h window ({hours_elapsed:.1f}h). Skipping.")
                        continue

                    if upc_changed:
                        print(f"🔄 IDs/type/marketplace updated for {unique_key}! Re-running YARA and replacing Drive files...")
                    else:
                        print(f"🔄 [refresh mode] Re-running {unique_key} ({hours_elapsed:.1f}h / {REFRESH_WINDOW_HOURS:.0f}.0h shift window)...")

                base_label = f"{task['agent']} - {po_info['po_number']} - {task['brand']}"
                ll_import_name = f"LL-{po_info['po_number']}"[:20]
                ap_import_name = f"AP-{po_info['po_number']}"[:20]

                # 1. Submit Listing Loader V2 & Add Product V2 back-to-back in parallel
                submit_yara_upc_tool(yara_page, LL_TOOL_URL, "Listing Loader V2", ll_import_name, upcs, id_type=id_type, marketplace=marketplace)
                submit_yara_upc_tool(yara_page, AP_TOOL_URL, "Add Product V2", ap_import_name, upcs, id_type=id_type, marketplace=marketplace)

                # 2. Download & upload Listing Loader V2
                ll_path, ll_orig_name = wait_and_download_yara_batch(yara_page, ll_import_name)
                upload_labeled_file_to_drive(drive_service, ll_path, LISTING_LOADER_FOLDER_ID, base_label, ll_orig_name)

                # 3. Download & upload Add Product V2
                ap_path, ap_orig_name = wait_and_download_yara_batch(yara_page, ap_import_name)
                upload_labeled_file_to_drive(drive_service, ap_path, ADD_PRODUCT_FOLDER_ID, base_label, ap_orig_name)

                # 4. Extract ONE combined ASIN batch from the Listing Loader file
                #    ('UPC Match' + inventory-matched 'Multiple Matches'; skips 'Non UPC Match')
                combined_asins = extract_combined_asins_from_ll(ll_path, existing_inventory_asins)
                if combined_asins:
                    gd_import_name = f"GD-{po_info['po_number']}"[:20]
                    apg_import_name = f"APG-{po_info['po_number']}"[:20]
                    ac_import_name = f"AC-{po_info['po_number']}"[:20]

                    submit_yara_asin_tool(yara_page, GET_DIM_TOOL_URL, "Get Dimensions", gd_import_name, combined_asins, marketplace=marketplace)
                    submit_yara_asin_tool(yara_page, AMZ_PAGE_TOOL_URL, "Amazon Page", apg_import_name, combined_asins, marketplace=marketplace)
                    submit_yara_asin_tool(yara_page, ASIN_CHECK_TOOL_URL, "ASIN Checker lite V2", ac_import_name, combined_asins, marketplace=marketplace)

                    gd_path, gd_orig_name = wait_and_download_yara_batch(yara_page, gd_import_name)
                    upload_labeled_file_to_drive(drive_service, gd_path, GET_DIM_FOLDER_ID, base_label, gd_orig_name)

                    apg_path, apg_orig_name = wait_and_download_yara_batch(yara_page, apg_import_name)
                    upload_labeled_file_to_drive(drive_service, apg_path, AMZ_PAGE_FOLDER_ID, base_label, apg_orig_name)

                    ac_path, ac_orig_name = wait_and_download_yara_batch(yara_page, ac_import_name)
                    upload_labeled_file_to_drive(drive_service, ac_path, ASIN_CHECK_FOLDER_ID, base_label, ac_orig_name)
                else:
                    print(f"ℹ️ 0 ASINs to run for Get Dimensions / Amazon Page / ASIN Checker on {po_info['po_number']}.")

                existing_first_seen = (prev_record or {}).get("first_seen_at", now_str)
                processed_state[unique_key] = {
                    "agent": task["agent"],
                    "po": po_info["po_number"],
                    "column": po_info["target_col"],
                    "id_type": id_type,
                    "marketplace": marketplace,
                    "dd_filename": po_info["dd_filename"],
                    "upc_count": len(upcs),
                    "asin_count": len(combined_asins),
                    "upc_hash": upc_fingerprint,
                    "first_seen_at": existing_first_seen,
                    "processed_at": now_str,
                }
                state_file_id = save_drive_json(drive_service, state_file_id, STATE_FILE_NAME, processed_state)

            except RuntimeError as auth_err:
                print(str(auth_err))
                dump_diagnostics(yara_page, f"runtime-{task['todo_id']}")
                break
            except Exception as task_err:
                first_line = str(task_err).splitlines()[0] if str(task_err) else type(task_err).__name__
                print(f"⚠️ Error processing To-do {task['todo_id']} ({task['brand']}): {first_line}")
                dump_diagnostics(yara_page, f"task-{task['todo_id']}")
                # Recover: reset the shared tab so a stuck page can't poison the remaining tasks.
                try:
                    yara_page.goto("about:blank", timeout=15000)
                except Exception:
                    pass
                continue

        try:
            latest_state = context.storage_state()
            save_drive_json(drive_service, session_file_id, SESSION_FILE_NAME, latest_state)
        except Exception:
            pass

        browser.close()


if __name__ == "__main__":
    run_po_yara_pipeline()
