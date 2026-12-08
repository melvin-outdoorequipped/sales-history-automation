import os
import io
import time
import base64
import pickle
import httplib2
from datetime import datetime, timezone, timedelta
from playwright.sync_api import sync_playwright
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload

# --- CONFIGURATION ---
YARA_BASE_URL = "https://yara.outdoorequippedservice.com"
TOOL_URL = f"{YARA_BASE_URL}/tools/listing-issues-v2"
DOWNLOADS_URL = f"{YARA_BASE_URL}/downloads?page=1&filter=&category=&status="

DEST_FOLDER_ID = "1RfR0S9UXA1wYlYaL-JElKsDwG9P8CYSm"
IMPORT_NAME = "Listing Issues"
START_DATE = "01/01/2026"  # MM/DD/YYYY
COOLDOWN_HOURS = 2.0       # Minimum hours after the last file drop before running again

# Philippines Timezone (UTC+8)
PHT = timezone(timedelta(hours=8))


def get_drive_service():
    print("Authenticating with Google Drive via OAuth...")
    token_b64 = os.environ.get("GOOGLE_TOKEN_PICKLE_B64")
    if not token_b64:
        raise ValueError("❌ GOOGLE_TOKEN_PICKLE_B64 environment variable is missing!")

    creds = pickle.loads(base64.b64decode(token_b64))
    if not creds.valid:
        if creds.expired and creds.refresh_token:
            print("Token expired, refreshing...")
            creds.refresh(Request())

    return build('drive', 'v3', credentials=creds)


def should_run_now(service):
    """
    Checks the newest file in DEST_FOLDER_ID.
    Returns True if >= COOLDOWN_HOURS have passed since the last drop (or if triggered manually).
    """
    event_name = os.environ.get("GITHUB_EVENT_NAME", "")
    if event_name == "workflow_dispatch":
        print("🚀 Manual workflow_dispatch detected — bypassing 2-hour cooldown check.")
        return True

    results = service.files().list(
        q=f"'{DEST_FOLDER_ID}' in parents and trashed=false",
        orderBy="createdTime desc",
        pageSize=1,
        fields="files(id, name, createdTime)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True
    ).execute()

    files = results.get("files", [])
    if not files:
        print("📂 Destination folder is empty — proceeding with first run.")
        return True

    latest = files[0]
    created_str = latest["createdTime"]  # ISO 8601 UTC e.g. '2026-12-08T11:15:30.000Z'
    last_drop_utc = datetime.fromisoformat(created_str.replace("Z", "+00:00"))
    now_utc = datetime.now(timezone.utc)

    elapsed_hours = (now_utc - last_drop_utc).total_seconds() / 3600.0
    last_drop_pht = last_drop_utc.astimezone(PHT).strftime("%Y-%m-%d %I:%M:%S %p PHT")

    print(f"🕒 Latest file: '{latest['name']}' dropped at {last_drop_pht}")
    print(f"⏱️ Time elapsed since last drop: {elapsed_hours:.2f} hours (Required: {COOLDOWN_HOURS:.2f} hours)")

    if elapsed_hours >= COOLDOWN_HOURS:
        print("✅ 2 hours have passed since the last drop — starting YARA run!")
        return True
    else:
        remaining_mins = int((COOLDOWN_HOURS - elapsed_hours) * 60)
        print(f"⏭️ Skipping run — ~{remaining_mins} minutes remaining until next 2-hour mark.")
        return False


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


def upload_to_drive(service, file_path, upload_name):
    """
    Uploads the file using its exact original YARA filename to DEST_FOLDER_ID.
    Never deletes or trashes existing files.
    """
    print(f"📁 Target Drive file name: {upload_name}")

    with open(file_path, "rb") as f:
        file_bytes = f.read()

    # Normalize CSV line endings to Windows CRLF (\r\n) for Excel VBA macro compatibility
    if upload_name.lower().endswith(".csv"):
        file_bytes = file_bytes.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")

    mimetype = "text/csv" if upload_name.lower().endswith(".csv") else "application/octet-stream"
    media = MediaIoBaseUpload(
        io.BytesIO(file_bytes),
        mimetype=mimetype,
        chunksize=8 * 1024 * 1024,
        resumable=True
    )

    print(f"Uploading '{upload_name}' to Google Drive...")
    execute_resumable(service.files().create(
        body={'name': upload_name, 'parents': [DEST_FOLDER_ID]},
        media_body=media,
        fields='id',
        supportsAllDrives=True
    ))
    print(f"✅ Successfully uploaded to Google Drive: {upload_name}")


def run_yara_listing_issues():
    drive_service = get_drive_service()

    # Check if 2 hours have elapsed since the last dropped file
    if not should_run_now(drive_service):
        return

    email = os.environ.get("YARA_EMAIL", "").strip()
    password = os.environ.get("YARA_PASSWORD", "").strip()
    if not email or not password:
        raise ValueError("❌ YARA_EMAIL or YARA_PASSWORD secret is missing!")

    today_pht = datetime.now(PHT)
    end_date_str = today_pht.strftime("%m/%d/%Y")

    print(f"📅 Date Range: {START_DATE} -> {end_date_str} (PHT)")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            accept_downloads=True,
            viewport={"width": 1440, "height": 900}
        )
        page = context.new_page()

        # 1. Navigate to tool URL
        print(f"🌐 Opening {TOOL_URL}...")
        page.goto(TOOL_URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(2000)

        # 2. Handle Login if redirected to login screen
        if page.locator("input[type='password']").count() > 0:
            print(f"🔐 Login screen detected ({page.url}). Signing in...")
            email_input = page.locator("input[type='email'], input[name='email'], input[type='text']").first
            pass_input = page.locator("input[type='password']").first

            email_input.fill(email)
            pass_input.fill(password)

            submit_login = page.locator("button[type='submit'], button:has-text('Sign In'), button:has-text('Login'), button:has-text('Log in')").first
            submit_login.click()

            page.locator("input[type='password']").wait_for(state="detached", timeout=30000)
            page.wait_for_timeout(1500)
            print(f"✅ Signed in! Redirected to: {page.url}")

        # Navigate explicitly to Listing Issues V2 after login
        if "/tools/listing-issues-v2" not in page.url:
            print(f"➡️ Navigating to {TOOL_URL}...")
            page.goto(TOOL_URL, wait_until="domcontentloaded", timeout=60000)

        page.get_by_text("Listing Issues V2").first.wait_for(state="visible", timeout=30000)
        page.wait_for_timeout(1000)
        print(f"✅ Listing Issues V2 form loaded ({page.url}).")

        # 3. Fill Import Name
        print(f"✍️ Filling Import Name: '{IMPORT_NAME}'")
        import_input = page.locator(
            "input[placeholder*='Import' i], "
            "label:has-text('Enter Import Name') + input, "
            "div:has(> label:has-text('Enter Import Name')) input"
        ).first

        if import_input.count() == 0:
            import_input = page.locator("input[type='text']:visible, input:not([type]):visible").first

        import_input.fill(IMPORT_NAME)

        # 4. Set Start Date and End Date
        start_el = page.locator(
            "div:has(> label:has-text('Start Date')) input, "
            "label:has-text('Start Date') + input"
        ).first
        end_el = page.locator(
            "div:has(> label:has-text('End Date')) input, "
            "label:has-text('End Date') + input"
        ).first

        if start_el.count() == 0 or end_el.count() == 0:
            date_inputs = page.locator("input[type='date']:visible, input[type='text']:visible")
            start_el = date_inputs.nth(1)
            end_el = date_inputs.nth(2)

        start_type = start_el.get_attribute("type") or "text"
        if start_type == "date":
            start_el.fill("2026-01-01")
            end_el.fill(today_pht.strftime("%Y-%m-%d"))
        else:
            start_el.click()
            start_el.press("Control+a")
            start_el.type(START_DATE, delay=30)

            end_el.click()
            end_el.press("Control+a")
            end_el.type(end_date_str, delay=30)
        print(f"✅ Set Start Date ({START_DATE}) and End Date ({end_date_str}).")

        # 5. Check all 9 issue checkboxes
        checkboxes = page.locator("input[type='checkbox']")
        cb_count = checkboxes.count()
        print(f"☑️ Found {cb_count} checkboxes. Checking all listing issues...")
        for i in range(cb_count):
            cb = checkboxes.nth(i)
            if not cb.is_checked():
                cb.check(force=True)

        # 6. Click Submit
        print("🚀 Submitting Listing Issues V2 job...")
        submit_btn = page.locator("button:has-text('Submit'), button[type='submit']").first
        submit_btn.click()
        page.wait_for_timeout(4000)

        # 7. Go to Downloads page and poll until the newest 'listing-issues-v2' batch completes
        print(f"📥 Navigating to Downloads page: {DOWNLOADS_URL}")
        page.goto(DOWNLOADS_URL, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(2000)

        max_wait_seconds = 900  # Wait up to 15 minutes
        poll_interval = 15
        elapsed = 0
        downloaded_path = None
        original_filename = None

        while elapsed < max_wait_seconds:
            target_row = page.locator("tr:has-text('listing-issues-v2')").first

            if target_row.count() > 0:
                row_text = target_row.inner_text()
                if "Completed" in row_text:
                    print(f"✅ Batch status is Completed! (Waited {elapsed}s)")

                    actions_cell = target_row.locator("td").last
                    download_btn = actions_cell.locator("button, a, [role='button'], svg").first

                    with page.expect_download(timeout=120000) as download_info:
                        download_btn.click(force=True)

                    download = download_info.value
                    original_filename = download.suggested_filename
                    downloaded_path = f"/tmp/{original_filename}"
                    download.save_as(downloaded_path)
                    print(f"💾 Downloaded file locally: {downloaded_path}")
                    break
                elif "Failed" in row_text or "Error" in row_text:
                    raise RuntimeError(f"❌ YARA batch failed! Row details: {row_text}")
                else:
                    print(f"⏳ Still processing ({elapsed}s elapsed)... refreshing status...")
            else:
                print(f"⏳ Waiting for batch row to appear ({elapsed}s elapsed)...")

            time.sleep(poll_interval)
            elapsed += poll_interval
            page.reload(wait_until="domcontentloaded", timeout=60000)
            page.wait_for_timeout(2000)

        browser.close()

        if not downloaded_path or not os.path.exists(downloaded_path):
            raise TimeoutError("❌ Timed out waiting for YARA Listing Issues batch to complete.")

        # 8. Upload to Google Drive using the exact filename downloaded from YARA
        upload_to_drive(drive_service, downloaded_path, original_filename)


if __name__ == "__main__":
    run_yara_listing_issues()
