import os, json, time, traceback
from datetime import datetime, timedelta, timezone
from playwright.sync_api import sync_playwright
import pandas as pd
import gspread

PORTAL_URL = "https://zenedspilot.zhl.in"
USER = os.environ.get("PORTAL_USER", "")
PASS = os.environ.get("PORTAL_PASS", "")
SHEET_ID = os.environ.get("SHEET_ID", "")
TAB = "SR_Data"
LOG_TAB = "Sync_Log"
FILE = "sr.xlsx"
DAYS = 30  # number of days of data to download, counting today

IST = timezone(timedelta(hours=5, minutes=30))
today = datetime.now(IST).date()
START_STR = (today - timedelta(days=DAYS - 1)).strftime("%d %b %Y")
END_STR = today.strftime("%d %b %Y")

print("USER length:", len(USER), "| PASS length:", len(PASS), "| SHEET_ID length:", len(SHEET_ID))
print("Date range wanted:", START_STR, "->", END_STR)

def log_response(r):
    try:
        if r.request.method in ("POST", "PUT") and r.status >= 400:
            print("Portal error reply:", r.status, r.url)
            print("Reply text:", r.text()[:300])
    except Exception:
        pass

def login(page):
    page.goto(f"{PORTAL_URL}/login", wait_until="networkidle", timeout=60000)
    page.wait_for_selector("input[type=password]", timeout=30000)
    page.wait_for_timeout(3000)
    user_box = page.locator("input:not([type=password]):visible").first
    pass_box = page.locator("input[type=password]:visible").first
    user_box.click()
    page.keyboard.type(USER, delay=100)
    pass_box.click()
    page.keyboard.type(PASS, delay=100)
    page.get_by_role("button", name="Login").click()
    page.wait_for_url(lambda u: "login" not in u, timeout=40000)
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(2000)
    print("Logged in. URL:", page.url)

def open_sr_report(page):
    page.get_by_text("MIS", exact=True).first.hover()
    page.wait_for_timeout(800)
    page.get_by_text("Operational Reports", exact=True).first.hover()
    page.wait_for_timeout(800)
    page.get_by_text("SR Report", exact=True).first.click()
    page.wait_for_selector("text=Generate Report", timeout=30000)
    page.wait_for_timeout(2000)
    print("SR Report page opened. URL:", page.url)

def set_dates(page):
    start_box = page.get_by_placeholder("Start Date")
    end_box = page.get_by_placeholder("End Date")
    if start_box.count() == 0:
        boxes = page.locator(".ant-picker-input input")
        start_box, end_box = boxes.nth(0), boxes.nth(1)
    start_box.click()
    page.keyboard.press("Control+A")
    page.keyboard.type(START_STR, delay=60)
    page.keyboard.press("Enter")
    page.wait_for_timeout(600)
    end_box.click()
    page.keyboard.press("Control+A")
    page.keyboard.type(END_STR, delay=60)
    page.keyboard.press("Enter")
    page.wait_for_timeout(600)
    got = (start_box.input_value(), end_box.input_value())
    print("Dates in the boxes:", got)
    page.screenshot(path="dates_set.png", full_page=True)
    if got != (START_STR, END_STR):
        raise Exception(f"Dates not set correctly: {got}")

def download_report():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            viewport={"width": 1366, "height": 768},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36",
            accept_downloads=True,
        )
        page = context.new_page()
        page.on("response", log_response)
        try:
            login(page)
            page.screenshot(path="after_login.png", full_page=True)

            open_sr_report(page)
            page.screenshot(path="report_page.png", full_page=True)

            set_dates(page)

            page.get_by_role("button", name="Generate Report").click()
            page.wait_for_selector("text=Generated number of records", timeout=180000)
            page.wait_for_timeout(1500)
            print("Records line:", page.locator("text=Generated number of records").first.inner_text())
            page.screenshot(path="after_generate.png", full_page=True)

            with page.expect_download(timeout=180000) as d:
                page.get_by_text("Excel", exact=True).first.click()
            d.value.save_as(FILE)
            print("Downloaded:", d.value.suggested_filename, os.path.getsize(FILE), "bytes")
        except Exception:
            page.screenshot(path="error.png", full_page=True)
            raise
        finally:
            browser.close()

def push_to_sheet():
    df = pd.read_excel(FILE).fillna("").astype(str)
    print("Rows:", len(df), "| Columns:", len(df.columns))
    if len(df) == 0:
        raise Exception("Downloaded file has no rows, sheet not changed.")
    creds = json.loads(os.environ["GCP_CREDS"])
    sh = gspread.service_account_from_dict(creds).open_by_key(SHEET_ID)
    ws = sh.worksheet(TAB)
    ws.clear()
    ws.update([df.columns.tolist()] + df.values.tolist(), value_input_option="USER_ENTERED")
    try:
        log = sh.worksheet(LOG_TAB)
    except gspread.WorksheetNotFound:
        log = sh.add_worksheet(title=LOG_TAB, rows=10, cols=3)
    now = datetime.now(IST).strftime("%d-%b-%Y %H:%M")
    log.update_acell("A1", "Last updated (IST)")
    log.update_acell("B1", now)
    log.update_acell("A2", "Rows")
    log.update_acell("B2", len(df))
    log.update_acell("A3", "Date range")
    log.update_acell("B3", f"{START_STR} to {END_STR}")

if __name__ == "__main__":
    for attempt in range(2):
        try:
            download_report()
            push_to_sheet()
            print("OK")
            break
        except Exception:
            traceback.print_exc()
            if attempt == 1:
                raise
            time.sleep(20)
