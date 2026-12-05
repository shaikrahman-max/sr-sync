import os, json, time, traceback
from datetime import datetime
from playwright.sync_api import sync_playwright
import pandas as pd
import gspread

PORTAL_URL = "https://yourportal.com"      # change this
USER = os.environ["PORTAL_USER"]
PASS = os.environ["PORTAL_PASS"]
SHEET_ID = os.environ["SHEET_ID"]
TAB = "SR_Data"
FILE = "sr.xlsx"

def download_report():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page(accept_downloads=True)
        try:
            page.goto(f"{PORTAL_URL}/login", timeout=60000)
            page.fill("#username", USER)          # change selectors
            page.fill("#password", PASS)
            page.click("button[type=submit]")
            page.wait_for_load_state("networkidle")

            page.goto(f"{PORTAL_URL}/reports/sr")
            with page.expect_download(timeout=120000) as d:
                page.click("text=Export to Excel")
            d.value.save_as(FILE)
        except Exception:
            page.screenshot(path="error.png", full_page=True)
            raise
        finally:
            browser.close()

def push_to_sheet():
    df = pd.read_excel(FILE).fillna("").astype(str)
    creds = json.loads(os.environ["GCP_CREDS"])
    ws = gspread.service_account_from_dict(creds).open_by_key(SHEET_ID).worksheet(TAB)
    ws.clear()
    ws.update([df.columns.tolist()] + df.values.tolist(), value_input_option="USER_ENTERED")
    ws.update_acell("Z1", f"Last updated: {datetime.now():%d-%b-%Y %H:%M} UTC")

if __name__ == "__main__":
    for attempt in range(3):
        try:
            download_report()
            push_to_sheet()
            print("OK")
            break
        except Exception:
            traceback.print_exc()
            if attempt == 2:
                raise
            time.sleep(60)
