import os, json, time, traceback
from datetime import datetime
from playwright.sync_api import sync_playwright
import pandas as pd
import gspread

PORTAL_URL = "https://zenedspilot.zhl.in"
USER = os.environ.get("PORTAL_USER", "")
PASS = os.environ.get("PORTAL_PASS", "")
SHEET_ID = os.environ.get("SHEET_ID", "")
TAB = "SR_Data"
FILE = "sr.xlsx"

print("USER length:", len(USER), "| PASS length:", len(PASS), "| SHEET_ID length:", len(SHEET_ID))

def download_report():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        page = browser.new_page(accept_downloads=True)
        try:
            page.goto(f"{PORTAL_URL}/login", timeout=60000)
            page.wait_for_selector("input[type=password]", timeout=30000)

            login_box = page.get_by_placeholder("Login Id")
            pass_box = page.get_by_placeholder("Password")
            login_box.click()
            login_box.type(USER, delay=80)
            pass_box.click()
            pass_box.type(PASS, delay=80)

            print("Login box length:", len(login_box.input_value()))
            print("Password box length:", len(pass_box.input_value()))
            page.screenshot(path="before_login.png", full_page=True)

            page.get_by_role("button", name="Login").click()
            page.wait_for_timeout(8000)
            print("URL after login:", page.url)
            print("Page text:", page.inner_text("body")[:500])
            page.screenshot(path="after_login.png", full_page=True)

            raise Exception("Login test finished. Report steps not added yet.")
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
    download_report()
    push_to_sheet()
    print("OK")
