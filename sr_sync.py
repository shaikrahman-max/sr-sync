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

def set_value(box, value):
    box.evaluate("""(el, v) => {
        const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
        setter.call(el, v);
        el.dispatchEvent(new Event('input', {bubbles: true}));
        el.dispatchEvent(new Event('change', {bubbles: true}));
        el.dispatchEvent(new Event('blur', {bubbles: true}));
    }""", value)

def download_report():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            viewport={"width": 1366, "height": 768},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36",
            accept_downloads=True,
        )
        page = context.new_page()
        try:
            page.goto(f"{PORTAL_URL}/login", wait_until="networkidle", timeout=60000)
            page.wait_for_selector("input[type=password]", timeout=30000)
            page.wait_for_timeout(3000)

            print("Inputs found:", page.locator("input").count())
            print("Input HTML:", page.locator("input").evaluate_all("els => els.map(e => e.outerHTML)"))

            user_box = page.locator("input:not([type=password]):visible").first
            pass_box = page.locator("input[type=password]:visible").first

            user_box.click()
            page.keyboard.type(USER, delay=100)
            pass_box.click()
            page.keyboard.type(PASS, delay=100)
            print("After typing -> login box:", len(user_box.input_value()), "| password box:", len(pass_box.input_value()))

            if len(user_box.input_value()) == 0:
                set_value(user_box, USER)
            if len(pass_box.input_value()) == 0:
                set_value(pass_box, PASS)
            print("After fallback -> login box:", len(user_box.input_value()), "| password box:", len(pass_box.input_value()))

            page.screenshot(path="before_login.png", full_page=True)

            page.get_by_role("button", name="Login").click()
            page.wait_for_timeout(8000)
                        def log_response(r):
                try:
                    if r.request.method in ("POST", "PUT"):
                        print("Portal reply:", r.status, r.url)
                        if r.status >= 400:
                            print("Reply text:", r.text()[:300])
                except Exception:
                    pass
            page.on("response", log_response)

            page.get_by_role("button", name="Login").click()
            try:
                page.wait_for_url(lambda u: "login" not in u, timeout=40000)
            except Exception:
                print("Still on login page after 40 seconds")
            page.wait_for_timeout(3000)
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
