import os, re, json, time, traceback
from collections import Counter
from datetime import datetime, timedelta, timezone
from playwright.sync_api import sync_playwright
import pandas as pd
import gspread
from gspread.utils import rowcol_to_a1

PORTAL_URL = "https://zenedspilot.zhl.in"
USER = os.environ.get("PORTAL_USER", "")
PASS = os.environ.get("PORTAL_PASS", "")
SHEET_ID = os.environ.get("SHEET_ID", "")
TAB = "SR_Data"
LOG_TAB = "Sync_Log"
FILE = "sr.xlsx"
KEY_COLUMN = "SR ID"
STATUS_COLUMN = "SR Status"
CLOSED_STATUSES = {"close", "closed"}   # SRs with these statuses are never updated again
DAYS = 30  # number of days of data to download, counting today

# Columns shown as dates. Add more names to the list if needed,
# for example: ["Call Land Time", "SR creation time", "Dispatched time", "SR closed time"]
DATE_COLUMNS = ["Call Land Time"]
DATE_FORMAT = "dd-mm-yyyy hh:mm:ss"
ISO_DATETIME = re.compile(r"^\d{4}-\d{2}-\d{2}[ T]\d{2}:\d{2}:\d{2}$")

IST = timezone(timedelta(hours=5, minutes=30))
today = datetime.now(IST).date()
START_STR = (today - timedelta(days=DAYS - 1)).strftime("%d %b %Y")
END_STR = today.strftime("%d %b %Y")

print("USER length:", len(USER), "| PASS length:", len(PASS), "| SHEET_ID length:", len(SHEET_ID))
print("Date range wanted:", START_STR, "->", END_STR)

def is_closed(status):
    return str(status).strip().lower() in CLOSED_STATUSES

def log_response(r):
    try:
        if r.request.method in ("POST", "PUT") and r.status >= 400:
            print("Portal error reply:", r.status, r.url)
            print("Reply text:", r.text()[:300])
    except Exception:
        pass

def shown(page, text, wait=3000):
    end = time.time() + wait / 1000
    while time.time() < end:
        loc = page.get_by_text(text, exact=True)
        for i in range(loc.count()):
            if loc.nth(i).is_visible():
                return True
        page.wait_for_timeout(250)
    return False

def first_visible(page, text, wait=15000):
    end = time.time() + wait / 1000
    while time.time() < end:
        loc = page.get_by_text(text, exact=True)
        for i in range(loc.count()):
            if loc.nth(i).is_visible():
                return loc.nth(i)
        page.wait_for_timeout(300)
    raise Exception(f"'{text}' is not visible on the page")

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
    first_visible(page, "MIS", wait=30000)
    page.wait_for_timeout(2000)
    print("Logged in. URL:", page.url)

def open_sr_report(page):
    mis = first_visible(page, "MIS")
    mis.hover()
    if not shown(page, "Operational Reports"):
        mis.click()
        if not shown(page, "Operational Reports"):
            box = mis.bounding_box()
            page.mouse.move(box["x"] - 5, box["y"] + box["height"] / 2)
            page.mouse.move(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2, steps=10)
            if not shown(page, "Operational Reports", 4000):
                raise Exception("MIS menu did not open")
    page.screenshot(path="menu_open.png", full_page=True)

    op = first_visible(page, "Operational Reports")
    op.hover()
    if not shown(page, "SR Report"):
        op.click()
        if not shown(page, "SR Report"):
            raise Exception("SR Report option did not appear")
    page.screenshot(path="menu_sr.png", full_page=True)

    first_visible(page, "SR Report").click()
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
            timezone_id="Asia/Kolkata",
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

def read_report():
    # The portal's Excel has a long sentence in row 1, the real header in row 2.
    raw = pd.read_excel(FILE, header=None)
    hits = raw.index[raw.iloc[:, 0].astype(str).str.strip() == "S. No."]
    if len(hits) == 0:
        raise Exception("Could not find the header row (S. No.) in the downloaded file.")
    idx = hits[0]
    header = [str(c) for c in raw.iloc[idx].tolist()]
    body = raw.iloc[idx + 1:]
    values = [["" if pd.isna(v) else str(v) for v in row] for row in body.itertuples(index=False)]
    note = str(raw.iloc[0, 0]) if idx > 0 else ""
    return header, values, note

def write_rows(ws, start_row, rows, chunk=1500):
    for i in range(0, len(rows), chunk):
        part = rows[i:i + chunk]
        ws.update(values=part, range_name=rowcol_to_a1(start_row + i, 1), value_input_option="USER_ENTERED")

def format_date_columns(ws, header):
    for name in DATE_COLUMNS:
        if name not in header:
            print("Date column not found, skipped:", name)
            continue
        col = header.index(name) + 1
        letter = re.sub(r"\d+", "", rowcol_to_a1(1, col))
        # show the column as dd-mm-yyyy hh:mm:ss
        ws.format(f"{letter}2:{letter}", {"numberFormat": {"type": "DATE_TIME", "pattern": DATE_FORMAT}})
        # turn any old text cells (2026-12-05 16:59:49) into real date-times
        cells = ws.col_values(col, value_render_option="UNFORMATTED_VALUE")
        out, fixed = [], 0
        for v in cells[1:]:
            if isinstance(v, str) and ISO_DATETIME.match(v.strip()):
                out.append([v.strip()])
                fixed += 1
            else:
                out.append([v])
        if fixed:
            ws.update(values=out, range_name=f"{letter}2:{letter}{len(cells)}", value_input_option="USER_ENTERED")
        print(f"Date format applied to '{name}' | text cells converted: {fixed}")

def push_to_sheet():
    header, values, note = read_report()
    print("Rows in download:", len(values), "| Columns:", len(header))
    if len(values) == 0:
        raise Exception("Downloaded file has no data rows, sheet not changed.")
    for col in (KEY_COLUMN, STATUS_COLUMN):
        if col not in header:
            raise Exception(f"No '{col}' column in the downloaded file.")
    id_idx = header.index(KEY_COLUMN)
    st_idx = header.index(STATUS_COLUMN)

    # one row per SR ID from the download (if repeated, the last one wins)
    new_rows = {}
    for row in values:
        if row[id_idx]:
            new_rows[row[id_idx]] = row
    print("Status values in download:", dict(Counter(r[st_idx] for r in new_rows.values())))

    creds = json.loads(os.environ["GCP_CREDS"])
    sh = gspread.service_account_from_dict(creds).open_by_key(SHEET_ID)
    ws = sh.worksheet(TAB)
    sheet_header = ws.row_values(1)

    skipped_closed = replaced = added = open_missing = dup = 0

    if not any(sheet_header):
        print("Sheet is empty: writing everything.")
        rows_out = list(new_rows.values())
        ws.resize(rows=len(rows_out) + 200, cols=len(header) + 2)
        ws.clear()
        write_rows(ws, 1, [header] + rows_out)
        added = len(rows_out)
        total = len(rows_out)
    else:
        if sheet_header[:len(header)] != header:
            raise Exception("The column headers in the sheet differ from the portal file. Sheet not changed.")

        ids = ws.col_values(id_idx + 1)
        sts = ws.col_values(st_idx + 1)

        def status_at(r):
            return sts[r - 1] if r - 1 < len(sts) else ""

        seen, closed_ids = set(), set()
        for r in range(2, len(ids) + 1):
            sid = ids[r - 1]
            if not sid:
                continue
            if sid in seen:
                dup += 1
            seen.add(sid)
            if is_closed(status_at(r)):
                closed_ids.add(sid)

        # open SRs that are in the new download -> delete the old row
        to_delete = [r for r in range(2, len(ids) + 1)
                     if ids[r - 1] in new_rows and ids[r - 1] not in closed_ids]
        replaced = len({ids[r - 1] for r in to_delete})
        skipped_closed = len([sid for sid in new_rows if sid in closed_ids])
        to_append = [row for sid, row in new_rows.items() if sid not in closed_ids]
        added = len(to_append) - replaced
        open_missing = len([r for r in range(2, len(ids) + 1)
                            if ids[r - 1] and ids[r - 1] not in closed_ids and ids[r - 1] not in new_rows])

        runs = []
        for r in to_delete:
            if runs and r == runs[-1][1] + 1:
                runs[-1][1] = r
            else:
                runs.append([r, r])
        if runs:
            reqs = [{"deleteDimension": {"range": {"sheetId": ws.id, "dimension": "ROWS",
                     "startIndex": a - 1, "endIndex": b}}} for a, b in reversed(runs)]
            for i in range(0, len(reqs), 400):
                sh.batch_update({"requests": reqs[i:i + 400]})
        print("Old open rows removed:", len(to_delete))

        last_row = len(ids) - len(to_delete)
        start = last_row + 1
        ws = sh.worksheet(TAB)
        need_rows = start + len(to_append) + 200
        if ws.row_count < need_rows:
            ws.add_rows(need_rows - ws.row_count)
        if ws.col_count < len(header) + 2:
            ws.add_cols(len(header) + 2 - ws.col_count)
        if to_append:
            write_rows(ws, start, to_append)
        total = last_row - 1 + len(to_append)

    print(f"Replaced (were open): {replaced} | New: {added} | Skipped (closed, unchanged): {skipped_closed} | "
          f"Open SRs not in this download: {open_missing} | Duplicate SR IDs in sheet: {dup} | Data rows: {total}")

    format_date_columns(ws, header)

    try:
        log = sh.worksheet(LOG_TAB)
    except gspread.WorksheetNotFound:
        log = sh.add_worksheet(title=LOG_TAB, rows=15, cols=3)
    now = datetime.now(IST).strftime("%d-%b-%Y %H:%M")
    log.update(values=[
        ["Last updated (IST)", now],
        ["Rows in this download", len(new_rows)],
        ["Open SRs replaced", replaced],
        ["New SRs added", added],
        ["Closed SRs left unchanged", skipped_closed],
        ["Open SRs not in this download", open_missing],
        ["Duplicate SR IDs in sheet", dup],
        ["Data rows in sheet", total],
        ["Date range pulled", f"{START_STR} to {END_STR}"],
        ["Portal note", note[:300]],
    ], range_name="A1:B10")

if __name__ == "__main__":
    for attempt in range(2):
        try:
            download_report()
            break
        except Exception as e:
            print("DOWNLOAD ERROR:", repr(e), flush=True)
            if attempt == 1:
                raise
            time.sleep(20)
    try:
        push_to_sheet()
    except Exception as e:
        print("SHEET ERROR TYPE:", type(e).__name__, flush=True)
        print("SHEET ERROR TEXT:", str(e)[:800], flush=True)
        raise
    print("OK", flush=True)
