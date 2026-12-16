"""
Rasi Seeds - MFD Farmer Registration (Final Optimized Version - No Screenshots)

Usage (from D:\\Rasi_MFD_Automation):
    python farmer_registration.py            # fast headless submit mode
    python farmer_registration.py 5          # start at Excel record 5
    python farmer_registration.py --show     # show visible browser window
    python farmer_registration.py --dry-run  # fill only; never submit
    python farmer_registration.py --demo     # test against built-in local demo form URL
"""

import datetime
import http.server
import json
import os
import socketserver
import sys
import threading
from pathlib import Path

from openpyxl import load_workbook
from playwright.sync_api import (
    Error as PlaywrightError,
    TimeoutError as PlaywrightTimeout,
    sync_playwright,
)

# --------------------------------------------------------------------------
# LOAD CONFIGURATION
# --------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
CONFIG_FILE = BASE_DIR / "config.json"

DEFAULT_CONFIG = {
    "form_url": (
        "https://corporate.rasiseeds.com/corporate/FarmerRegisteration/"
        "farmer_register.php?Eventcode=RS7698-1911307&nocache=1797323132065"
    ),
    "event_code": "RS7698-1911307",
    "excel_file": "Rasi_MFD_Farmer_Registration_Final_English.xlsx",
    "sheet_name": "Form_Test_Data",
    "log_sheet_name": "Submitted_Log",
    "fill_gps_from_excel": True,
    "max_consecutive_failures": 3,
    "headless": True,
}


def load_config():
    cfg = dict(DEFAULT_CONFIG)
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE, encoding="utf-8") as f:
            user_cfg = json.load(f)
            cfg.update({k: v for k, v in user_cfg.items() if k in cfg})
    return cfg


CFG = load_config()

TEST_ONLY = "--dry-run" in sys.argv
DEMO_MODE = "--demo" in sys.argv
SHOW_BROWSER = (
    "--show" in sys.argv
    or os.environ.get("RASI_HEADLESS") == "0"
    or not CFG["headless"]
)

EXCEL_FILE = BASE_DIR / CFG["excel_file"]
SHEET_NAME = CFG["sheet_name"]
LOG_SHEET_NAME = CFG["log_sheet_name"]
FILL_GPS_FROM_EXCEL = bool(CFG["fill_gps_from_excel"])
MAX_CONSECUTIVE_FAILURES = int(CFG["max_consecutive_failures"])

DEMO_PORT = 8765
DEMO_FORM_URL = (
    f"http://127.0.0.1:{DEMO_PORT}/farmer_register.php"
    f"?Eventcode={CFG['event_code']}&nocache=1"
)
FORM_URL = DEMO_FORM_URL if DEMO_MODE else CFG["form_url"]

VIEW_SECONDS = 1.5
NAV_TIMEOUT_MS = 20000
FORM_TIMEOUT_MS = 15000

COL = {
    "name": "Name",
    "surname": "Surname",
    "mobile": "Mobile No",
    "village": "Village",
    "land": "Land Holding (acres) [TEST]",
    "rasi": "Used Rasi Products? [TEST]",
    "nonrasi": "Used Non-Rasi Brands? [TEST]",
    "cotton": "Cotton Packets Sown [TEST]",
    "lat": "Latitude [TEST]",
    "lon": "Longitude [TEST]",
    "city": "City [TEST]",
    "district": "District [TEST]",
    "pincode": "Pincode [TEST]",
    "state": "State",
    "event": "Event Code",
}

# --------------------------------------------------------------------------
# BUILT-IN DEMO SERVER (--demo)
# --------------------------------------------------------------------------
DEMO_HTML = """<!doctype html>
<html>
<head><meta charset="utf-8"><title>Demo Rasi Seeds Farmer Registration</title></head>
<body>
  <h2>Demo Rasi Seeds Farmer Registration Form</h2>
  <form id="regForm" onsubmit="event.preventDefault(); document.getElementById('status').innerText='Registration successful!'; this.reset();">
    <input id="name" name="name" placeholder="Name" required><br>
    <input id="surname" name="surname" placeholder="Surname" required><br>
    <input id="mobile" name="mobile" placeholder="Mobile" required><br>
    <select id="village" name="village">
      <option value="">-- Select Village --</option>
      <option value="Telhara">Telhara</option>
      <option value="others">Others</option>
    </select><br>
    <input id="village_others" name="village_others" placeholder="Other Village"><br>
    <input id="land" name="land" placeholder="Land"><br>
    <select id="rasi_product" name="rasi_product"><option value="yes">Yes</option><option value="no">No</option></select><br>
    <select id="nonrasi_product" name="nonrasi_product"><option value="yes">Yes</option><option value="no">No</option></select><br>
    <input id="cotton_sown" name="cotton_sown" placeholder="Cotton Packets"><br>
    <input id="latitude" name="latitude" readonly><br>
    <input id="longitude" name="longitude" readonly><br>
    <input id="district" name="district" readonly><br>
    <input id="city" name="city" value="DemoCity" readonly><br>
    <input id="pincode" name="pincode" readonly><br>
    <input id="state" name="state" readonly><br>
    <button type="submit">Submit</button>
  </form>
  <p id="status"></p>
</body>
</html>"""


def start_demo_server():
    class Handler(http.server.BaseHTTPRequestHandler):
        def do_GET(self):
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.end_headers()
            self.wfile.write(DEMO_HTML.encode("utf-8"))

        def log_message(self, format, *args):
            pass

    server = socketserver.TCPServer(("127.0.0.1", DEMO_PORT), Handler)
    t = threading.Thread(target=server.serve_forever, daemon=True)
    t.start()
    return server


# --------------------------------------------------------------------------
# HELPERS & EXCEL SHEET LOGGING
# --------------------------------------------------------------------------
def clean(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def yes_no(value):
    v = clean(value).lower()
    if v in ("yes", "y", "true", "1"):
        return "yes"
    if v in ("no", "n", "false", "0"):
        return "no"
    raise ValueError(f"Cannot map {value!r} to yes/no")


def get_row_coords(row):
    lat_str = clean(row[COL["lat"]])
    lon_str = clean(row[COL["lon"]])
    if not lat_str or not lon_str:
        raise ValueError("Latitude or Longitude is empty in Excel row")
    return float(lat_str), float(lon_str)


def open_workbook_and_rows():
    """Load rows, read already-submitted mobiles, and prepare Excel log columns."""
    if not EXCEL_FILE.exists():
        raise FileNotFoundError(f"Excel file not found: {EXCEL_FILE}")

    wb = load_workbook(EXCEL_FILE)
    if SHEET_NAME not in wb.sheetnames:
        raise KeyError(f"Sheet {SHEET_NAME!r} not found. Sheets: {wb.sheetnames}")

    ws = wb[SHEET_NAME]
    headers = [clean(cell.value) for cell in ws[1]]

    missing = [c for c in COL.values() if c not in headers]
    if missing:
        raise KeyError(f"Missing Excel columns: {missing}\nFound: {headers}")

    if "Submission Status" not in headers:
        headers.append("Submission Status")
        ws.cell(row=1, column=len(headers), value="Submission Status")
    if "Submitted At" not in headers:
        headers.append("Submitted At")
        ws.cell(row=1, column=len(headers), value="Submitted At")

    status_col_idx = headers.index("Submission Status") + 1
    time_col_idx = headers.index("Submitted At") + 1

    if LOG_SHEET_NAME not in wb.sheetnames:
        log_ws = wb.create_sheet(title=LOG_SHEET_NAME)
        log_ws.append(
            ["Timestamp", "Excel Row", "Mobile No", "Farmer Name", "Village", "District", "Status"]
        )
    else:
        log_ws = wb[LOG_SHEET_NAME]

    submitted_set = set()
    for log_row in log_ws.iter_rows(min_row=2, values_only=True):
        if (
            log_row
            and len(log_row) >= 7
            and clean(log_row[2])
            and clean(log_row[6]).lower() == "submitted"
        ):
            submitted_set.add(clean(log_row[2]))

    rows = []
    for excel_row_num in range(2, ws.max_row + 1):
        vals = [ws.cell(row=excel_row_num, column=c + 1).value for c in range(len(headers))]
        if all(v is None or clean(v) == "" for v in vals):
            continue
        row_dict = dict(zip(headers, vals))
        row_dict["_excel_row"] = excel_row_num
        if clean(row_dict.get("Submission Status")).lower() == "submitted":
            submitted_set.add(clean(row_dict[COL["mobile"]]))
        rows.append(row_dict)

    return wb, ws, log_ws, rows, submitted_set, status_col_idx, time_col_idx


def log_to_sheet(wb, ws, log_ws, row, status_col_idx, time_col_idx, submitted_set, status="Submitted"):
    """Write status and timestamp directly into Form_Test_Data and Submitted_Log."""
    timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    excel_row_num = row["_excel_row"]
    mobile = clean(row[COL["mobile"]])
    full_name = f"{clean(row[COL['name']])} {clean(row[COL['surname']])}"

    ws.cell(row=excel_row_num, column=status_col_idx, value=status)
    ws.cell(row=excel_row_num, column=time_col_idx, value=timestamp)

    log_ws.append(
        [
            timestamp,
            excel_row_num,
            mobile,
            full_name,
            clean(row[COL["village"]]),
            clean(row[COL["district"]]),
            status,
        ]
    )

    try:
        wb.save(EXCEL_FILE)
    except PermissionError as exc:
        raise PermissionError(
            f"Close '{EXCEL_FILE.name}' in Excel before running the script so logs can be saved."
        ) from exc

    if status == "Submitted":
        submitted_set.add(mobile)


# --------------------------------------------------------------------------
# BROWSER FILL & SUBMIT
# --------------------------------------------------------------------------
def wait_for_site_ready(page):
    page.wait_for_selector("#name", state="visible", timeout=FORM_TIMEOUT_MS)
    if not DEMO_MODE:
        try:
            page.wait_for_function(
                "() => { const c = document.querySelector('#city'); return c && c.value.trim() !== ''; }",
                timeout=8000,
            )
        except PlaywrightTimeout:
            pass


def fill_all_fields_fast(page, row):
    """Fill every text, select, and location field in a single browser round-trip."""
    lat, lon = get_row_coords(row)
    payload = {
        "name": clean(row[COL["name"]]),
        "surname": clean(row[COL["surname"]]),
        "mobile": clean(row[COL["mobile"]]),
        "village": clean(row[COL["village"]]),
        "land": clean(row[COL["land"]]),
        "rasi": yes_no(row[COL["rasi"]]),
        "nonrasi": yes_no(row[COL["nonrasi"]]),
        "cotton": clean(row[COL["cotton"]]),
        "lat": str(lat),
        "lon": str(lon),
        "district": clean(row[COL["district"]]),
        "city": clean(row[COL["city"]]),
        "pincode": clean(row[COL["pincode"]]),
        "state": clean(row[COL["state"]]),
        "fill_gps": FILL_GPS_FROM_EXCEL,
    }

    page.evaluate(
        """(d) => {
        const setVal = (sel, val, force = true) => {
            const el = document.querySelector(sel);
            if (!el || val === '') return false;
            if (!force && el.value && el.value.trim() !== '') return true;
            el.removeAttribute('readonly');
            if (el.tagName === 'SELECT') {
                const norm = String(val).trim().toLowerCase();
                for (const opt of el.options) {
                    if (opt.text.trim().toLowerCase() === norm || opt.value.trim().toLowerCase() === norm) {
                        el.value = opt.value;
                        break;
                    }
                }
            } else {
                el.value = String(val);
            }
            el.dispatchEvent(new Event('input', { bubbles: true }));
            el.dispatchEvent(new Event('change', { bubbles: true }));
            return true;
        };

        if (d.fill_gps) {
            setVal('#latitude', d.lat, true);
            setVal('#longitude', d.lon, true);
            setVal('#district', d.district, true);
            setVal('#city', d.city, false);
            setVal('#pincode', d.pincode, false);
            setVal('#state', d.state, false);
        }

        setVal('#name', d.name);
        setVal('#surname', d.surname);
        setVal('#mobile', d.mobile);

        const vSel = document.querySelector('#village');
        if (vSel) {
            const normV = d.village.trim().toLowerCase();
            let matched = null;
            for (const opt of vSel.options) {
                if (opt.text.trim().toLowerCase() === normV || opt.value.trim().toLowerCase() === normV) {
                    matched = opt.value;
                    break;
                }
            }
            if (matched) {
                vSel.value = matched;
                vSel.dispatchEvent(new Event('change', { bubbles: true }));
            } else {
                vSel.value = 'others';
                vSel.dispatchEvent(new Event('change', { bubbles: true }));
                setVal('#village_others', d.village);
            }
        }

        setVal('#land', d.land);
        setVal('#rasi_product', d.rasi);
        setVal('#nonrasi_product', d.nonrasi);
        setVal('#cotton_sown', d.cotton);

        if (d.fill_gps) {
            setVal('#latitude', d.lat, true);
            setVal('#longitude', d.lon, true);
            setVal('#district', d.district, true);
        }
    }""",
        payload,
    )


def submit_and_confirm(page, dialog_messages):
    btn = page.locator(
        "button[type=submit], input[type=submit], button:has-text('Submit'), button:has-text('Register')"
    ).first
    btn.click(timeout=8000)

    try:
        page.wait_for_function(
            """() => {
                const url = location.href.toLowerCase();
                if (['success','thank','registered'].some(k => url.includes(k))) return true;
                const txt = (document.body.innerText || '').toLowerCase();
                if (['successfully','thank you','success'].some(k => txt.includes(k))) return true;
                const nameEl = document.querySelector('#name');
                return nameEl && nameEl.value.trim() === '';
            }""",
            timeout=6000,
        )
        return True
    except PlaywrightTimeout:
        return any(
            any(k in m.lower() for k in ("successfully", "thank you", "success"))
            for m in dialog_messages
        )


# --------------------------------------------------------------------------
# MAIN
# --------------------------------------------------------------------------
def main():
    demo_server = start_demo_server() if DEMO_MODE else None
    if DEMO_MODE:
        print(f"DEMO SERVER RUNNING AT: {DEMO_FORM_URL}")

    wb, ws, log_ws, rows, submitted_set, status_col_idx, time_col_idx = open_workbook_and_rows()
    total = len(rows)
    if total == 0:
        print("No data rows found in Excel sheet.")
        wb.close()
        if demo_server:
            demo_server.shutdown()
        return

    start = 1
    for arg in sys.argv[1:]:
        if arg.isdigit():
            start = max(1, min(int(arg), total))

    initial_lat, initial_lon = get_row_coords(rows[start - 1])

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not SHOW_BROWSER)
        context = browser.new_context(
            viewport={"width": 1280, "height": 800},
            locale="en-IN",
            geolocation={"latitude": initial_lat, "longitude": initial_lon},
            permissions=["geolocation"],
        )

        # Block images, media, and fonts for fast page loads
        context.route(
            "**/*",
            lambda route: route.abort()
            if route.request.resource_type in {"image", "media", "font"}
            else route.continue_(),
        )

        page = context.new_page()
        dialog_messages = []
        page.on("dialog", lambda d: (dialog_messages.append(d.message), d.accept()))

        done, failed, streak = 0, [], 0
        for idx in range(start, total + 1):
            row = rows[idx - 1]
            mobile = clean(row[COL["mobile"]])
            full_name = f"{clean(row[COL['name']])} {clean(row[COL['surname']])}"

            if not TEST_ONLY and mobile in submitted_set:
                print(f"[{idx}/{total}] SKIPPED (already in sheet log): {full_name}")
                continue

            try:
                lat, lon = get_row_coords(row)
                context.set_geolocation({"latitude": lat, "longitude": lon})

                page.goto(FORM_URL, wait_until="domcontentloaded", timeout=NAV_TIMEOUT_MS)
                wait_for_site_ready(page)
                fill_all_fields_fast(page, row)

                if TEST_ONLY:
                    print(f"[{idx}/{total}] DRY-RUN FILLED: {full_name} ({mobile})")
                    page.wait_for_timeout(int(VIEW_SECONDS * 1000))
                else:
                    dialog_messages.clear()
                    if not submit_and_confirm(page, dialog_messages):
                        print(f"[{idx}/{total}] WARNING - submission not confirmed: {full_name}")
                        log_to_sheet(
                            wb, ws, log_ws, row, status_col_idx, time_col_idx, submitted_set,
                            status="Not Confirmed",
                        )
                        failed.append(idx)
                        streak += 1
                        if streak >= MAX_CONSECUTIVE_FAILURES:
                            break
                        continue

                    log_to_sheet(
                        wb, ws, log_ws, row, status_col_idx, time_col_idx, submitted_set,
                        status="Submitted",
                    )
                    print(f"[{idx}/{total}] SUBMITTED & LOGGED TO SHEET: {full_name} ({mobile})")

                done += 1
                streak = 0
            except (PlaywrightTimeout, PlaywrightError, ValueError) as exc:
                err_msg = str(exc).splitlines()[0]
                print(f"[{idx}/{total}] ERROR ({full_name}): {err_msg}")
                if not TEST_ONLY:
                    log_to_sheet(
                        wb, ws, log_ws, row, status_col_idx, time_col_idx, submitted_set,
                        status=f"Error: {err_msg[:60]}",
                    )
                failed.append(idx)
                streak += 1
                if streak >= MAX_CONSECUTIVE_FAILURES:
                    break

        browser.close()

    wb.close()
    if demo_server:
        demo_server.shutdown()

    print(f"\nFinished: {done} processed, {len(failed)} failed. Logs saved in {EXCEL_FILE.name}.")


if __name__ == "__main__":
    main()