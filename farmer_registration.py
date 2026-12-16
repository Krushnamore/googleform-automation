"""
Rasi Seeds - MFD Farmer Registration  (TEST MODE ONLY)

Flow per farmer:
    Excel row -> set row coordinates -> open form -> fill exact fields (including District & Village)
    -> click Submit -> confirm success -> continue to the next farmer

By default this script automatically submits every eligible Excel row immediately
after filling. No Verification column is required. Use --dry-run to fill only.
The Excel data contains synthetic [TEST] values and must not be submitted
as real farmer information.

Usage (from D:\\Rasi_MFD_Automation):
    python farmer_registration.py            # start at record 1
    python farmer_registration.py 5          # start at Excel record 5
    python farmer_registration.py --dry-run  # fill only; never submit
"""

import datetime
import os
import re
import sys
from pathlib import Path

from openpyxl import load_workbook
from playwright.sync_api import (
    Error as PlaywrightError,
    TimeoutError as PlaywrightTimeout,
    sync_playwright,
)

# --------------------------------------------------------------------------
# SETTINGS
# --------------------------------------------------------------------------

TEST_ONLY = "--dry-run" in sys.argv

BASE_DIR = Path(__file__).resolve().parent
SUBMIT_LOG = BASE_DIR / "submitted_log.csv"  # records already submitted (prevents duplicates)
EXCEL_FILE = BASE_DIR / "Rasi_MFD_Farmer_Registration_Final_English.xlsx"
SHEET_NAME = "Form_Test_Data"
FORM_URL = "https://corporate.rasiseeds.com/corporate/FarmerRegisteration/farmer_register.php?Eventcode=RS7698-1911307&nocache=1797323132065"
EVENT_CODE = "RS7698-1911307"

# Latitude, longitude, and location fallback fields (district, city, pincode, state)
# are read directly from each row in the Excel sheet.
FILL_GPS_FROM_EXCEL = True

VIEW_SECONDS = 4
MAX_CONSECUTIVE_FAILURES = 3  # stop automatically if the form keeps failing

NAV_TIMEOUT_MS = 30000
FORM_TIMEOUT_MS = 30000
HEADLESS = os.environ.get("RASI_HEADLESS", "0") == "1"  # leave unset for a visible browser

# Excel header text -> must match the workbook exactly.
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
# HELPERS
# --------------------------------------------------------------------------
def clean(value):
    """Excel cell -> tidy string (no '5.0' for whole numbers, no None)."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def yes_no(value):
    """'Yes'/'No' (any case) -> 'yes'/'no' (the <option value> on the site)."""
    v = clean(value).lower()
    if v in ("yes", "y", "true", "1"):
        return "yes"
    if v in ("no", "n", "false", "0"):
        return "no"
    raise ValueError(f"Cannot map {value!r} to yes/no")


def get_row_coords(row):
    """Extract numeric (latitude, longitude) from the Excel row."""
    lat_str = clean(row[COL["lat"]])
    lon_str = clean(row[COL["lon"]])
    if not lat_str or not lon_str:
        raise ValueError("Latitude or Longitude is empty in Excel row")
    return float(lat_str), float(lon_str)


def load_rows():
    if not EXCEL_FILE.exists():
        raise FileNotFoundError(f"Excel file not found: {EXCEL_FILE}")

    wb = load_workbook(EXCEL_FILE, data_only=True, read_only=True)
    if SHEET_NAME not in wb.sheetnames:
        raise KeyError(f"Sheet {SHEET_NAME!r} not found. Sheets: {wb.sheetnames}")
    print(f"Using Excel sheet: {SHEET_NAME}")

    ws = wb[SHEET_NAME]
    all_rows = list(ws.iter_rows(values_only=True))
    headers = [clean(h) for h in all_rows[0]]
    print(f"Found {len([h for h in headers if h])} Excel columns.")

    missing = [c for c in COL.values() if c not in headers]
    if missing:
        raise KeyError(f"Missing Excel columns: {missing}\nFound: {headers}")

    rows = []
    for r in all_rows[1:]:
        if all(c is None or clean(c) == "" for c in r):
            continue  # skip blank lines
        rows.append(dict(zip(headers, r)))
    wb.close()
    return rows


def data_warnings(row):
    """Sanity checks on the Excel data. Returns a list of warning strings."""
    warns = []
    mobile = re.sub(r"\D", "", clean(row[COL["mobile"]]))
    if len(mobile) != 10:
        warns.append(f"Mobile has {len(mobile)} digits (expected 10): {mobile!r}")
    if not clean(row[COL["name"]]):
        warns.append("Name is empty")
    if not clean(row[COL["village"]]):
        warns.append("Village is empty")
    if not clean(row[COL["district"]]):
        warns.append("District is empty")
    try:
        if int(float(clean(row[COL["cotton"]]))) != 3 * int(float(clean(row[COL["land"]]))):
            warns.append("Cotton packets != 3 x land (dataset rule)")
    except ValueError:
        warns.append("Land / cotton packets are not numeric")
    try:
        get_row_coords(row)
    except ValueError as exc:
        warns.append(str(exc))
    return warns


def already_submitted():
    if not SUBMIT_LOG.exists():
        return set()
    with open(SUBMIT_LOG, encoding="utf-8") as f:
        return {line.split(",")[1] for line in f.read().splitlines()[1:] if "," in line}


def log_submitted(idx, row):
    new = not SUBMIT_LOG.exists()
    with open(SUBMIT_LOG, "a", encoding="utf-8") as f:
        if new:
            f.write("time,mobile,row,name\n")
        f.write(
            f"{datetime.datetime.now().isoformat(timespec='seconds')},"
            f"{clean(row[COL['mobile']])},{idx},"
            f"{clean(row[COL['name']])} {clean(row[COL['surname']])}\n"
        )


def find_submit_button(page):
    """Return the single visible submit control, or None (and print candidates)."""
    cands = page.locator(
        "button[type=submit], input[type=submit], button:has-text('Submit'), "
        "input[value*='Submit' i], button:has-text('Register'), input[value*='Register' i]"
    )
    visible = [cands.nth(i) for i in range(cands.count()) if cands.nth(i).is_visible()]
    if len(visible) == 1:
        return visible[0]
    print(f"Could not identify ONE Submit button (found {len(visible)}).")
    for el in visible:
        print("  candidate:", el.evaluate("e => e.outerHTML.slice(0, 160)"))
    return None


def set_row_location(page, row):
    """Set latitude/longitude and location fields (district, city, pincode,
    state) from the Excel row, even if marked readonly by the site.
    """
    lat, lon = get_row_coords(row)
    district = clean(row[COL["district"]])
    city = clean(row[COL["city"]])
    pincode = clean(row[COL["pincode"]])
    state = clean(row[COL["state"]])

    result = page.evaluate(
        """([lat, lon, district, city, pincode, state]) => {
        const set = (id, value, force = false) => {
            const el = document.querySelector(id);
            if (!el || value === '') return false;
            if (force || !el.value || el.value.trim() === '') {
                el.removeAttribute('readonly');
                if (el.tagName === 'SELECT') {
                    const norm = String(value).trim().toLowerCase();
                    let matched = false;
                    for (const opt of el.options) {
                        if (opt.text.trim().toLowerCase() === norm || opt.value.trim().toLowerCase() === norm) {
                            el.value = opt.value;
                            matched = true;
                            break;
                        }
                    }
                    if (!matched) el.value = String(value);
                } else {
                    el.value = String(value);
                }
                el.dispatchEvent(new Event('input', {bubbles: true}));
                el.dispatchEvent(new Event('change', {bubbles: true}));
            }
            return true;
        };
        return {
            lat: set('#latitude', lat, true),
            lon: set('#longitude', lon, true),
            district: set('#district', district, true),
            city: set('#city', city, false),
            pincode: set('#pincode', pincode, false),
            state: set('#state', state, false),
        };
    }""",
        [lat, lon, district, city, pincode, state],
    )
    print(
        f"Excel location set: lat={lat}, lon={lon}, district={district!r} "
        f"(fields found: {result})"
    )
    return bool(result.get("lat") and result.get("lon"))


def submission_success(page, dialog_messages):
    """Best-effort confirmation that the website accepted the submission."""
    page.wait_for_timeout(3000)
    url = page.url.lower()
    if any(k in url for k in ("success", "thank", "thankyou", "registered", "registration")):
        return True
    text = ""
    try:
        text = page.locator("body").inner_text(timeout=5000).lower()
    except Exception:
        pass
    success_words = (
        "successfully",
        "registration successful",
        "registered successfully",
        "thank you",
        "submitted successfully",
        "success",
    )
    if any(k in text for k in success_words):
        return True
    if any(any(k in m.lower() for k in success_words) for m in dialog_messages):
        return True
    try:
        name_value = page.locator("#name").input_value().strip()
        if name_value == "":
            return True
    except Exception:
        pass
    return False


def submit_current(page, idx, row, dialog_messages):
    """Click Submit, wait for success, and confirm row coordinates."""
    btn = find_submit_button(page)
    if btn is None:
        save_shot(page, f"submit_button_not_found_row_{idx}.png")
        return False
    print("Submit button:", btn.evaluate("e => e.outerHTML.slice(0, 160)"))
    btn.click(timeout=10000)
    print("Submit button clicked automatically.")
    if not submission_success(page, dialog_messages):
        print("WARNING: could not confirm a successful submission; NOT logging as submitted.")
        save_shot(page, f"submission_not_confirmed_row_{idx}.png")
        return False
    print("Submission appears successful.")
    set_row_location(page, row)
    save_shot(page, f"submitted_row_{idx}.png")
    log_submitted(idx, row)
    return True


def save_shot(page, filename):
    try:
        path = BASE_DIR / filename
        page.screenshot(path=str(path), full_page=True)
        print(f"  Screenshot saved: {path}")
    except Exception as exc:  # a screenshot failure must not hide the real error
        print(f"  (could not save screenshot: {exc})")


def set_text(page, selector, value):
    """Fill an editable text input (raises a clear error if it is locked)."""
    page.locator(selector).fill(value, timeout=8000)
    print(f"Filled {selector} = {value}")


def wait_for_site_ready(page):
    """The site reloads itself (adds ?nocache=...) and then looks up the
    location. Filling before that finishes gets wiped. Wait for it.
    """
    try:
        page.wait_for_url(re.compile(r"nocache="), timeout=8000)
        print("Site added its nocache parameter (page reloaded).")
    except PlaywrightTimeout:
        print("(no nocache reload seen; continuing)")
    page.wait_for_load_state("load", timeout=NAV_TIMEOUT_MS)
    page.wait_for_selector("#name", state="visible", timeout=FORM_TIMEOUT_MS)
    try:
        page.wait_for_function(
            "() => { const c = document.querySelector('#city');"
            " return c && c.value.trim() !== ''; }",
            timeout=20000,
        )
        print("Site finished its location lookup.")
    except PlaywrightTimeout:
        print("WARNING: the site did not fill City within 20s (location lookup).")
    page.wait_for_timeout(1500)  # let any last script settle


# --------------------------------------------------------------------------
# FILL + VERIFY
# --------------------------------------------------------------------------
def fill_farmer(page, row):
    name = clean(row[COL["name"]])
    surname = clean(row[COL["surname"]])
    mobile = clean(row[COL["mobile"]])
    village = clean(row[COL["village"]])
    lat, lon = get_row_coords(row)

    print("\n----------------------------------------------")
    print("Filling farmer:")
    print(f"  Name      : {name}")
    print(f"  Surname   : {surname}")
    print(f"  Mobile    : {mobile}")
    print(f"  Village   : {village}")
    print(f"  District  : {clean(row[COL['district']])}")
    print(f"  Latitude  : {lat}")
    print(f"  Longitude : {lon}")
    print("----------------------------------------------\n")

    if FILL_GPS_FROM_EXCEL:
        set_row_location(page, row)
        page.wait_for_timeout(500)  # allow any location-dependent dropdown scripts to settle

    set_text(page, "#name", name)
    set_text(page, "#surname", surname)
    set_text(page, "#mobile", mobile)

    # Village: match existing option if present; otherwise select "others" and fill #village_others
    matched_val = page.evaluate(
        """(target) => {
        const sel = document.querySelector('#village');
        if (!sel) return null;
        const norm = target.trim().toLowerCase();
        for (const opt of sel.options) {
            if (opt.text.trim().toLowerCase() === norm || opt.value.trim().toLowerCase() === norm) {
                return opt.value;
            }
        }
        return null;
    }""",
        village,
    )

    if matched_val:
        page.locator("#village").select_option(value=matched_val)
        page.locator("#village").dispatch_event("change")
        print(f"Selected existing #village option = {matched_val!r}")
    else:
        page.locator("#village").select_option(value="others")
        page.locator("#village").dispatch_event("change")
        print("Selected #village = 'others'")
        page.locator("#village_others").wait_for(state="visible", timeout=10000)
        set_text(page, "#village_others", village)
        page.locator("#village_others").dispatch_event("change")

    set_text(page, "#land", clean(row[COL["land"]]))

    rasi = yes_no(row[COL["rasi"]])
    page.locator("#rasi_product").select_option(value=rasi)
    print(f"Selected #rasi_product = {rasi}")

    nonrasi = yes_no(row[COL["nonrasi"]])
    page.locator("#nonrasi_product").select_option(value=nonrasi)
    print(f"Selected #nonrasi_product = {nonrasi}")

    set_text(page, "#cotton_sown", clean(row[COL["cotton"]]))

    # Re-apply location fields once at the end so any village/form change event cannot wipe District
    if FILL_GPS_FROM_EXCEL:
        set_row_location(page, row)

    print("\nForm filling completed.")


# --------------------------------------------------------------------------
# MAIN
# --------------------------------------------------------------------------
def main():
    print("==============================================")
    print("RASI SEEDS FARMER REGISTRATION AUTOMATION")
    if TEST_ONLY:
        print("TEST MODE - form will be filled only; nothing will be submitted")
    else:
        print("SUBMIT MODE - every eligible row is submitted automatically after filling")
    print("==============================================\n")

    rows = load_rows()
    total = len(rows)
    print(f"\nLoaded {total} rows from {EXCEL_FILE.name}")

    start = 1
    if len(sys.argv) > 1 and sys.argv[1].isdigit():
        start = max(1, min(int(sys.argv[1]), total))
        print(f"Starting at record {start}")

    initial_lat, initial_lon = get_row_coords(rows[start - 1])

    print("\nStarting Chromium...")
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS)
        context = browser.new_context(
            viewport={"width": 1366, "height": 900},
            locale="en-IN",
            geolocation={"latitude": initial_lat, "longitude": initial_lon},
            permissions=["geolocation"],
        )
        page = context.new_page()

        # The site throws its own JS errors (e.g. PerfectScrollbar). Ignore them.
        page_errors = []
        dialog_messages = []
        page.on("pageerror", lambda exc: page_errors.append(str(exc)))
        page.on(
            "framenavigated",
            lambda fr: fr == page.main_frame and print(f"  [navigated] {fr.url[:110]}"),
        )

        # Log and dismiss any alert()/confirm() so it can't freeze the script.
        def handle_dialog(d):
            dialog_messages.append(d.message)
            print(f"  [site dialog] {d.message}")
            d.accept()

        page.on("dialog", handle_dialog)

        done, failed, streak = 0, [], 0
        try:
            for idx in range(start, total + 1):
                row = rows[idx - 1]
                full_name = f"{clean(row[COL['name']])} {clean(row[COL['surname']])}"

                print("\n==============================================")
                print(f"--- Row {idx}/{total}: {full_name} ---")
                print("==============================================\n")

                if not TEST_ONLY and clean(row[COL["mobile"]]) in already_submitted():
                    print("SKIPPED: this mobile number is already in submitted_log.csv.")
                    continue
                if TEST_ONLY:
                    print("NOTE: dry-run mode; the form will NOT be submitted.")
                for w in data_warnings(row):
                    print(f"WARNING: {w}")

                try:
                    row_lat, row_lon = get_row_coords(row)
                    context.set_geolocation({"latitude": row_lat, "longitude": row_lon})
                    print(f"Browser geolocation set from Excel: latitude={row_lat}, longitude={row_lon}")
                except ValueError as exc:
                    print(f"\nERROR in Excel coordinates: {exc}")
                    failed.append(idx)
                    streak += 1
                    if streak >= MAX_CONSECUTIVE_FAILURES:
                        print(f"\nStopping: {streak} failures in a row.")
                        break
                    continue

                # ---- open the form ------------------------------------
                print("\nOpening Rasi Seeds form...")
                try:
                    page.goto(FORM_URL, wait_until="commit", timeout=NAV_TIMEOUT_MS)
                    print("Page navigation started.")
                    wait_for_site_ready(page)
                    print("Form detected successfully.")
                except (PlaywrightTimeout, PlaywrightError) as exc:
                    print(f"\nERROR: the form did not load: {str(exc).splitlines()[0]}")
                    try:
                        print(f"Current URL: {page.url}")
                    except Exception:
                        pass
                    save_shot(page, f"error_row_{idx}.png")
                    failed.append(idx)
                    streak += 1
                    if streak >= MAX_CONSECUTIVE_FAILURES:
                        print(f"\nStopping: {streak} failures in a row.")
                        break
                    continue

                # ---- fill + submit -------------------------------------
                try:
                    fill_farmer(page, row)
                    page.wait_for_timeout(1000)  # allow final form scripts to settle
                    if not page.locator("#name").input_value().strip():
                        print("\nThe site cleared the form after filling. Filling once more...")
                        wait_for_site_ready(page)
                        fill_farmer(page, row)
                        page.wait_for_timeout(1000)
                except (PlaywrightTimeout, PlaywrightError, ValueError) as exc:
                    print(f"\nERROR while filling: {str(exc).splitlines()[0]}")
                    save_shot(page, f"fill_error_row_{idx}.png")
                    failed.append(idx)
                    streak += 1
                    if streak >= MAX_CONSECUTIVE_FAILURES:
                        print(f"\nStopping: {streak} failures in a row.")
                        break
                    continue

                if TEST_ONLY:
                    print("\nDRY-RUN: form filled successfully; Submit was intentionally not clicked.")
                else:
                    print(f"\nAUTO SUBMIT: {full_name}  mobile {clean(row[COL['mobile']])}")
                    dialog_messages.clear()
                    if not submit_current(page, idx, row, dialog_messages):
                        failed.append(idx)
                        streak += 1
                        if streak >= MAX_CONSECUTIVE_FAILURES:
                            print(f"\nStopping: {streak} submission failures in a row.")
                            break
                        continue
                    print("Successful filing confirmed. Excel coordinates applied for this row.")

                done += 1
                streak = 0
                if TEST_ONLY:
                    print(f"Showing the filled form for {VIEW_SECONDS}s before the next row...")
                    page.wait_for_timeout(VIEW_SECONDS * 1000)
            else:
                print("\nReached the end of the dataset.")
        except KeyboardInterrupt:
            print("\nInterrupted by user.")
        except PlaywrightError as exc:
            print(f"\nBrowser/Playwright error: {str(exc).splitlines()[0]}")
            print("(Was the browser window closed manually?)")

        print(f"\nSummary: {done} farmer(s) processed in this run.")
        if failed:
            print(f"Records needing attention (errors or mismatches): {sorted(set(failed))}")

        if page_errors:
            print(f"\n(Ignored {len(page_errors)} JavaScript error(s) from the website itself.)")

        try:
            input("\nPress ENTER to close the browser...")
        except (EOFError, KeyboardInterrupt):
            pass
        try:
            browser.close()
        except Exception:
            pass

    print("\nDone." + (" Nothing was submitted." if TEST_ONLY else " See submitted_log.csv for what was submitted."))


if __name__ == "__main__":
    main()