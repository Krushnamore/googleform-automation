Rasi MFD Farmer Registration Automation
=======================================

Updated behavior
----------------
1. Reads farmer records from the included Excel workbook.
2. Opens the Rasi Seeds farmer registration form.
3. Waits for the site's location lookup to finish.
4. Fills the farmer fields from Excel.
5. Does NOT require or check any Verification column.
6. In normal mode, clicks Submit automatically immediately after filling.
7. Waits for a success indication before logging the submission.
8. After successful filing, sets the displayed latitude/longitude to Telhara:
   Latitude: 21.02694
   Longitude: 76.83889
9. Browser geolocation is configured for Telhara for the next form load.
10. Continues automatically to the next Excel row.

Run
---
Normal automatic submission:
    run.bat

Or:
    python farmer_registration.py

Start from a specific Excel record:
    python farmer_registration.py 5

Dry run (fills but DOES NOT submit):
    python farmer_registration.py --dry-run

Environment variables
---------------------
RASI_FORM_URL   Override the form URL if needed.
RASI_HEADLESS=1 Run Chromium without showing the browser.

Duplicate protection
--------------------
submitted_log.csv is used to avoid submitting the same mobile number twice.
If a submission cannot be confirmed, the row is not added to the log.

Important
---------
Use only with records and submissions you are authorized to process.
The included workbook may contain TEST data; review it before using normal submit mode.
