============================================================
  835 EDI to Excel Converter
  Setup & Usage Instructions
============================================================

FOLDER CONTENTS
---------------
  835_to_excel.py      - Main application
  setup_and_run.bat    - First-time setup (run this FIRST)
  RUN_APP.bat          - Daily launcher (run this after setup)
  README.txt           - This file


FIRST TIME SETUP (Do this once)
--------------------------------
1. Make sure all files are in the SAME folder.

2. Double-click  setup_and_run.bat

   - If Python is NOT installed:
       * A browser will open to python.org
       * Download Python 3.x (Windows 64-bit installer)
       * IMPORTANT: Check "Add Python to PATH" during install
       * After install, run setup_and_run.bat again

   - If Python IS installed:
       * setup will install openpyxl automatically
       * The app window will open when done

3. Setup is complete. You're ready to use the app.


DAILY USE
----------
Double-click  RUN_APP.bat  to open the app anytime.

Or right-click RUN_APP.bat > Send To > Desktop (create shortcut)
to add a desktop shortcut.


USING THE APP
--------------
1. Click Browse next to "Input File"
2. Select your .835 file
3. The output filename is auto-filled (same folder as input)
4. Click  Convert to Excel
5. When done, click  Open Excel File


SUPPORTED FILE FORMATS
------------------------
  .835   Standard 835 EDI files
  .txt   Text-based 835 files
  .edi   EDI formatted files
  .dat   Data files in 835 format

Both tilde (~) delimited and space-delimited formats supported.


TROUBLESHOOTING
----------------
"Python not found"
  -> Run setup_and_run.bat and install Python from python.org
  -> Make sure to check "Add Python to PATH" during install

"No 835 transactions found"
  -> Verify the file is a valid 835 EDI remittance file

"Permission denied saving Excel"
  -> Close the Excel file if it is already open
  -> Try saving to a different folder (e.g. Desktop)

App does not open
  -> Right-click RUN_APP.bat and select "Run as administrator"

============================================================
