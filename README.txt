GST Search by PAN - Streamlit tool
==================================

What it does
- Paste one or many PANs (one per line or comma-separated), or upload an Excel/CSV list.
  Pasted GSTINs work too - their PAN is used.
- For each PAN, type the CAPTCHA shown (fetched live from the GST portal) and press Enter.
  The next PAN loads automatically. "Skip" moves past a PAN; "Redo" searches the list again.
- Results table: S. No., PAN, GSTIN/UIN, GSTIN/UIN Status, State Code, State.
  Every column has an Excel-style filter / sort button. "Copy" copies the rows shown.
- "Download Excel" (with filters on every column + a PAN Summary sheet) and "Download PDF".

How to run (Windows)
1. Install Python 3.9+ from python.org (tick "Add Python to PATH").
2. Unzip this folder and double-click run_app.bat
   (first run installs the libraries, then opens the app in your browser).

Or from a terminal in this folder:
   pip install -r requirements.txt
   streamlit run app.py

Notes
- The GST portal requires a CAPTCHA for every search, so each PAN needs one CAPTCHA.
- The app needs internet access to services.gst.gov.in.
