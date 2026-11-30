TOURVISTA – Telangana Domestic Tourism Data Analysis & Visualization (2022–2024)
=================================================================================
IBM SkillsBuild & ICT Academy | Data Analytics Project
Sri Indu College of Engineering and Technology

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
 PROJECT FOLDER CONTENTS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  TOURVISTA_SUBMISSION/
  ├── index.html           ← Main dashboard  (open in browser)
  ├── main.py              ← Python entry point / runner
  ├── process_data.py      ← Data cleaning & transformation script
  ├── tourism_data.csv     ← Cleaned flat dataset (District, Year, Month, Visitors)
  ├── data.json            ← Aggregated JSON dataset (used by dashboard)
  ├── requirements.txt     ← Python library dependencies
  └── README.txt           ← This file
  NOTE: Place  da ppt.pptx  in this folder for reference.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
 HOW TO VIEW THE DASHBOARD (Quickest — No Setup)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  1. Double-click  index.html
  2. It opens in Chrome / Edge / Firefox automatically
  3. All 3 dashboards load instantly — no server needed
  4. Requires internet only for Plotly.js CDN on first load

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
 HOW TO RUN THE PYTHON SCRIPTS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  Step 1 — Install dependencies (one time only):
    pip install -r requirements.txt

  Step 2 — Run the main script:
    python main.py                 # Prints summary to console
    python main.py --export        # Also regenerates data.json and tourism_data.csv

  Step 3 — Process raw Excel directly:
    python process_data.py         # Reads domestic 22-24.xlsx → writes data.json

  NOTE: process_data.py expects the Excel file at:
    C:\Users\DELL\Downloads\domestic 22-24.xlsx
  Edit the EXCEL_PATH variable in process_data.py if the path differs.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
 DASHBOARD PAGES
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  Page 1 – Overview
    • 6 KPI Cards
    • Year-Wise Column Chart
    • Monthly Multi-Line Trend
    • Yearly Share Donut
    • Top 10 Districts Horizontal Bar
    • Filters: Year | Month | Reset

  Page 2 – District-Wise Analysis
    • District Monthly Trend Line Chart
    • District Contribution Pie Chart
    • Year-on-Year Stacked Horizontal Bar
    • Filters: Year | District | Reset

  Page 3 – Tourism Insights
    • Monthly Area Chart
    • Annual Growth Line Chart
    • District Treemap
    • Yearly Share Donut
    • 8 Dynamic Key Insights
    • Filter: Year | Reset

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
 DATASET DETAILS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  Source File  : domestic 22-24.xlsx
  Sheet        : Years as Columns
  Columns      : District | Month | 2022 | 2023 | 2024
  Districts    : 31 canonical entries (cleaned from 42 raw variants)
  Years        : 2022, 2023, 2024
  Grand Total  : 207,272,779 domestic tourist visits

  CSV Columns  : District, Year, Month, Visitors
  CSV Rows     : 1,116 data rows (31 districts × 3 years × 12 months)

  Top Districts by Total Visits:
    1. Mulugu                       26,213,551
    2. Hyd-RR-Medchal (2024)        21,744,161
    3. Yadadri Bhongir              19,242,803
    4. Hyd-RR-Medchal (2023)        18,572,694
    5. Rajanna Sircilla             16,288,630

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
 TECHNOLOGIES USED
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  Python 3.x    — Data processing & transformation
  openpyxl      — Excel file reading
  pandas        — Data analysis (optional, for extensions)
  HTML5/CSS3    — Dashboard structure & styling
  JavaScript    — Interactivity & filter logic
  Plotly.js     — All 10 interactive chart types

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
 SYSTEM REQUIREMENTS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  Browser  : Chrome 90+ / Edge 90+ / Firefox 90+
  Python   : 3.8 or higher  (only needed to run .py scripts)
  OS       : Windows 10/11 (tested)
  Screen   : 1280×720 or higher recommended

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
 CONTACT
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━

  Harini Cherka
  harinicherka06@gmail.com
  Sri Indu College of Engineering and Technology
  IBM SkillsBuild & ICT Academy — Data Analytics 2024
