
  BUS PRICING FLAG SYSTEM — QUICK START GUIDE
  Handles 8 lakh rows / 150MB CSV in ~30–60 seconds


STEP 1 — INSTALL DEPENDENCIES (one time only)
─────────────────────────────────────────────
  pip install -r requirements.txt



STEP 2 — RUN THE SCRIPT
────────────────────────

  Basic (uses "Flixbus" as your operator):
 


  With all options:

      python pricing_flag_automation.py                                       
        --input       your_150mb_file.csv     # your CSV file path         
        --our-operator "Flixbus"              # your operator's exact name 
        --threshold    20                     # % deviation for flag       
        --output       pricing_results.xlsx   # output Excel filename     
        --chunk-size   100000                 # rows per chunk (optional)
  

  Just want a quick console summary (no Excel write)?
  ┌──────────────────────────────────────────────────────────┐
  │  python pricing_flag_automation.py --input data.csv      │
  │      --summary-only                                      │
  └──────────────────────────────────────────────────────────┘


STEP 3 — OUTPUTS
─────────────────
  • pricing_flags_output.xlsx  — Excel with 2 sheets:
      Sheet1: Every Flixbus listing with FLAG, price diff, comparables used
      Sheet2: Logic explanation + automation plan (for submission)

  • pricing_flags_output.csv   — Same data as CSV (no row limit)
      → Import into SQL / Power BI / Google Sheets for further analysis


STEP 4 — SCHEDULE AUTOMATICALLY (daily run)
────────────────────────────────────────────

  Windows (Task Scheduler):
    Action → Start a program
    Program: C:\Python310\python.exe
    Arguments: C:\scripts\pricing_flag_automation.py --input C:\data\latest.csv
    Trigger: Daily at 09:45 AM

  Linux / Mac (cron):
    crontab -e
    Add line:
    45 9 * * * /usr/bin/python3 /opt/scripts/pricing_flag_automation.py --input /data/latest.csv


COLUMN REQUIREMENTS IN YOUR CSV
─────────────────────────────────
  The script expects these columns (tab-separated or comma-separated):
  ┌──────────────────────────────┬──────────────────────────┐
  │ Column Name                  │ Example Value            │
  ├──────────────────────────────┼──────────────────────────┤
  │ Route Number                 │ Route 1                  │
  │ DOJ                          │ 16-03-2026               │
  │ Departure Date               │ 16-Mar                   │
  │ SRP Rank                     │ 17/165                   │
  │ Operator                     │ Flixbus                  │
  │ Bus Type                     │ A/C Sleeper (2+1)        │
  │ Is AC                        │ TRUE / FALSE             │
  │ Is Seater                    │ TRUE / NA                │
  │ Is Sleeper                   │ TRUE / NA                │
  │ Departure Time               │ 22:50                    │
  │ Journey Duration (Min)       │ 420                      │
  │ Weighted Average Price       │ 795.39                   │
  │ Total Ratings                │ 4.7                      │
  │ Number of Reviews            │ 992                      │
  │ Bus Score                    │ 4.29                     │
  │ Available Seats              │ 14                       │
  │ Total Seats                  │ 36                       │
  └──────────────────────────────┴──────────────────────────┘

  If your CSV uses COMMA separator instead of TAB:
  → Open pricing_flag_automation.py
  → Find: sep='\t'
  → Change to: sep=','


ADJUSTING THE COLUMN NAMES
────────────────────────────
  If your CSV has different column names, update COL_MAP in the script:
  COL_MAP = {
      "route":    "Route Number",      # ← change to your column name
      "doj":      "DOJ",
      "wap":      "Weighted Average Price",
      ... etc
  }


FLAG INTERPRETATION
────────────────────
  🔴 HIGH  →  Our price > 20% above market median  →  Possible overpricing
  🟢 LOW   →  Our price > 20% below market median  →  Revenue opportunity
  ✅ OK    →  Within ±20% of market median          →  No action needed
  ⚠ DATA  →  Fewer than 3 competitors found        →  Not enough data


PERFORMANCE
────────────
  File size    | Rows      | Approx Time
  ─────────────┼───────────┼────────────
  10 MB        | ~50,000   | ~5 sec
  50 MB        | ~400,000  | ~20 sec
  150 MB       | ~800,000  | ~45 sec
  (On standard laptop, 8 GB RAM, Python 3.10)

═══════════════════════════════════════════════════════════════
