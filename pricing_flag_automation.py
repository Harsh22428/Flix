"""
╔══════════════════════════════════════════════════════════════════════════════╗
║   BUS PRICING COMPARISON & FLAGGING SYSTEM  — v1.1 (FIXED)                ║
║   Changes from v1.0:                                                        ║
║   • Auto-detects column names (no more KeyError on column mismatch)        ║
║   • Handles both tab-separated and comma-separated CSVs automatically      ║
║   • Fixes pandas 3.x deprecation warning                                   ║
║   • Prints actual column names found so you can see exactly what loaded    ║
╚══════════════════════════════════════════════════════════════════════════════╝

USAGE:
    python pricing_flag_automation.py --input data.csv
    python pricing_flag_automation.py --input data.csv --our-operator Flixbus
    python pricing_flag_automation.py --input data.csv --threshold 20 --output results.xlsx
    python pricing_flag_automation.py --input data.csv --summary-only

REQUIREMENTS:
    pip install pandas openpyxl numpy
"""

import pandas as pd
import numpy as np
import argparse
import os
import sys
import time
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────
DEFAULT_OUR_OPERATOR  = "Flixbus"
DEFAULT_THRESHOLD_PCT = 20
DEFAULT_OUTPUT_FILE   = "pricing_flags_output.xlsx"
DEFAULT_CHUNK_SIZE    = 100_000
MIN_COMPS_REQUIRED    = 3

# ── Fuzzy column name mapping ─────────────────────────────────────────────────
# Each key maps to a list of possible column name variants found in real CSVs.
# The script picks whichever variant actually exists in your file.
COLUMN_ALIASES = {
    "route":       ["Route Number", "Route_Number", "route_number", "Route", "route"],
    "doj":         ["DOJ", "doj", "Date of Journey", "Date_of_Journey", "journey_date"],
    "dep_date":    ["Departure Date", "Departure_Date", "departure_date", "dep_date"],
    "operator":    ["Operator", "operator", "Operator Name", "operator_name"],
    "bus_type":    ["Bus Type", "Bus_Type", "bus_type", "BusType"],
    "is_ac":       ["Is AC", "Is_AC", "is_ac", "IsAC", "AC", "is_air_conditioned"],
    "is_seater":   ["Is Seater", "Is_Seater", "is_seater", "IsSeater"],
    "is_sleeper":  ["Is Sleeper", "Is_Sleeper", "is_sleeper", "IsSleeper"],
    "dep_time":    ["Departure Time", "Departure_Time", "departure_time", "dep_time"],
    "duration":    ["Journey Duration (Min)", "Journey_Duration_Min",
                    "journey_duration_min", "Duration", "duration"],
    "wap":         ["Weighted Average Price", "Weighted_Average_Price",
                    "weighted_average_price", "WAP", "wap", "AvgPrice", "avg_price"],
    "rating":      ["Total Ratings", "Total_Ratings", "total_ratings",
                    "Ratings", "ratings", "Rating"],
    "reviews":     ["Number of Reviews", "Number_of_Reviews", "number_of_reviews",
                    "Reviews", "reviews", "NumReviews"],
    "rank":        ["SRP Rank", "SRP_Rank", "srp_rank", "Rank", "rank"],
    "bus_score":   ["Bus Score", "Bus_Score", "bus_score", "BusScore"],
    "avail_seats": ["Available Seats", "Available_Seats", "available_seats", "AvailSeats"],
    "total_seats": ["Total Seats", "Total_Seats", "total_seats", "TotalSeats"],
}

# Populated by auto_detect_columns()
COL_MAP = {}


# ─────────────────────────────────────────────────────────────────────────────
# COLUMN AUTO-DETECTION
# ─────────────────────────────────────────────────────────────────────────────

def auto_detect_columns(df_columns: list) -> dict:
    """Match actual CSV columns against alias lists. Exits with fix instructions if required columns missing."""
    actual_lower = {c.lower().strip(): c for c in df_columns}
    resolved = {}
    missing  = []

    print(f"\n  {'─'*60}")
    print(f"  Column auto-detection:")
    print(f"  {'─'*60}")

    for key, aliases in COLUMN_ALIASES.items():
        found = None
        for alias in aliases:
            if alias in df_columns:
                found = alias
                break
        if not found:
            for alias in aliases:
                if alias.lower().strip() in actual_lower:
                    found = actual_lower[alias.lower().strip()]
                    break
        if found:
            resolved[key] = found
            print(f"  OK  {key:<14} -> '{found}'")
        else:
            missing.append(key)
            print(f"  --  {key:<14} -> not found  (tried: {aliases[:3]})")

    print(f"  {'─'*60}")

    required = ["route", "doj", "operator", "bus_type",
                "is_ac", "is_seater", "is_sleeper", "dep_time", "wap"]
    missing_req = [k for k in required if k not in resolved]

    if missing_req:
        print(f"\n  MISSING REQUIRED COLUMNS: {missing_req}")
        print(f"\n  Your CSV has these {len(df_columns)} columns:")
        for c in df_columns:
            print(f"    '{c}'")
        print(f"""
  HOW TO FIX:
  Open pricing_flag_automation.py in a text editor.
  Find:  COLUMN_ALIASES = {{
  Add your actual column name to the matching list.

  Example — if your CSV uses "isAC" instead of "Is AC":
    "is_ac": ["Is AC", "Is_AC", "is_ac", "isAC"],
                                          ^^^^  add this

  Save the file and re-run.
""")
        sys.exit(1)

    # Fill optional columns with None if absent
    for key in COLUMN_ALIASES:
        if key not in resolved:
            resolved[key] = None

    print(f"  All required columns mapped.\n")
    return resolved


# ─────────────────────────────────────────────────────────────────────────────
# STEP 1: DATA LOADING
# ─────────────────────────────────────────────────────────────────────────────

def detect_separator(filepath: str) -> str:
    """Peek at first 2 lines to detect tab vs comma separator."""
    with open(filepath, 'r', encoding='utf-8', errors='replace') as f:
        first = f.readline()
    tabs   = first.count('\t')
    commas = first.count(',')
    sep = '\t' if tabs > commas else ','
    print(f"  Separator detected: {'TAB' if sep == chr(9) else 'COMMA'} "
          f"(tabs={tabs}, commas={commas})")
    return sep


def load_csv(filepath: str, chunk_size: int = DEFAULT_CHUNK_SIZE) -> pd.DataFrame:
    print(f"\n{'='*65}")
    print(f"  Loading: {filepath}")
    print(f"  File size: {os.path.getsize(filepath) / 1024 / 1024:.1f} MB")
    print(f"  Chunk size: {chunk_size:,} rows per chunk")
    print(f"{'='*65}")

    sep = detect_separator(filepath)

    def _read(encoding):
        return pd.read_csv(
            filepath, sep=sep, chunksize=chunk_size,
            low_memory=False, dtype=str, encoding=encoding,
        )

    chunks     = []
    total_rows = 0
    start      = time.time()

    try:
        reader = _read('utf-8')
        for i, chunk in enumerate(reader):
            chunks.append(chunk)
            total_rows += len(chunk)
            print(f"  Chunk {i+1:3d}: {len(chunk):>7,} rows  |"
                  f"  Total: {total_rows:>8,}  |  {time.time()-start:.1f}s", end='\r')
    except UnicodeDecodeError:
        print(f"\n  UTF-8 failed — retrying with latin-1...")
        chunks, total_rows = [], 0
        for i, chunk in enumerate(_read('latin-1')):
            chunks.append(chunk)
            total_rows += len(chunk)
            print(f"  Chunk {i+1:3d}: {len(chunk):>7,} rows  |"
                  f"  Total: {total_rows:>8,}", end='\r')

    print(f"\n  Loaded {total_rows:,} rows in {time.time()-start:.1f}s")
    df = pd.concat(chunks, ignore_index=True)
    df.columns = [c.strip() for c in df.columns]   # strip whitespace from headers
    print(f"  Columns ({len(df.columns)}): "
          f"{list(df.columns[:8])}{'...' if len(df.columns)>8 else ''}")
    return df


# ─────────────────────────────────────────────────────────────────────────────
# STEP 2: DATA CLEANING
# ─────────────────────────────────────────────────────────────────────────────

def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    global COL_MAP
    print("\n  Cleaning data...")

    COL_MAP = auto_detect_columns(list(df.columns))

    # Strip whitespace — pandas 3.x compatible
    for col in df.select_dtypes(include=['object', 'str']).columns:
        df[col] = df[col].astype(str).str.strip()

    df.replace({'NA': np.nan, 'nan': np.nan, 'None': np.nan,
                'NaN': np.nan, '': np.nan}, inplace=True)

    # Numeric conversions
    for key in ["wap", "duration", "rating", "reviews",
                "avail_seats", "total_seats", "bus_score"]:
        col = COL_MAP.get(key)
        if col and col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')

    # Derived columns
    df['_category'] = df.apply(_get_bus_category, axis=1)

    dep_col = COL_MAP.get("dep_time")
    df['_time_slot'] = df[dep_col].apply(_get_time_slot) if dep_col else 'Unknown'

    ac_col = COL_MAP.get("is_ac")
    df['_is_ac'] = (df[ac_col].astype(str).str.upper().str.strip() == 'TRUE'
                    if ac_col else True)

    wap_col = COL_MAP["wap"]
    before  = len(df)
    df      = df[df[wap_col].notna() & (df[wap_col] > 0)]
    removed = before - len(df)
    if removed:
        print(f"  Removed {removed:,} rows with missing/zero WAP")

    rat_col = COL_MAP.get("rating")
    if rat_col and rat_col in df.columns:
        df = df[df[rat_col] != -1]

    print(f"  Clean dataset: {len(df):,} valid rows")
    return df.reset_index(drop=True)


def _get_bus_category(row) -> str:
    def gval(key):
        c = COL_MAP.get(key)
        return str(row.get(c, '') if c else '').upper()

    is_seater  = gval("is_seater")  == 'TRUE'
    is_sleeper = gval("is_sleeper") == 'TRUE'
    is_ac      = gval("is_ac")      == 'TRUE'
    bus_type   = str(row.get(COL_MAP.get("bus_type", ""), '')).lower()

    prefix = 'AC' if is_ac else 'NON-AC'
    if 'semi sleeper' in bus_type:        sub = 'Semi Sleeper'
    elif is_seater and is_sleeper:        sub = 'Seater/Sleeper'
    elif is_sleeper:                      sub = 'Sleeper'
    elif is_seater:                       sub = 'Seater'
    else:                                 sub = 'Other'

    layout = '2+2' if '2+2' in bus_type else ('2+1' if '2+1' in bus_type
              else ('1+1' if '1+1' in bus_type else ''))
    return f"{prefix} {sub} {layout}".strip()


def _get_time_slot(dep_time_str) -> str:
    try:
        h = int(str(dep_time_str).strip().split(':')[0])
        return 'Evening/Night' if (h >= 19 or h <= 2) else 'Daytime'
    except:
        return 'Unknown'


# ─────────────────────────────────────────────────────────────────────────────
# STEP 3: FLAG LOGIC
# ─────────────────────────────────────────────────────────────────────────────

def compute_flags(df: pd.DataFrame, our_operator: str,
                  threshold_pct: float = DEFAULT_THRESHOLD_PCT) -> pd.DataFrame:
    print(f"\n  Running pricing comparison...")
    print(f"  Our operator  : '{our_operator}'")
    print(f"  Flag threshold: +-{threshold_pct}%")

    wap_col  = COL_MAP["wap"]
    route_col = COL_MAP["route"]
    doj_col   = COL_MAP["doj"]
    op_col    = COL_MAP["operator"]

    our_mask  = df[op_col].astype(str).str.strip().str.lower() == \
                our_operator.strip().lower()
    df_ours   = df[our_mask].copy()
    df_others = df[~our_mask].copy()

    if len(df_ours) == 0:
        print(f"\n  Operator '{our_operator}' not found in data.")
        ops = df[op_col].dropna().unique()
        print(f"  All operators found ({len(ops)}):")
        for o in sorted(ops):
            print(f"    '{o}'")
        sys.exit(1)

    print(f"  Our buses   : {len(df_ours):,}")
    print(f"  Competitors : {len(df_others):,}")
    print("  Building index...")

    def make_key(r, slot=True):
        parts = [str(r.get(route_col,'')), str(r.get(doj_col,'')),
                 str(r.get('_is_ac','')), str(r.get('_category',''))]
        if slot:
            parts.append(str(r.get('_time_slot','')))
        return '||'.join(parts)

    df_others['_sk'] = df_others.apply(lambda r: make_key(r, True),  axis=1)
    df_others['_rk'] = df_others.apply(lambda r: make_key(r, False), axis=1)

    idx_s, idx_r = {}, {}
    for key, grp in df_others.groupby('_sk', sort=False):
        idx_s[key] = (grp[op_col].dropna().unique().tolist(),
                      grp[wap_col].dropna().tolist())
    for key, grp in df_others.groupby('_rk', sort=False):
        idx_r[key] = (grp[op_col].dropna().unique().tolist(),
                      grp[wap_col].dropna().tolist())

    print(f"  Index: {len(idx_s):,} strict | {len(idx_r):,} relaxed groups")

    results = []
    start   = time.time()

    for i, (_, row) in enumerate(df_ours.iterrows()):
        if i % 5000 == 0 and i > 0:
            elapsed = time.time() - start
            eta = (len(df_ours) - i) / (i / elapsed)
            print(f"  Progress: {i:>7,}/{len(df_ours):,} "
                  f"({100*i/len(df_ours):.1f}%)  ETA: {eta:.0f}s", end='\r')

        our_wap = row[wap_col]
        sk = make_key(row, True)
        rk = make_key(row, False)

        ops, waps = idx_s.get(sk, ([], []))
        fallback  = False
        if len(waps) < MIN_COMPS_REQUIRED:
            ops, waps = idx_r.get(rk, ([], []))
            fallback  = True

        n = len(waps)

        if n < MIN_COMPS_REQUIRED:
            flag   = 'INSUFFICIENT DATA'
            reason = f'Only {n} comparable(s) found (need >={MIN_COMPS_REQUIRED})'
            med = diff_abs = diff_pct = np.nan
        else:
            med      = float(np.median(waps))
            diff_abs = our_wap - med
            diff_pct = (diff_abs / med) * 100 if med else 0
            if   diff_pct >  threshold_pct:
                flag   = 'HIGH'
                reason = f'Priced {diff_pct:.1f}% ABOVE market median'
            elif diff_pct < -threshold_pct:
                flag   = 'LOW'
                reason = f'Priced {abs(diff_pct):.1f}% BELOW market median (revenue opportunity)'
            else:
                flag   = 'OK'
                reason = f'Within +-{threshold_pct}% of market median'

        def sg(key):
            c = COL_MAP.get(key)
            return row.get(c, '') if c else ''

        results.append({
            'Route Number'          : sg('route'),
            'DOJ'                   : sg('doj'),
            'Departure Date'        : sg('dep_date'),
            'SRP Rank'              : sg('rank'),
            'Operator'              : sg('operator'),
            'Bus Type'              : sg('bus_type'),
            'Bus Category'          : row.get('_category', ''),
            'Is AC'                 : sg('is_ac'),
            'Is Seater'             : sg('is_seater'),
            'Is Sleeper'            : sg('is_sleeper'),
            'Departure Time'        : sg('dep_time'),
            'Time Slot'             : row.get('_time_slot', ''),
            'Journey Duration (Min)': sg('duration'),
            'Our WAP (Rs)'          : round(float(our_wap), 2) if pd.notna(our_wap) else '',
            'No. of Comparables'    : n,
            'Comparable Operators'  : ', '.join(sorted(set(ops))[:8]),
            'Used Time Fallback'    : 'Yes' if fallback else 'No',
            'Market Median WAP (Rs)': round(float(med), 2) if pd.notna(med) else '',
            'Price Diff (Rs)'       : round(float(diff_abs), 2) if pd.notna(diff_abs) else '',
            'Price Diff (%)'        : round(float(diff_pct), 1) if pd.notna(diff_pct) else '',
            'FLAG'                  : flag,
            'Flag Reason'           : reason,
            'Total Ratings'         : sg('rating'),
            'Number of Reviews'     : sg('reviews'),
            'Bus Score'             : sg('bus_score'),
            'Available Seats'       : sg('avail_seats'),
            'Total Seats'           : sg('total_seats'),
        })

    print(f"\n  Flagging done: {len(results):,} rows in {time.time()-start:.1f}s")

    df_flags = pd.DataFrame(results)
    counts   = df_flags['FLAG'].value_counts().to_dict()
    print(f"\n  FLAG SUMMARY")
    print(f"  {'─'*35}")
    print(f"  HIGH (Overpriced)  : {counts.get('HIGH',0):>6,}")
    print(f"  LOW  (Underpriced) : {counts.get('LOW',0):>6,}")
    print(f"  OK   (On Market)   : {counts.get('OK',0):>6,}")
    print(f"  Insufficient Data  : {counts.get('INSUFFICIENT DATA',0):>6,}")
    print(f"  Total              : {len(df_flags):>6,}")
    print(f"  {'─'*35}")
    return df_flags


# ─────────────────────────────────────────────────────────────────────────────
# STEP 4: EXCEL EXPORT
# ─────────────────────────────────────────────────────────────────────────────

def _thin():
    s = Side(style='thin', color='BFBFBF')
    return Border(left=s, right=s, top=s, bottom=s)

def _med():
    s = Side(style='medium', color='1A3C5E')
    return Border(left=s, right=s, top=s, bottom=s)

def _hdr(cell, bg='1A3C5E', fg='FFFFFF', sz=9):
    cell.font      = Font(name='Arial', bold=True, color=fg, size=sz)
    cell.fill      = PatternFill('solid', start_color=bg)
    cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.border    = _med()

def _dat(cell, bg='FFFFFF', bold=False, align='center', fg='000000', sz=9):
    cell.font      = Font(name='Arial', size=sz, bold=bold, color=fg)
    cell.fill      = PatternFill('solid', start_color=bg)
    cell.alignment = Alignment(horizontal=align, vertical='center')
    cell.border    = _thin()

FLAG_BG   = {'HIGH':'FFE0E0','LOW':'E0FFE8','OK':'EDF4FF','INSUFFICIENT DATA':'F5F5F5'}
FLAG_FG   = {'HIGH':'CC0000','LOW':'006400','OK':'1A3C5E','INSUFFICIENT DATA':'888888'}
FLAG_LBL  = {'HIGH':'HIGH (Overpriced)','LOW':'LOW (Underpriced)',
             'OK':'OK','INSUFFICIENT DATA':'Insufficient Data'}


def export_excel(df_flags, output_path, our_operator, threshold_pct, total_rows):
    print(f"\n  Writing Excel: {output_path}")
    wb  = Workbook()
    ws1 = wb.active
    ws1.title = 'Sheet1 - Flagging Output'
    ws1.sheet_view.showGridLines = False

    cols = list(df_flags.columns)
    lcol = get_column_letter(len(cols))

    ws1.merge_cells(f'A1:{lcol}1')
    c = ws1['A1']
    c.value = (f'Bus Pricing Flag Report  |  Operator: {our_operator}  |  '
               f'Threshold: +-{threshold_pct}%  |  '
               f'Generated: {datetime.now().strftime("%d %b %Y %H:%M")}')
    c.font      = Font(name='Arial', bold=True, size=12, color='FFFFFF')
    c.fill      = PatternFill('solid', start_color='1A3C5E')
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws1.row_dimensions[1].height = 30

    ws1.merge_cells(f'A2:{lcol}2')
    c2 = ws1['A2']
    c2.value = (f'CSV rows: {total_rows:,}  |  Our listings: {len(df_flags):,}  |  '
                f'Benchmark: median WAP of comparable AC buses same Route/DOJ/Category/TimeSlot')
    c2.font      = Font(name='Arial', italic=True, size=9, color='FFFFFF')
    c2.fill      = PatternFill('solid', start_color='2E6DA4')
    c2.alignment = Alignment(horizontal='center', vertical='center')
    ws1.row_dimensions[2].height = 20

    widths = {
        'Route Number':13,'DOJ':13,'Departure Date':11,'SRP Rank':9,
        'Operator':12,'Bus Type':24,'Bus Category':22,'Is AC':7,
        'Is Seater':8,'Is Sleeper':8,'Departure Time':12,'Time Slot':14,
        'Journey Duration (Min)':10,'Our WAP (Rs)':13,'No. of Comparables':10,
        'Comparable Operators':40,'Used Time Fallback':8,
        'Market Median WAP (Rs)':16,'Price Diff (Rs)':12,'Price Diff (%)':11,
        'FLAG':18,'Flag Reason':46,'Total Ratings':10,'Number of Reviews':10,
        'Bus Score':10,'Available Seats':10,'Total Seats':10,
    }
    ws1.freeze_panes = 'A4'
    for ci, col in enumerate(cols, 1):
        c = ws1.cell(row=3, column=ci, value=col)
        _hdr(c)
        ws1.column_dimensions[get_column_letter(ci)].width = widths.get(col, 12)
    ws1.row_dimensions[3].height = 36

    fi   = cols.index('FLAG') + 1
    dpi  = cols.index('Price Diff (%)') + 1
    dai  = cols.index('Price Diff (Rs)') + 1
    wi   = cols.index('Our WAP (Rs)') + 1
    mi   = cols.index('Market Median WAP (Rs)') + 1
    li   = {cols.index('Flag Reason')+1, cols.index('Comparable Operators')+1,
            cols.index('Bus Type')+1, cols.index('Bus Category')+1}

    cap = min(len(df_flags), 500_000)
    print(f"  Writing {cap:,} rows...", end='')
    t0 = time.time()

    for ri, (_, rd) in enumerate(df_flags.head(cap).iterrows(), start=4):
        fv  = str(rd.get('FLAG', ''))
        bg  = FLAG_BG.get(fv, 'FFFFFF')
        abg = 'F7FBFF' if ri % 2 == 0 else 'FFFFFF'

        for ci, col in enumerate(cols, 1):
            v    = rd[col]
            v    = '' if (not isinstance(v, str) and pd.isna(v)) else v
            cell = ws1.cell(row=ri, column=ci, value=v)

            if ci == fi:
                cell.value = FLAG_LBL.get(fv, fv)
                _dat(cell, bg=bg, bold=True, fg=FLAG_FG.get(fv,'000000'))
            elif ci in (dpi, dai):
                try:
                    num = float(v) if v != '' else 0
                    fg  = 'CC0000' if num > 0 else ('006400' if num < 0 else '000000')
                    if ci == dpi and v != '':
                        cell.value = f'{num:+.1f}%'
                    _dat(cell, bg=abg, align='right', fg=fg, bold=True)
                except:
                    _dat(cell, bg=abg, align='right')
            elif ci in (wi, mi):
                _dat(cell, bg=abg, align='right')
                if isinstance(v, (int, float)):
                    cell.number_format = '#,##0.00'
            elif ci in li:
                _dat(cell, bg=abg, align='left')
            else:
                _dat(cell, bg=abg, align='center')

        ws1.row_dimensions[ri].height = 16

    print(f" done ({time.time()-t0:.1f}s)")

    # Summary bar
    counts  = df_flags['FLAG'].value_counts().to_dict()
    sum_row = cap + 6
    ws1.merge_cells(f'A{sum_row}:C{sum_row}')
    lc = ws1[f'A{sum_row}']
    lc.value = 'SUMMARY'
    lc.font  = Font(name='Arial', bold=True, size=10, color='FFFFFF')
    lc.fill  = PatternFill('solid', start_color='1A3C5E')
    lc.alignment = Alignment(horizontal='center', vertical='center')
    ws1.row_dimensions[sum_row].height = 22

    for si, (lbl, fc, bg) in enumerate([
        (f'Total: {len(df_flags):,}',                     '1A3C5E','DEEAF6'),
        (f'HIGH: {counts.get("HIGH",0):,}',               'CC0000','FFE0E0'),
        (f'LOW: {counts.get("LOW",0):,}',                 '006400','E0FFE8'),
        (f'OK: {counts.get("OK",0):,}',                   '1A3C5E','EDF4FF'),
        (f'No Data: {counts.get("INSUFFICIENT DATA",0):,}','888888','F5F5F5'),
    ]):
        cs = 4 + si*2
        ws1.merge_cells(f'{get_column_letter(cs)}{sum_row}:'
                        f'{get_column_letter(cs+1)}{sum_row}')
        sc = ws1.cell(row=sum_row, column=cs, value=lbl)
        sc.font      = Font(name='Arial', bold=True, size=9, color=fc)
        sc.fill      = PatternFill('solid', start_color=bg)
        sc.alignment = Alignment(horizontal='center', vertical='center')

    # Sheet 2
    ws2 = wb.create_sheet('Sheet2 - Logic & Methodology')
    ws2.sheet_view.showGridLines = False
    ws2.column_dimensions['A'].width = 30
    ws2.column_dimensions['B'].width = 70
    ws2.column_dimensions['C'].width = 20

    def sh(row, text):
        ws2.merge_cells(f'A{row}:C{row}')
        c = ws2[f'A{row}']
        c.value = text
        c.font  = Font(name='Arial', bold=True, size=11, color='FFFFFF')
        c.fill  = PatternFill('solid', start_color='2E4057')
        c.alignment = Alignment(horizontal='left', vertical='center', indent=1)
        ws2.row_dimensions[row].height = 26

    def wr(row, label, value, note=''):
        def _s(col, val, bg, lbg=None, it=False):
            c = ws2.cell(row=row, column=col, value=val)
            c.font      = Font(name='Arial', size=9, bold=(col==1), italic=it)
            c.fill      = PatternFill('solid', start_color=lbg or bg)
            c.alignment = Alignment(horizontal='left', vertical='top',
                                    wrap_text=True, indent=1)
            c.border    = _thin()
        _s(1, label, 'EAF1FB', 'EAF1FB')
        _s(2, value, 'FFFFFF')
        _s(3, note,  'F8F9FA', it=True)
        ws2.row_dimensions[row].height = 50

    ws2.merge_cells('A1:C1')
    t = ws2['A1']
    t.value     = 'Pricing Flag System — Logic, Methodology & Automation Plan'
    t.font      = Font(name='Arial', bold=True, size=13, color='FFFFFF')
    t.fill      = PatternFill('solid', start_color='1A3C5E')
    t.alignment = Alignment(horizontal='center', vertical='center')
    ws2.row_dimensions[1].height = 32

    for ci, h in enumerate(['Topic','Explanation','Notes'], 1):
        c = ws2.cell(row=3, column=ci, value=h)
        _hdr(c, bg='2E4057')
    ws2.row_dimensions[3].height = 28

    r = 5
    sh(r, '1. SIMILARITY FILTERS')
    r+=1; wr(r,'Same Route','Only buses on same Route Number.','Hard filter')
    r+=1; wr(r,'Same DOJ','Price compared per Date of Journey.','Hard filter')
    r+=1; wr(r,'Same AC Status','AC vs NON-AC are separate markets.','Hard filter')
    r+=1; wr(r,'Same Bus Category',
             'AC Sleeper 2+1 | AC Seater/Sleeper | AC Seater 2+2 | NON-AC etc.','Hard filter')
    r+=1; wr(r,'Same Time Slot',
             'Evening/Night (19:00-02:59) vs Daytime. Fallback to all-day if <3 comps.','Soft filter')
    r+=2; sh(r,'2. FLAG LOGIC')
    r+=1; wr(r,'Benchmark','Median WAP of competitor buses (robust to outliers).','np.median')
    r+=1; wr(r,f'HIGH  > +{threshold_pct}%',
             f'Our WAP > {threshold_pct}% above median. Possible overpricing.','Action: review price')
    r+=1; wr(r,f'LOW   < -{threshold_pct}%',
             f'Our WAP > {threshold_pct}% below median. Revenue opportunity.','Action: consider increase')
    r+=1; wr(r,'OK','Within threshold. No action needed.','')
    r+=2; sh(r,'3. COLUMNS DETECTED (AUTO-MAPPING)')
    for key, col in COL_MAP.items():
        r+=1; wr(r, key, col or 'not found', 'auto-detected')
    r+=2; sh(r,'4. SCHEDULING')
    r+=1; wr(r,'Windows Task Scheduler',
             'Program: python  Args: pricing_flag_automation.py --input C:\\data\\latest.csv  Trigger: Daily 09:45 AM',
             'Task Scheduler')
    r+=1; wr(r,'Linux/Mac Cron',
             '45 9 * * * python3 /path/pricing_flag_automation.py --input /data/latest.csv',
             'crontab -e')

    wb.save(output_path)
    print(f"  Excel saved: {output_path}  "
          f"({os.path.getsize(output_path)/1024:.0f} KB)")


def save_csv_results(df_flags, output_path):
    csv_path = output_path.replace('.xlsx', '.csv')
    df_flags.to_csv(csv_path, index=False, encoding='utf-8-sig')
    print(f"  CSV saved  : {csv_path}  "
          f"({os.path.getsize(csv_path)/1024:.0f} KB)")
    return csv_path


# ─────────────────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────────────────

def parse_args():
    p = argparse.ArgumentParser(description='Bus Pricing Flag System v1.1')
    p.add_argument('--input',        required=True)
    p.add_argument('--our-operator', default=DEFAULT_OUR_OPERATOR)
    p.add_argument('--threshold',    type=float, default=DEFAULT_THRESHOLD_PCT)
    p.add_argument('--output',       default=DEFAULT_OUTPUT_FILE)
    p.add_argument('--chunk-size',   type=int,   default=DEFAULT_CHUNK_SIZE)
    p.add_argument('--summary-only', action='store_true')
    p.add_argument('--no-csv',       action='store_true')
    return p.parse_args()


def run_pipeline(input_file, our_operator=DEFAULT_OUR_OPERATOR,
                 threshold=DEFAULT_THRESHOLD_PCT, output_file=DEFAULT_OUTPUT_FILE,
                 chunk_size=DEFAULT_CHUNK_SIZE, summary_only=False, no_csv=False):
    t0 = time.time()
    print(f"\n{'█'*65}")
    print(f"  BUS PRICING FLAG SYSTEM  |  v1.1")
    print(f"  Operator: {our_operator}  |  Threshold: +-{threshold}%")
    print(f"  Input: {input_file}")
    print(f"{'█'*65}")

    df         = load_csv(input_file, chunk_size)
    total_rows = len(df)
    df         = clean_data(df)
    df_flags   = compute_flags(df, our_operator, threshold)

    if not summary_only:
        export_excel(df_flags, output_file, our_operator, threshold, total_rows)
        if not no_csv:
            save_csv_results(df_flags, output_file)

    print(f"\n  Total time: {time.time()-t0:.1f}s")
    print(f"  Done!\n")
    return df_flags


def main():
    args = parse_args()
    if not os.path.exists(args.input):
        print(f"\n  File not found: {args.input}")
        sys.exit(1)
    run_pipeline(
        input_file   = args.input,
        our_operator = args.our_operator,
        threshold    = args.threshold,
        output_file  = args.output,
        chunk_size   = args.chunk_size,
        summary_only = args.summary_only,
        no_csv       = args.no_csv,
    )


if __name__ == '__main__':
    main()