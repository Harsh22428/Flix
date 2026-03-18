# Bus Pricing Flag System

A quick script to flag pricing deviations for a specific operator vs. the market.

> Handles ~800K rows / 150MB CSV in ~30–60 seconds (on a standard laptop, 8GB RAM).

---

## 🚀 Quick Start

### 1) Install dependencies

```bash
pip install -r requirements.txt
```

### 2) Run the script

```bash
python pricing_flag_automation.py \
  --input your_150mb_file.csv \
  --our-operator "Flixbus" \
  --threshold 20 \
  --output pricing_results.xlsx \
  --chunk-size 100000
```

**Quick summary (no Excel output):**

```bash
python pricing_flag_automation.py --input data.csv --summary-only
```

---

## 📤 Outputs

- **`pricing_flags_output.xlsx`** – Excel workbook with 2 sheets:
  - **Sheet 1**: Every listing for the operator with flag, price diff, and comparables used
  - **Sheet 2**: Logic explanation + automation plan (for submission)
- **`pricing_flags_output.csv`** – Same data as the Excel output (no row limit)
  - Great for importing into SQL / Power BI / Google Sheets

---

## ⏰ Schedule (daily run)

### Windows (Task Scheduler)

- Action: Start a program
- Program: `C:\Python310\python.exe`
- Arguments: `C:\scripts\pricing_flag_automation.py --input C:\data\latest.csv`
- Trigger: Daily at 09:45 AM

### Linux / macOS (cron)

```cron
45 9 * * * /usr/bin/python3 /opt/scripts/pricing_flag_automation.py --input /data/latest.csv
```

---

## 📄 CSV Requirements

The input CSV must include these columns (tab-separated or comma-separated):

| Column Name                | Example Value        |
|---------------------------|----------------------|
| Route Number              | Route 1              |
| DOJ                       | 16-03-2026           |
| Departure Date            | 16-Mar               |
| SRP Rank                  | 17/165               |
| Operator                  | Flixbus              |
| Bus Type                  | A/C Sleeper (2+1)    |
| Is AC                     | TRUE / FALSE         |
| Is Seater                 | TRUE / NA            |
| Is Sleeper                | TRUE / NA            |
| Departure Time            | 22:50                |
| Journey Duration (Min)    | 420                  |
| Weighted Average Price    | 795.39               |
| Total Ratings             | 4.7                  |
| Number of Reviews         | 992                  |
| Bus Score                 | 4.29                 |
| Available Seats           | 14                   |
| Total Seats               | 36                   |

> If your CSV uses a comma separator: open `pricing_flag_automation.py`, find `sep='\t'`, and change it to `sep=','`.

---

## 🏷️ Flag Interpretation

- 🔴 **HIGH** — Our price is > 20% above market median (possible overpricing)
- 🟢 **LOW** — Our price is > 20% below market median (revenue opportunity)
- ✅ **OK** — Within ±20% of market median (no action needed)
- ⚠️ **DATA** — Fewer than 3 competitors found (not enough data)

---

## ⚡ Performance (approx.)

| File size | Rows     | Approx time |
|-----------|----------|-------------|
| 10 MB     | ~50,000  | ~5 sec      |
| 50 MB     | ~400,000 | ~20 sec     |
| 150 MB    | ~800,000 | ~45 sec     |

*(Measured on a standard laptop, 8 GB RAM, Python 3.10)*
