"""
push_to_gsheet.py
─────────────────
1. Reads row 5 from the 'EMA Breadth Summary' sheet of each daily snapshot Excel file
   (Nifty 50 / Nifty 250 / Nifty 500)
2. Appends new rows to the matching Google Sheets tab (idempotent — no duplicates)
3. Sends a single consolidated Telegram alert ONLY when new data is appended

Telegram message format:
────────────────────────
📊 *EMA Breadth Report — 09-Jun-2026*

🔹 *Nifty 50*
  🟡  %>20 EMA  : `42.00%`
  🟢  %>50 EMA  : `60.00%`
  🟢  %>200 EMA : `66.00%`
  📌 Total Stocks : 50

🔹 *Nifty 250*  ...
🔹 *Nifty 500*  ...

🕐 Scan Time: `09-Jun-2026  19:00:12 IST`
"""

import os
import json
import gspread
import openpyxl
import requests
from google.oauth2.service_account import Credentials
from datetime import datetime, date, timedelta

# ── ENVIRONMENT VARIABLES (set as GitHub Secrets) ────────────────────────────
SHEET_ID           = os.environ["GSHEET_ID"]
CREDS_JSON         = os.environ["GSHEET_CREDS_JSON"]
TELEGRAM_BOT_TOKEN = os.environ["TELEGRAM_BOT_TOKEN"]
TELEGRAM_CHAT_ID   = os.environ["TELEGRAM_CHAT_ID"]

# ── DAILY SNAPSHOT EXCEL FILES ───────────────────────────────────────────────
SNAPSHOT_FILES = {
    "Nifty50_EMA":  {
        "path":  "Report/EMAReport/nifty_50_ema_breadth.xlsx",
        "label": "Nifty 50",
        "sheet": "EMA Breadth Summary",
    },
    "Nifty250_EMA": {
        "path":  "Report/EMAReport/Micro_250_ema_breadth.xlsx",
        "label": "Nifty 250",
        "sheet": "EMA Breadth Summary",
    },
    "Nifty500_EMA": {
        "path":  "Report/EMAReport/nifty_500_ema_breadth.xlsx",
        "label": "Nifty 500",
        "sheet": "EMA Breadth Summary",
    },
}

GSHEET_HEADERS = ["Date", "Scan Time", "Above EMA20 %", "Above EMA50 %", "Above EMA200 %", "Total Stocks"]

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

# ── GOOGLE SHEETS AUTH ────────────────────────────────────────────────────────
creds_dict = json.loads(CREDS_JSON)
creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
gc = gspread.authorize(creds)
sh = gc.open_by_key(SHEET_ID)


# ── HELPERS ───────────────────────────────────────────────────────────────────
def excel_date_to_str(value):
    """Convert Excel serial number OR date/datetime → DD-Mon-YYYY string."""
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%d-%b-%Y")
    if isinstance(value, (int, float)):
        try:
            base = datetime(1899, 12, 30)
            return (base + timedelta(days=int(value))).strftime("%d-%b-%Y")
        except Exception:
            return str(value)
    return str(value).strip()


def get_or_create_worksheet(sh, title, headers):
    """Return existing worksheet or create it with header row."""
    try:
        ws = sh.worksheet(title)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=1000, cols=20)
        ws.append_row(headers, value_input_option="USER_ENTERED")
        print(f"  Created new tab: {title}")
    return ws


def read_summary_row(excel_path, sheet_name):
    """
    Read row 5 from 'EMA Breadth Summary' in a daily snapshot Excel file.
    Columns by position:
      0 = Closing Price Date
      1 = % Above 20 EMA
      2 = % Above 50 EMA
      3 = % Above 200 EMA
      4 = Total Stocks Analysed
      5 = Scan Run At
    """
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    print(f"  Sheets in file: {wb.sheetnames}")

    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.worksheets[0]
    rows = list(ws.iter_rows(min_row=5, max_row=5, max_col=6, values_only=True))
    wb.close()

    if not rows or all(v is None for v in rows[0]):
        print("  ⚠ No summary data found in row 5.")
        return None

    r = rows[0]
    print(f"  Summary row raw: {r}")

    date_val  = excel_date_to_str(r[0])
    pct20     = round(float(r[1]), 2) if r[1] is not None else 0.0
    pct50     = round(float(r[2]), 2) if r[2] is not None else 0.0
    pct200    = round(float(r[3]), 2) if r[3] is not None else 0.0
    total     = int(r[4])             if r[4] is not None else 0
    scan_time = str(r[5]).strip()     if r[5] is not None else ""

    return {
        "date":      date_val,
        "scan_time": scan_time,
        "pct20":     pct20,
        "pct50":     pct50,
        "pct200":    pct200,
        "total":     total,
    }


def emoji_for(pct):
    """Return colour emoji based on breadth percentage."""
    if pct >= 60:
        return "🟢"
    elif pct >= 40:
        return "🟡"
    else:
        return "🔴"


def send_telegram(message: str):
    """Send a Markdown-formatted message to Telegram."""
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id":    TELEGRAM_CHAT_ID,
        "text":       message,
        "parse_mode": "Markdown",
    }
    resp = requests.post(url, json=payload, timeout=15)
    if resp.status_code == 200:
        print("  ✅ Telegram alert sent.")
    else:
        print(f"  ❌ Telegram error {resp.status_code}: {resp.text}")


# ── MAIN ──────────────────────────────────────────────────────────────────────
results = {}       # tab_name → row_dict (used to build Telegram message)
any_new_row = False

for tab_name, cfg in SNAPSHOT_FILES.items():
    print(f"\n{'─'*50}")
    print(f"Processing: {tab_name}  ({cfg['path']})")

    if not os.path.exists(cfg["path"]):
        print("  ⚠ File not found — skipping.")
        continue

    row = read_summary_row(cfg["path"], cfg["sheet"])
    if not row:
        continue

    # ── Push to Google Sheets ─────────────────────────────────────────────────
    ws = get_or_create_worksheet(sh, tab_name, GSHEET_HEADERS)

    existing_dates = ws.col_values(1)   # all values in column A
    if row["date"] in existing_dates:
        print(f"  ℹ Already in sheet: {row['date']} — skipping duplicate.")
    else:
        new_row = [
            row["date"],
            row["scan_time"],
            row["pct20"],
            row["pct50"],
            row["pct200"],
            row["total"],
        ]
        ws.append_row(new_row, value_input_option="USER_ENTERED")
        print(f"  ✓ Appended to Google Sheets: {new_row}")
        any_new_row = True

    results[tab_name] = row   # store for Telegram message

# ── BUILD & SEND TELEGRAM ALERT (only if new data was appended) ───────────────
if results and any_new_row:
    first = next(iter(results.values()))
    report_date = first["date"]
    scan_time   = first["scan_time"]

    lines = [f"📊 *EMA Breadth Report — {report_date}*\n"]

    for tab_name, row in results.items():
        label = SNAPSHOT_FILES[tab_name]["label"]
        lines.append(f"🔹 *{label}*")
        lines.append(f"  {emoji_for(row['pct20'])}  %>20 EMA  : `{row['pct20']:.2f}%`")
        lines.append(f"  {emoji_for(row['pct50'])}  %>50 EMA  : `{row['pct50']:.2f}%`")
        lines.append(f"  {emoji_for(row['pct200'])}  %>200 EMA : `{row['pct200']:.2f}%`")
        lines.append(f"  📌 Total Stocks : {row['total']}\n")

    lines.append(f"🕐 Scan Time: `{scan_time}`")

    message = "\n".join(lines)

    print(f"\n{'─'*50}")
    print("Sending Telegram alert...")
    print(message)
    send_telegram(message)
elif results:
    print("\nℹ No new rows added to Google Sheets — skipping duplicate Telegram alert.")

print(f"\n{'='*50}")
print("✅ push_to_gsheet.py complete.")
