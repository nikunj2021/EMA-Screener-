"""
Runner for NSE EMA Breadth Analysis (Snapshot-only, no Excel history files)

Cutoff rule:
- Scheduled cron runs at 13:30 UTC (7:00 PM IST).
- If run manually before 7:00 PM IST, strictly cap the target date to
  yesterday so today's incomplete/live bar is never used.
"""

import os
import sys
import subprocess
from datetime import datetime, date, timedelta, time as dtime
from zoneinfo import ZoneInfo
import yfinance as yf

IST = ZoneInfo("Asia/Kolkata")
CRON_CUTOFF_IST = dtime(19, 0)  # 7:00 PM IST (matches cron '30 13 * * 1-5' UTC)
SKIP_SECTORAL_EMA = os.getenv("SKIP_SECTORAL_EMA", "false").lower() == "true"

EMA_SCRIPTS = [
    "Scripts/EMA50D.py",
    "Scripts/EMA250D.py",
    "Scripts/EMA500D.py",
]
SECTORAL_SCRIPT = "Scripts/sectoral_ema_analysis.py"


def get_effective_end_date(now_ist: datetime) -> date:
    if now_ist.time() < CRON_CUTOFF_IST:
        return now_ist.date() - timedelta(days=1)
    return now_ist.date()


def get_latest_nse_trading_day(end_date: date) -> date | None:
    fetch_start = (end_date - timedelta(days=10)).strftime("%Y-%m-%d")
    fetch_end = (end_date + timedelta(days=1)).strftime("%Y-%m-%d")
    raw = yf.download(
        "RELIANCE.NS",
        start=fetch_start,
        end=fetch_end,
        interval="1d",
        progress=False,
        auto_adjust=True,
    )
    if raw is None or raw.empty:
        return None
    days = sorted(
        {
            (idx.date() if hasattr(idx, "date") else idx)
            for idx in raw.index
        }
    )
    valid = [d for d in days if d <= end_date and d.weekday() < 5]
    return valid[-1] if valid else None


def run_script_for_date(script_path: str, target_dt: date):
    date_arg = target_dt.strftime("%Y-%m-%d")
    print(f"\n>>> Running {script_path} --date {date_arg}")
    res = subprocess.run([sys.executable, script_path, "--date", date_arg])
    if res.returncode != 0:
        print(f"\n❌ {script_path} failed for {date_arg} (exit code {res.returncode}).")
        sys.exit(res.returncode)


def main():
    now = datetime.now(IST)
    today = now.date()
    effective_end_date = get_effective_end_date(now)

    print("=" * 65)
    print(f"  NSE Market Report Runner  |  {now.strftime('%d-%b-%Y %H:%M:%S IST')}")
    print("=" * 65)
    if effective_end_date < today:
        print(f"  ℹ Current time is before cron cutoff ({CRON_CUTOFF_IST.strftime('%H:%M')} IST).")
        print(f"  ℹ Strictly capping end date to previous day: {effective_end_date.strftime('%d-%b-%Y')}")
    if SKIP_SECTORAL_EMA:
        print("  ℹ SKIP_SECTORAL_EMA=true — sectoral_ema_analysis.py will be skipped.")

    target_day = get_latest_nse_trading_day(effective_end_date)
    if not target_day:
        print("\n⚠ Could not find a completed NSE trading day. Nothing to run.")
        return

    print(f"  Target NSE trading day : {target_day.strftime('%d-%b-%Y')}")

    for script in EMA_SCRIPTS:
        run_script_for_date(script, target_day)

    if not SKIP_SECTORAL_EMA:
        run_script_for_date(SECTORAL_SCRIPT, target_day)

    print("\n✅ Daily report generation complete!")


if __name__ == "__main__":
    main()
