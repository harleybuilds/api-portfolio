"""
monitor.py - API monitoring tool for exchange rates (Frankfurter API).

Pipeline: fetch -> log -> compare -> alert -> report (Excel).

Usage:
    python monitor.py --once     # single check, then exit (good for cron/Task Scheduler)
    python monitor.py            # loop forever, checking every CHECK_INTERVAL_MINUTES
"""

import argparse
import csv
import os
import sys
import time
from datetime import datetime

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------
# CONFIG
# --------------------------------------------------------------------------

ALERT_THRESHOLD_PCT = 0.1       # % change that triggers an alert
CHECK_INTERVAL_MINUTES = 60     # minutes between checks when looping
MAX_RETRIES = 3                 # max retry attempts per API call
RETRY_BACKOFF_SECONDS = 2       # base backoff, doubles each retry

API_BASE_URL = "https://api.frankfurter.dev/v1/latest"

# Currency pairs to monitor, as (base, quote) tuples.
PAIRS = [
    ("GBP", "USD"),
    ("GBP", "EUR"),
    ("GBP", "JPY"),
    ("EUR", "USD"),
    ("USD", "JPY"),
]

CSV_LOG_FILE = "rates_log.csv"
ALERTS_LOG_FILE = "alerts_log.csv"
EXCEL_FILE = "rates_report.xlsx"

CSV_HEADER = ["timestamp", "pair", "rate"]
ALERTS_HEADER = ["timestamp", "pair", "old_rate", "new_rate", "pct_change"]


def pair_name(base, quote):
    return f"{base}/{quote}"


# --------------------------------------------------------------------------
# FETCH
# --------------------------------------------------------------------------

def fetch_rates():
    """
    Fetch current rates for all monitored pairs from the Frankfurter API.

    Groups pairs by base currency so we only make one request per unique
    base (3 requests total for 5 pairs instead of 5). Retries each request
    up to MAX_RETRIES times with exponential backoff before giving up.

    Returns a dict of {"BASE/QUOTE": rate}. Pairs that fail to fetch after
    all retries are simply omitted (caller treats them as "no new data").
    """
    bases_to_quotes = {}
    for base, quote in PAIRS:
        bases_to_quotes.setdefault(base, []).append(quote)

    rates = {}
    for base, quotes in bases_to_quotes.items():
        params = {"base": base, "symbols": ",".join(quotes)}
        data = _get_with_retries(API_BASE_URL, params)
        if data is None:
            print(f"[WARN] Giving up on base currency {base} after {MAX_RETRIES} attempts.")
            continue
        for quote, rate in data.get("rates", {}).items():
            rates[pair_name(base, quote)] = rate

    return rates


def _get_with_retries(url, params):
    """GET request with simple retry + exponential backoff. Returns parsed JSON or None."""
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            resp = requests.get(url, params=params, timeout=10)
            resp.raise_for_status()
            return resp.json()
        except requests.RequestException as exc:
            print(f"[WARN] Request failed (attempt {attempt}/{MAX_RETRIES}): {exc}")
            if attempt < MAX_RETRIES:
                time.sleep(RETRY_BACKOFF_SECONDS * attempt)
    return None


# --------------------------------------------------------------------------
# LOAD PREVIOUS / LOGGING
# --------------------------------------------------------------------------

def load_history():
    """
    Load all previously logged rows from rates_log.csv.

    Returns a list of dicts: {"timestamp": ..., "pair": ..., "rate": float}.
    Returns an empty list if the file doesn't exist yet (first run).
    """
    if not os.path.exists(CSV_LOG_FILE):
        return []

    rows = []
    with open(CSV_LOG_FILE, "r", newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            rows.append({
                "timestamp": row["timestamp"],
                "pair": row["pair"],
                "rate": float(row["rate"]),
            })
    return rows


def load_previous(history):
    """
    From the logged history, derive:
      - last_rates: {pair: most recent rate before this run}
      - first_rates: {pair: earliest ever logged rate}

    On the very first run, history is empty, so both dicts are empty and
    the caller should treat every pair as "no previous data" (baseline only).
    """
    last_rates = {}
    first_rates = {}
    for row in history:
        pair = row["pair"]
        if pair not in first_rates:
            first_rates[pair] = row["rate"]
        last_rates[pair] = row["rate"]  # keeps getting overwritten -> ends up as the last one
    return last_rates, first_rates


def log_rates(rates, timestamp):
    """Append one timestamped row per pair to rates_log.csv (creating it with a header if needed)."""
    file_exists = os.path.exists(CSV_LOG_FILE)
    with open(CSV_LOG_FILE, "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        if not file_exists:
            writer.writerow(CSV_HEADER)
        for pair, rate in rates.items():
            writer.writerow([timestamp, pair, rate])


def load_alerts_history():
    """Load all previously fired alerts from alerts_log.csv. Empty list if none yet."""
    if not os.path.exists(ALERTS_LOG_FILE):
        return []

    rows = []
    with open(ALERTS_LOG_FILE, "r", newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            rows.append(row)
    return rows


# --------------------------------------------------------------------------
# COMPARE + ALERT
# --------------------------------------------------------------------------

def check_alerts(rates, last_rates, timestamp):
    """
    Compare each newly fetched rate to its previous logged value.

    Fires an alert (via send_alert) for any pair whose absolute % change
    exceeds ALERT_THRESHOLD_PCT. Returns the list of alerts fired this run
    (empty on the first run, since there's nothing to compare against).
    """
    alerts = []
    for pair, new_rate in rates.items():
        old_rate = last_rates.get(pair)
        if old_rate is None:
            continue  # no previous data for this pair yet -> nothing to compare

        pct_change = (new_rate - old_rate) / old_rate * 100

        if abs(pct_change) > ALERT_THRESHOLD_PCT:
            alert = {
                "timestamp": timestamp,
                "pair": pair,
                "old_rate": old_rate,
                "new_rate": new_rate,
                "pct_change": pct_change,
            }
            send_alert(alert)
            alerts.append(alert)

    return alerts


def send_alert(alert):
    """
    Deliver an alert. Currently prints to console; swap/extend this function
    to also POST to a Slack webhook or send an email without touching any
    other part of the pipeline.
    """
    direction = "UP" if alert["pct_change"] > 0 else "DOWN"
    print(
        "\n"
        "==================== RATE ALERT ====================\n"
        f"  Pair:        {alert['pair']}\n"
        f"  Change:      {alert['old_rate']:.4f} -> {alert['new_rate']:.4f} ({direction})\n"
        f"  % Change:    {alert['pct_change']:+.3f}%\n"
        f"  Time:        {alert['timestamp']}\n"
        "======================================================\n"
    )

    # --- Slack webhook example (uncomment and set SLACK_WEBHOOK_URL to enable) ---
    # requests.post(SLACK_WEBHOOK_URL, json={
    #     "text": f"Rate alert: {alert['pair']} {alert['old_rate']:.4f} -> "
    #             f"{alert['new_rate']:.4f} ({alert['pct_change']:+.3f}%)"
    # })

    # --- Email example (uncomment and configure SMTP settings to enable) ---
    # send_email(
    #     subject=f"Rate alert: {alert['pair']}",
    #     body=f"{alert['old_rate']:.4f} -> {alert['new_rate']:.4f} ({alert['pct_change']:+.3f}%)",
    # )

    # Persist the alert so it survives restarts and can be rendered into the Alerts sheet.
    file_exists = os.path.exists(ALERTS_LOG_FILE)
    with open(ALERTS_LOG_FILE, "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        if not file_exists:
            writer.writerow(ALERTS_HEADER)
        writer.writerow([
            alert["timestamp"], alert["pair"],
            alert["old_rate"], alert["new_rate"], f"{alert['pct_change']:.4f}",
        ])


# --------------------------------------------------------------------------
# EXCEL REPORT
# --------------------------------------------------------------------------

HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF")
GREEN_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
RED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")


def _write_header(ws, headers):
    for col_idx, title in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=title)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"


def _autosize_columns(ws):
    for col_cells in ws.columns:
        length = max((len(str(c.value)) for c in col_cells if c.value is not None), default=10)
        col_letter = get_column_letter(col_cells[0].column)
        ws.column_dimensions[col_letter].width = length + 2


def update_excel(history, alerts_history, rates, last_rates, first_rates):
    """
    Rebuild rates_report.xlsx from the current CSV-backed source of truth:
      - History: every logged row, ever.
      - Alerts:  every alert ever fired.
      - Latest:  current rate per pair, % change since previous check and
                 since the very first check, with green/red conditional
                 formatting.

    The CSV files (rates_log.csv, alerts_log.csv) are the durable source of
    truth; the workbook is just a formatted view regenerated each run, so a
    crash mid-write to the .xlsx can never corrupt the underlying data.
    """
    wb = Workbook()

    # ---- History sheet ----
    ws_history = wb.active
    ws_history.title = "History"
    _write_header(ws_history, CSV_HEADER)
    for row_idx, row in enumerate(history, start=2):
        ws_history.cell(row=row_idx, column=1, value=row["timestamp"])
        ws_history.cell(row=row_idx, column=2, value=row["pair"])
        ws_history.cell(row=row_idx, column=3, value=row["rate"])
    _autosize_columns(ws_history)

    # ---- Alerts sheet ----
    ws_alerts = wb.create_sheet("Alerts")
    _write_header(ws_alerts, ALERTS_HEADER)
    for row_idx, row in enumerate(alerts_history, start=2):
        ws_alerts.cell(row=row_idx, column=1, value=row["timestamp"])
        ws_alerts.cell(row=row_idx, column=2, value=row["pair"])
        ws_alerts.cell(row=row_idx, column=3, value=float(row["old_rate"]))
        ws_alerts.cell(row=row_idx, column=4, value=float(row["new_rate"]))
        ws_alerts.cell(row=row_idx, column=5, value=float(row["pct_change"]))
    _autosize_columns(ws_alerts)

    # ---- Latest sheet ----
    ws_latest = wb.create_sheet("Latest")
    latest_header = ["pair", "current_rate", "pct_change_since_previous", "pct_change_since_first"]
    _write_header(ws_latest, latest_header)

    for row_idx, (pair, rate) in enumerate(sorted(rates.items()), start=2):
        prev = last_rates.get(pair)
        first = first_rates.get(pair)
        pct_since_prev = (rate - prev) / prev * 100 if prev is not None else None
        pct_since_first = (rate - first) / first * 100 if first is not None else None

        ws_latest.cell(row=row_idx, column=1, value=pair)
        ws_latest.cell(row=row_idx, column=2, value=rate)
        ws_latest.cell(row=row_idx, column=3, value=pct_since_prev)
        ws_latest.cell(row=row_idx, column=4, value=pct_since_first)

    last_row = max(ws_latest.max_row, 2)
    for col in ("C", "D"):
        cell_range = f"{col}2:{col}{last_row}"
        ws_latest.conditional_formatting.add(
            cell_range, CellIsRule(operator="greaterThan", formula=["0"], fill=GREEN_FILL)
        )
        ws_latest.conditional_formatting.add(
            cell_range, CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL)
        )
    _autosize_columns(ws_latest)

    wb.save(EXCEL_FILE)


# --------------------------------------------------------------------------
# MAIN
# --------------------------------------------------------------------------

def run_check():
    """Run a single fetch -> log -> compare -> alert -> report cycle. Returns a status summary."""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    history_before = load_history()
    last_rates, first_rates = load_previous(history_before)

    rates = fetch_rates()
    if not rates:
        print(f"[{timestamp}] ERROR: failed to fetch any rates this cycle. Skipping log/alert/report.")
        return {"timestamp": timestamp, "pairs": 0, "alerts": 0}

    is_baseline_run = len(history_before) == 0

    log_rates(rates, timestamp)
    alerts = check_alerts(rates, last_rates, timestamp)

    # Reload full history (now including the rows we just wrote) for the Excel report.
    history_after = load_history()
    alerts_history = load_alerts_history()
    update_excel(history_after, alerts_history, rates, last_rates, first_rates)

    if is_baseline_run:
        print(f"[{timestamp}] Baseline check: logged {len(rates)} pairs, no previous data to compare against.")
    for pair, rate in sorted(rates.items()):
        print(f"    {pair}: {rate}")

    return {"timestamp": timestamp, "pairs": len(rates), "alerts": len(alerts)}


def main():
    parser = argparse.ArgumentParser(description="Monitor exchange rates via the Frankfurter API.")
    parser.add_argument("--once", action="store_true", help="Run a single check and exit (for cron/Task Scheduler).")
    args = parser.parse_args()

    if args.once:
        result = run_check()
        print(
            f"\n[STATUS] {result['timestamp']} | pairs checked: {result['pairs']} | "
            f"alerts fired: {result['alerts']}"
        )
        return

    print(f"Starting monitor loop: checking every {CHECK_INTERVAL_MINUTES} minute(s). Ctrl+C to stop.")
    try:
        while True:
            result = run_check()
            next_check = datetime.now().timestamp() + CHECK_INTERVAL_MINUTES * 60
            next_check_str = datetime.fromtimestamp(next_check).strftime("%Y-%m-%d %H:%M:%S")
            print(
                f"\n[STATUS] {result['timestamp']} | pairs checked: {result['pairs']} | "
                f"alerts fired: {result['alerts']} | next check: {next_check_str}\n"
            )
            time.sleep(CHECK_INTERVAL_MINUTES * 60)
    except KeyboardInterrupt:
        print("\nMonitor stopped by user.")
        sys.exit(0)


if __name__ == "__main__":
    main()
