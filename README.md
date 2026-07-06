# Exchange Rate Monitor — Fetch → Log → Compare → Alert Pipeline

A Python monitoring tool that polls the [Frankfurter](https://frankfurter.dev) exchange rate API on a schedule, logs every check to CSV, compares each new rate against its last logged value, and fires an alert when the change exceeds a configurable threshold — all backed by a formatted Excel report.

Built to demonstrate a complete, production-style monitoring pipeline: not just hitting an API, but handling the parts that matter in practice — retries on failure, a durable history you can audit, a "first run has no baseline" edge case, and an alerting hook that's trivial to wire up to Slack or email.

## What it does

- Polls 5 currency pairs — **GBP/USD, GBP/EUR, GBP/JPY, EUR/USD, USD/JPY** — grouping requests by base currency (3 API calls instead of 5)
- Retries failed requests up to 3 times with exponential backoff
- Appends every check to `rates_log.csv` — the durable source of truth
- Compares each new rate to the last logged value and to the very first ever logged value
- Fires a console alert (pluggable — see `send_alert`) when the % change exceeds `ALERT_THRESHOLD_PCT`
- Regenerates a formatted `rates_report.xlsx` every run with three sheets: History, Alerts, Latest

## Output files

| File | Description |
|------|-------------|
| `rates_log.csv` | Every logged check, ever — timestamp, pair, rate |
| `alerts_log.csv` | Every alert ever fired — timestamp, pair, old/new rate, % change |
| `rates_report.xlsx` | Formatted Excel: styled headers, frozen panes, auto-sized columns, conditional color formatting |

### Excel report

**History** — full logged history, bold header, frozen top row:

![History sheet](History.PNG)

**Latest** — current rate per pair with % change since the previous check and since the first ever check, green/red conditional formatting on the change columns:

![Latest sheet](Latest.PNG)

**Alerts** — every alert ever triggered:

![Alerts sheet](Alert.PNG)

## Testing the alert logic

Frankfurter's underlying ECB reference rates only update once per business day, so two checks a few minutes apart will usually be identical — not useful for testing the comparison logic on demand. To verify the alert path fires correctly, the last logged `GBP/USD` rate in `rates_log.csv` was hand-edited from `1.3345` down to `1.30`, then the monitor was run again. It correctly detected a +2.65% deviation, exceeded the 0.1% threshold, printed a formatted console alert, and wrote the row to both `alerts_log.csv` and the Alerts sheet — the screenshots above are from that run.

## Tech

Python · requests · openpyxl

Clean function-based structure: `fetch_rates`, `load_previous`, `log_rates`, `check_alerts`, `send_alert`, `update_excel`, `main`.

## Run it

```bash
pip install -r requirements.txt

# Single check, then exit — good for cron / Task Scheduler
python monitor.py --once

# Loop forever, checking every CHECK_INTERVAL_MINUTES (default 60)
python monitor.py
```

## Config

Both live as constants at the top of `monitor.py`:

```python
ALERT_THRESHOLD_PCT = 0.1       # % change that triggers an alert
CHECK_INTERVAL_MINUTES = 60     # minutes between checks when looping
```

## Notes

Uses the free, no-API-key [Frankfurter](https://api.frankfurter.dev) exchange rate API. `send_alert` currently prints to console; it's structured so a Slack webhook or SMTP email call can be dropped in without touching the fetch/log/compare logic.
