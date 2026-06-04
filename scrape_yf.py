import os
import sys
import smtplib
import time
import requests
from bs4 import BeautifulSoup
from datetime import datetime, timedelta, timezone, time as dtime
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
from zoneinfo import ZoneInfo
from dotenv import load_dotenv
import pandas as pd

load_dotenv()  # loads .env when running locally; env vars from GitHub Secrets take precedence

# ── config ────────────────────────────────────────────────────────────────────
OUTPUT_FILE = "spy_options.xlsx"
SENDER_EMAIL = os.environ["SENDER_EMAIL"]
SENDER_APP_PASSWORD = os.environ["SENDER_APP_PASSWORD"]
RECIPIENTS = [r.strip() for r in os.environ["RECIPIENTS"].split(",")]
ET = ZoneInfo("America/New_York")
RUN_AT = dtime(15, 55)  # 3:55 PM ET
# ─────────────────────────────────────────────────────────────────────────────


def next_run_dt():
    """Return the next weekday datetime at 3:55 PM ET."""
    now = datetime.now(ET)
    candidate = datetime.combine(now.date(), RUN_AT, tzinfo=ET)
    if now >= candidate:
        candidate += timedelta(days=1)
    while candidate.weekday() >= 5:  # skip Saturday and Sunday
        candidate += timedelta(days=1)
    return candidate


def get_expiry_timestamp():
    """Return Unix timestamp for next trading day midnight UTC.
    Friday -> Monday (skip weekend), otherwise -> tomorrow."""
    now_et = datetime.now(ET)
    days_ahead = 3 if now_et.weekday() == 4 else 1
    next_trading_day = now_et.date() + timedelta(days=days_ahead)
    midnight_utc = datetime(
        next_trading_day.year,
        next_trading_day.month,
        next_trading_day.day,
        tzinfo=timezone.utc,
    )
    return int(midnight_utc.timestamp())


def parse_table(table):
    rows = table.find_all("tr")
    data = [[c.get_text(strip=True) for c in row.find_all(["th", "td"])] for row in rows]
    headers = data[0] if data else []
    return pd.DataFrame(data[1:], columns=headers) if len(data) > 1 else pd.DataFrame()


def run():
    # On GitHub Actions: two cron triggers fire (one for EDT, one for EST).
    # Only proceed if the current ET time is actually within the 3:55 PM window.
    if os.getenv("GITHUB_ACTIONS") and os.getenv("GITHUB_EVENT_NAME") != "workflow_dispatch":
        now_et = datetime.now(ET)
        if not (dtime(15, 50) <= now_et.time() <= dtime(16, 5)):
            print(f"Outside 3:55 PM ET window (current: {now_et.strftime('%H:%M %Z')}), skipping.")
            sys.exit(0)

    timestamp = get_expiry_timestamp()
    expiry_date = datetime.fromtimestamp(timestamp, tz=timezone.utc).strftime("%Y-%m-%d")
    print(f"Fetching SPY options for expiry {expiry_date} (timestamp={timestamp})")

    url = f"https://finance.yahoo.com/quote/SPY/options/?date={timestamp}"
    req_headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/137.0.0.0 Safari/537.36"
        ),
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9",
    }

    response = requests.get(url, headers=req_headers)
    response.raise_for_status()

    soup = BeautifulSoup(response.text, "html.parser")
    tables = soup.select("div.tableContainer table")

    sheet_names = ["Call", "Put"]
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        for i, table in enumerate(tables[:2]):
            df = parse_table(table)
            df.insert(0, "Date", expiry_date)
            df.to_excel(writer, sheet_name=sheet_names[i], index=False)
            print(f"{sheet_names[i]} table: {len(df)} rows written")

    print(f"Saved to {OUTPUT_FILE}")

    # ── email ─────────────────────────────────────────────────────────────────
    msg = MIMEMultipart()
    msg["From"] = SENDER_EMAIL
    msg["To"] = ", ".join(RECIPIENTS)
    msg["Subject"] = f"SPY Options Data — {expiry_date}"
    msg.attach(MIMEText(
        f"Please find the latest SPY options data attached for expiry {expiry_date}.", "plain"
    ))

    with open(OUTPUT_FILE, "rb") as f:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", f"attachment; filename={OUTPUT_FILE}")
    msg.attach(part)

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
        server.login(SENDER_EMAIL, SENDER_APP_PASSWORD)
        server.sendmail(SENDER_EMAIL, RECIPIENTS, msg.as_string())

    print(f"Email sent to: {', '.join(RECIPIENTS)}")


# ── entry point ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    if os.getenv("GITHUB_ACTIONS"):
        # GitHub Actions handles scheduling — just run once
        run()
    else:
        # Local: loop forever, sleeping until next 3:55 PM ET weekday
        print("Scheduler started — will run every weekday at 3:55 PM ET.")
        while True:
            next_run = next_run_dt()
            sleep_secs = (next_run - datetime.now(ET)).total_seconds()
            print(f"Next run: {next_run.strftime('%Y-%m-%d %H:%M %Z')} (sleeping {sleep_secs:.0f}s)")
            time.sleep(sleep_secs)
            print(f"Running at {datetime.now(ET).strftime('%Y-%m-%d %H:%M:%S %Z')}")
            try:
                run()
            except Exception as e:
                print(f"ERROR: {e} — will retry at next scheduled time")
