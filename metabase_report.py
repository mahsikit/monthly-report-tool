"""
Metabase Report Automation Script
Downloads reports from Metabase and optionally emails them.

Usage:
    python metabase_report.py             # normal run
    python metabase_report.py --test      # run immediately (skip schedule check)
    python metabase_report.py --connect   # test connection and list available questions
"""

import argparse
import os
import sys
import smtplib
import traceback
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
from pathlib import Path

import requests
import yaml
from dotenv import load_dotenv


# ─── Paths ────────────────────────────────────────────────────────────────────

SCRIPT_DIR = Path(__file__).parent
REPORTS_DIR = SCRIPT_DIR / "reports"
CONFIG_FILE = SCRIPT_DIR / "config.yaml"
ENV_FILE = SCRIPT_DIR / ".env"


# ─── Config loading ───────────────────────────────────────────────────────────

def load_config():
    load_dotenv(ENV_FILE)
    with open(CONFIG_FILE, "r") as f:
        return yaml.safe_load(f)


# ─── Metabase auth ────────────────────────────────────────────────────────────

def authenticate(base_url: str, username: str, password: str) -> str:
    """Authenticate with Metabase and return session token."""
    url = f"{base_url.rstrip('/')}/api/session"
    try:
        resp = requests.post(
            url,
            json={"username": username, "password": password},
            timeout=30,
        )
        resp.raise_for_status()
        token = resp.json().get("id")
        if not token:
            raise ValueError("Authentication succeeded but no session token returned.")
        print(f"  [OK] Authenticated as {username}")
        return token
    except requests.exceptions.ConnectionError:
        print(f"  [ERROR] Cannot connect to Metabase at {base_url}")
        print("          Check the URL in config.yaml and your internet connection.")
        sys.exit(1)
    except requests.exceptions.HTTPError as e:
        status = e.response.status_code
        if status == 401:
            print("  [ERROR] Authentication failed: wrong username or password.")
        elif status == 404:
            print(f"  [ERROR] Metabase API not found at {url} — verify the URL.")
        else:
            print(f"  [ERROR] HTTP {status} during authentication: {e}")
        sys.exit(1)


# ─── Connection test / card discovery ────────────────────────────────────────

def list_questions(base_url: str, token: str):
    """Fetch all questions (cards) and print them grouped by collection folder."""
    url = f"{base_url.rstrip('/')}/api/card"
    headers = {"X-Metabase-Session": token}

    try:
        resp = requests.get(url, headers=headers, timeout=30)
        resp.raise_for_status()
        cards = resp.json()

        if not cards:
            print("  [INFO] No questions found. Your account may have no accessible questions.")
            return

        # Group by collection name
        from collections import defaultdict
        groups = defaultdict(list)
        for card in cards:
            coll = (card.get("collection") or {}).get("name", "(No Collection)")
            groups[coll].append(card)

        total = 0
        for coll_name in sorted(groups.keys()):
            questions = sorted(groups[coll_name], key=lambda c: c.get("id", 0))
            print(f"\n  📁 {coll_name}  ({len(questions)} question(s))")
            print("  " + "-" * 60)
            for card in questions:
                card_id = card.get("id", "?")
                name    = card.get("name", "(unnamed)")[:50]
                kind    = card.get("display", "table")
                print(f"    [{card_id:>4}]  {name:<52}  {kind}")
            total += len(questions)

        print(f"\n  Total: {total} question(s) across {len(groups)} collection(s).")
        print("\n  To download one, add it to config.yaml:")
        print("    reports:")
        print("      - id: <ID>")
        print("        name: my_report_name")

    except requests.exceptions.HTTPError as e:
        print(f"  [ERROR] Could not list questions: HTTP {e.response.status_code}")
    except Exception as e:
        print(f"  [ERROR] Unexpected error listing questions: {e}")


# ─── Report download ─────────────────────────────────────────────────────────

def download_report(base_url: str, token: str, card_id: int, report_name: str) -> Path:
    """Download a Metabase card as Excel and save to /reports."""
    REPORTS_DIR.mkdir(exist_ok=True)
    date_str = datetime.now().strftime("%Y-%m-%d")
    filename = REPORTS_DIR / f"{report_name}_{date_str}.xlsx"

    url = f"{base_url.rstrip('/')}/api/card/{card_id}/query/xlsx"
    headers = {"X-Metabase-Session": token}

    try:
        print(f"  [..] Downloading card #{card_id} ({report_name})...")
        resp = requests.post(url, headers=headers, timeout=120)
        resp.raise_for_status()

        content_type = resp.headers.get("Content-Type", "")
        if "json" in content_type:
            # Metabase returned an error body instead of a file
            error = resp.json()
            raise ValueError(f"Metabase returned error: {error.get('message', error)}")

        with open(filename, "wb") as f:
            f.write(resp.content)

        size_kb = filename.stat().st_size / 1024
        print(f"  [OK] Saved → {filename.name} ({size_kb:.1f} KB)")
        return filename

    except requests.exceptions.HTTPError as e:
        status = e.response.status_code
        if status == 403:
            print(f"  [ERROR] Access denied for card #{card_id}. Check Metabase permissions.")
        elif status == 404:
            print(f"  [ERROR] Card #{card_id} not found. Check the ID in config.yaml.")
        else:
            print(f"  [ERROR] HTTP {status} while downloading card #{card_id}: {e}")
        return None
    except ValueError as e:
        print(f"  [ERROR] {e}")
        return None
    except Exception as e:
        print(f"  [ERROR] Unexpected error downloading card #{card_id}: {e}")
        return None


# ─── Email ────────────────────────────────────────────────────────────────────

def send_email(config: dict, attachments: list[Path]):
    """Send email with report attachments via Gmail SMTP."""
    sender = os.getenv("GMAIL_SENDER")
    app_password = os.getenv("GMAIL_APP_PASSWORD")

    if not sender or not app_password:
        print("  [SKIP] Email skipped: GMAIL_SENDER or GMAIL_APP_PASSWORD not set in .env")
        return

    email_cfg = config.get("email", {})
    recipients = email_cfg.get("recipients", [])
    if not recipients:
        print("  [SKIP] Email skipped: no recipients in config.yaml")
        return

    date_str = datetime.now().strftime("%Y-%m-%d")
    subject = email_cfg.get("subject", "Metabase Report - {date}").format(date=date_str)
    body = email_cfg.get("body", "Please find the attached report.").format(date=date_str)

    msg = MIMEMultipart()
    msg["From"] = sender
    msg["To"] = ", ".join(recipients)
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain"))

    for path in attachments:
        if path is None or not path.exists():
            continue
        with open(path, "rb") as f:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(f.read())
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", f'attachment; filename="{path.name}"')
        msg.attach(part)

    try:
        print(f"  [..] Sending email to: {', '.join(recipients)}")
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(sender, app_password)
            server.sendmail(sender, recipients, msg.as_string())
        print("  [OK] Email sent successfully.")
    except smtplib.SMTPAuthenticationError:
        print("  [ERROR] Gmail authentication failed.")
        print("          Make sure you're using an App Password, not your Gmail password.")
        print("          Guide: https://support.google.com/accounts/answer/185833")
    except smtplib.SMTPException as e:
        print(f"  [ERROR] SMTP error while sending email: {e}")
    except Exception as e:
        print(f"  [ERROR] Unexpected error sending email: {e}")


# ─── Main ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Metabase Report Automation")
    parser.add_argument(
        "--test",
        action="store_true",
        help="Run immediately (useful for testing without waiting for cron schedule)",
    )
    parser.add_argument(
        "--connect",
        action="store_true",
        help="Test connection to Metabase and list all accessible questions/cards",
    )
    args = parser.parse_args()

    print("=" * 55)
    print("  Metabase Report Automation")
    print(f"  {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    if args.test:
        print("  Mode: TEST RUN")
    elif args.connect:
        print("  Mode: CONNECTION TEST")
    print("=" * 55)

    # Load config
    try:
        config = load_config()
    except FileNotFoundError as e:
        print(f"[ERROR] Config file not found: {e}")
        sys.exit(1)
    except yaml.YAMLError as e:
        print(f"[ERROR] Invalid config.yaml: {e}")
        sys.exit(1)

    base_url = config["metabase"]["url"]
    username = os.getenv("METABASE_USERNAME")
    password = os.getenv("METABASE_PASSWORD")

    if not username or not password:
        print("[ERROR] METABASE_USERNAME or METABASE_PASSWORD not set in .env")
        sys.exit(1)

    # ── Connection-test mode ──────────────────────────────────────────────────
    if args.connect:
        print("\n[1/2] Authenticating...")
        token = authenticate(base_url, username, password)
        print("\n[2/2] Listing accessible questions...")
        list_questions(base_url, token)
        print("\n" + "=" * 55)
        print("  Connection test complete.")
        print("=" * 55)
        return

    # ── Normal / test-run mode ────────────────────────────────────────────────
    reports_cfg = config.get("reports", [])
    if not reports_cfg:
        print("[ERROR] No reports defined in config.yaml")
        sys.exit(1)

    # Step 1: Authenticate
    print("\n[1/3] Authenticating...")
    token = authenticate(base_url, username, password)

    # Step 2: Download reports
    print(f"\n[2/3] Downloading {len(reports_cfg)} report(s)...")
    downloaded = []
    for report in reports_cfg:
        path = download_report(
            base_url=base_url,
            token=token,
            card_id=report["id"],
            report_name=report["name"],
        )
        if path:
            downloaded.append(path)

    if not downloaded:
        print("\n[WARNING] No reports were downloaded successfully.")
    else:
        print(f"\n  {len(downloaded)}/{len(reports_cfg)} report(s) downloaded.")

    # Step 3: Email
    print("\n[3/3] Sending email...")
    send_email(config, downloaded)

    print("\n" + "=" * 55)
    print("  Done.")
    print("=" * 55)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n[INTERRUPTED] Script stopped by user.")
        sys.exit(0)
    except Exception as e:
        print(f"\n[FATAL] Unexpected error: {e}")
        traceback.print_exc()
        sys.exit(1)
