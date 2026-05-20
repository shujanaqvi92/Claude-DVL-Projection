"""Send the weekly variance digest via Gmail SMTP.

Reads SMTP credentials from email_config.json in the same folder.
Sends an HTML email with the latest variance report attached.

Usage:
    python3 send_digest_email.py <report_xlsx_path> <html_body_path> [subject]
"""
import sys
import json
import smtplib
import ssl
import os
from email.message import EmailMessage
from datetime import date
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
CONFIG_PATH = SCRIPT_DIR / "email_config.json"


def load_config():
    if not CONFIG_PATH.exists():
        print(f"ERROR: {CONFIG_PATH} not found.", file=sys.stderr)
        print("Create email_config.json with keys: smtp_user, smtp_password, recipients (list)", file=sys.stderr)
        sys.exit(1)
    with open(CONFIG_PATH) as f:
        return json.load(f)


def send(report_path, html_body, subject):
    cfg = load_config()
    user = cfg["smtp_user"]
    # Strip any whitespace (regular, non-breaking, tabs) from the app password
    import re
    pw = re.sub(r"\s+", "", cfg["smtp_password"])
    recipients = cfg.get("recipients", [user])
    cc = cfg.get("cc", [])

    msg = EmailMessage()
    msg["From"] = user
    msg["To"] = ", ".join(recipients)
    if cc:
        msg["Cc"] = ", ".join(cc)
    msg["Subject"] = subject
    msg.set_content("Your email client doesn't support HTML. Open the attached .xlsx file for the full report.")
    msg.add_alternative(html_body, subtype="html")

    # Attach the Excel report
    if report_path and os.path.exists(report_path):
        with open(report_path, "rb") as f:
            data = f.read()
        msg.add_attachment(
            data,
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=os.path.basename(report_path),
        )
    else:
        print(f"WARN: attachment not found at {report_path}", file=sys.stderr)

    ctx = ssl.create_default_context()
    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=ctx) as server:
        server.login(user, pw)
        server.send_message(msg)
    print(f"Sent to {recipients} (cc: {cc})")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: send_digest_email.py <report.xlsx> <body.html> [subject]")
        sys.exit(1)
    report = sys.argv[1]
    body_path = sys.argv[2]
    subject = sys.argv[3] if len(sys.argv) > 3 else f"Q2 2026 Weekly Variance Report — {date.today().isoformat()}"
    with open(body_path) as f:
        body = f.read()
    send(report, body, subject)
