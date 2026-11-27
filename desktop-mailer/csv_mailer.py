"""
CSV / Excel -> Outlook mail automation (send now or schedule).

Uses the Outlook desktop app already signed in on your Windows laptop,
so no SMTP password or Azure app registration is needed.

Setup (once):
    pip install pywin32 openpyxl      # openpyxl only needed for .xlsx

Usage:
    python csv_mailer.py employees.csv              # preview: opens each mail, you click Send
    python csv_mailer.py employees.csv --send       # send / schedule automatically
    python csv_mailer.py employees.xlsx --send
    python csv_mailer.py employees.csv --dry-run    # just print what would be sent (no Outlook)

File columns (header row required, any order, case-insensitive):
    DMEmail   - To address (required)
    CCEmail   - CC address (optional, use ; for many)
    SendTime  - optional, e.g. 2026-11-28 09:30 ; blank = send now, future = scheduled
    Any other column (DMName, EmpName, EmpID ...) can be used in the
    subject/body templates as {ColumnName}.
"""

import argparse
import csv
import re
import sys
from datetime import datetime
from pathlib import Path

# ---------------- EDIT YOUR TEMPLATE HERE ----------------
MAIL_SUBJECT = "Employee details - {EmpName} ({EmpID})"
MAIL_BODY = """\
Hi {DMName},<br><br>
Please find the details below:<br>
<b>Employee:</b> {EmpName}<br>
<b>Emp ID:</b> {EmpID}<br><br>
Regards,<br>Sivamani
"""
# ---------------------------------------------------------

TIME_FORMATS = ("%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S", "%d-%m-%Y %H:%M", "%d/%m/%Y %H:%M")


def read_rows(path: Path) -> list[dict]:
    """Read a .csv or .xlsx file into a list of dicts with lower-cased keys."""
    if path.suffix.lower() == ".csv":
        with path.open(newline="", encoding="utf-8-sig") as f:
            rows = list(csv.DictReader(f))
    elif path.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        ws = load_workbook(path, read_only=True, data_only=True).active
        it = ws.iter_rows(values_only=True)
        headers = [str(h).strip() if h is not None else "" for h in next(it)]
        rows = [dict(zip(headers, r)) for r in it if any(v not in (None, "") for v in r)]
    else:
        sys.exit(f"Unsupported file type: {path.suffix} (use .csv or .xlsx)")

    clean = []
    for r in rows:
        clean.append({
            str(k).strip().lower(): ("" if v is None else v if isinstance(v, datetime) else str(v).strip())
            for k, v in r.items() if k
        })
    return clean


def parse_time(value) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if not value:
        return None
    for fmt in TIME_FORMATS:
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            pass
    raise ValueError(f"Bad SendTime '{value}'. Use e.g. 2026-11-28 09:30")


def fill(template: str, row: dict) -> str:
    """Replace {ColumnName} placeholders (case-insensitive)."""
    return re.sub(r"\{(\w+)\}", lambda m: str(row.get(m.group(1).lower(), m.group(0))), template)


def main():
    ap = argparse.ArgumentParser(description="Send/schedule Outlook mails from a CSV or Excel file")
    ap.add_argument("file", type=Path)
    mode = ap.add_mutually_exclusive_group()
    mode.add_argument("--send", action="store_true", help="send/schedule automatically")
    mode.add_argument("--dry-run", action="store_true", help="print mails only, don't touch Outlook")
    args = ap.parse_args()

    if not args.file.exists():
        sys.exit(f"File not found: {args.file}")

    rows = read_rows(args.file)
    if not rows or "dmemail" not in rows[0]:
        sys.exit("File must have a 'DMEmail' column.")

    outlook = None
    if not args.dry_run:
        import win32com.client  # from pywin32
        outlook = win32com.client.Dispatch("Outlook.Application")

    now_count = scheduled = skipped = failed = 0
    for i, row in enumerate(rows, start=2):  # row 1 is the header
        to_addr = row.get("dmemail", "")
        if not to_addr:
            skipped += 1
            print(f"Row {i}: skipped (no DMEmail)")
            continue
        try:
            send_at = parse_time(row.get("sendtime"))
            if send_at and send_at <= datetime.now():
                send_at = None  # time already passed -> send now
            subject, body = fill(MAIL_SUBJECT, row), fill(MAIL_BODY, row)
            cc = row.get("ccemail", "")

            when = f"scheduled {send_at:%Y-%m-%d %H:%M}" if send_at else "now"
            if args.dry_run:
                print(f"Row {i}: To={to_addr} CC={cc or '-'} [{when}] Subject={subject}")
            else:
                mail = outlook.CreateItem(0)  # 0 = MailItem
                mail.To = to_addr
                if cc:
                    mail.CC = cc
                mail.Subject = subject
                mail.HTMLBody = body
                if send_at:
                    mail.DeferredDeliveryTime = send_at
                if args.send:
                    mail.Send()
                else:
                    mail.Display()
                print(f"Row {i}: {'sent' if args.send else 'opened'} to {to_addr} [{when}]")

            if send_at:
                scheduled += 1
            else:
                now_count += 1
        except Exception as e:
            failed += 1
            print(f"Row {i}: FAILED - {e}")

    print(f"\nDone. Now: {now_count}  Scheduled: {scheduled}  Skipped: {skipped}  Failed: {failed}")


if __name__ == "__main__":
    main()
