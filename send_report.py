"""
Outlook Classic Daily Report Sender
-----------------------------------
Automatically locates today's Excel report (or the most recent matching file),
counts processed records, and drafts/sends it via Microsoft Outlook Classic
(`win32com.client`) with zero stored passwords and full MFA compatibility.

Usage:
    python send_report.py
"""

from __future__ import annotations

import json
import sys
from datetime import datetime
from pathlib import Path

try:
    import openpyxl
except ImportError:
    print("Missing dependency: openpyxl")
    print("Install with: pip install -r requirements.txt")
    sys.exit(1)

try:
    import win32com.client  # type: ignore
except ImportError:
    print("Missing dependency: pywin32 (Windows only)")
    print("Install with: pip install -r requirements.txt")
    sys.exit(1)


BASE_DIR = Path(__file__).resolve().parent
CONFIG_FILE = BASE_DIR / "email_config.json"


def load_config() -> dict:
    if not CONFIG_FILE.exists():
        print(f"[ERROR] Config file not found: {CONFIG_FILE}")
        print("Copy 'email_config.example.json' to 'email_config.json' and update recipients.")
        sys.exit(1)
    with CONFIG_FILE.open("r", encoding="utf-8") as f:
        return json.load(f)


def find_report_file(report_dir: Path, pattern_prefix: str) -> Path:
    today_name = f"{pattern_prefix}_{datetime.now().strftime('%Y-%m-%d')}.xlsx"
    today_file = report_dir / today_name
    if today_file.exists():
        return today_file

    candidates = sorted(
        report_dir.glob(f"{pattern_prefix}_*.xlsx"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    if not candidates:
        print(f"[ERROR] No report file found matching '{pattern_prefix}_*.xlsx' in {report_dir}")
        sys.exit(1)

    latest = candidates[0]
    print(f"[NOTE] Today's report ({today_name}) not found — using latest: {latest.name}")
    return latest


def count_records(excel_path: Path) -> int:
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        ws = wb.active
        count = sum(
            1
            for r in ws.iter_rows(min_row=2, values_only=True)
            if r and any(v is not None and str(v).strip() != "" for v in r)
        )
        wb.close()
        return count
    except Exception:
        return 0


def main() -> None:
    cfg = load_config()
    report_dir = Path(cfg.get("report_dir", ".")).resolve()
    prefix = str(cfg.get("report_prefix", "daily_results"))
    from_account = str(cfg.get("from_account", "")).strip()
    to_list = [str(e).strip() for e in cfg.get("to", []) if str(e).strip()]
    cc_list = [str(e).strip() for e in cfg.get("cc", []) if str(e).strip()]
    auto_send = bool(cfg.get("auto_send", False))

    if not to_list:
        print("[ERROR] No recipients configured under 'to' in email_config.json")
        sys.exit(1)

    report_path = find_report_file(report_dir, prefix)
    record_count = count_records(report_path)
    date_str = datetime.now().strftime("%Y-%m-%d")

    subject = cfg.get(
        "subject_template", "Daily Operations Report - {date} ({count} record(s))"
    ).format(date=date_str, count=record_count, file=report_path.name)

    body = cfg.get(
        "body_template",
        "Hi Team,\n\nPlease find attached the daily report for {date} ({count} record(s)).\n\nBest regards,\nOperations Team",
    ).format(date=date_str, count=record_count, file=report_path.name)

    print("=" * 64)
    print("  Outlook Classic Daily Report Sender")
    print(f"  Report   : {report_path.name} ({record_count} record(s))")
    print(f"  To       : {', '.join(to_list)}")
    if cc_list:
        print(f"  CC       : {', '.join(cc_list)}")
    print(f"  Subject  : {subject}")
    print(f"  Auto-Send: {'ON' if auto_send else 'OFF (opens draft)'}")
    print("=" * 64)

    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)  # olMailItem
    mail.To = "; ".join(to_list)
    if cc_list:
        mail.CC = "; ".join(cc_list)
    mail.Subject = subject
    mail.Body = body
    mail.Attachments.Add(str(report_path.resolve()))

    if from_account:
        for account in outlook.Session.Accounts:
            smtp_addr = (getattr(account, "SmtpAddress", "") or "").strip().lower()
            if smtp_addr == from_account.lower():
                mail.SendUsingAccount = account
                print(f"Using Outlook account: {from_account}")
                break

    if auto_send:
        mail.Send()
        print("\n>>> EMAIL SENT via Outlook Classic! <<<")
    else:
        mail.Display(False)
        print("\n>>> DRAFT OPENED in Outlook Classic! Review and click Send. <<<")


if __name__ == "__main__":
    main()
