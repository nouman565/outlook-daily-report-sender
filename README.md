# Outlook Classic Daily Report Sender

A lightweight, **zero-password** Python automation script that automatically locates your daily Excel report, counts processed rows, attaches the file, and sends (or drafts) stakeholder updates through **Microsoft Outlook Classic** via `win32com`.

![Demo Preview](docs/demo.png)

## Why I Built This
Corporate Microsoft 365 environments often disable basic SMTP authentication and enforce MFA, breaking traditional `smtplib` scripts. Automating Outlook Classic directly via COM eliminates passwords, App Passwords, and browser login walls.

## Features
- **Zero stored credentials** — Uses your existing signed-in Outlook Classic session (works seamlessly with MFA).
- **Smart daily file detection** — Finds `daily_results_YYYY-MM-DD.xlsx` automatically, or falls back to the most recent matching report.
- **Dynamic summary counts** — Reads the Excel workbook to inject the exact record count into the subject and body.
- **Multi-account support** — Explicitly selects the matching `from_account` when multiple mailboxes are configured.
- **Config-driven (`email_config.json`)** — Easily update `to`, `cc`, templates, and `auto_send` without editing Python code.
- **Safe draft mode** — Set `"auto_send": false` to review in Outlook before clicking Send, or `true` for one-click delivery.

## Quick Start
```bash
pip install -r requirements.txt
cp email_config.example.json email_config.json
python send_report.py
```

## Security Note
Never commit `email_config.json` or real `.xlsx` reports. Both are excluded via `.gitignore`.

## License
MIT License
