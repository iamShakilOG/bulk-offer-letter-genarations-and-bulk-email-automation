Contract Automation - Quick Run

1) Double-click RUN_ME.bat
2) If asked, enter your sender email (press Enter to keep default)
3) If asked, paste your SMTP app password (input is hidden)
4) Choose y to save it for next time (optional)
5) Check the logs folder after completion

Files you may edit:
- config.json (SMTP settings, file paths)
- email_subject.txt (email subject template)
- email_body.txt (email body template)
- recipients.csv (recipient data)

Notes:
- You must have LibreOffice installed and the path in config.json must be correct.
- The password is saved in .env if you choose to save it.
- You can also save sender email in .env as SMTP_USERNAME (and optional SMTP_FROM_NAME).
