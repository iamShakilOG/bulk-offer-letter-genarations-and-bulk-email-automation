# Contract Automation

## Overview
This tool generates individualized appointment letters from a DOCX template and sends them by email in bulk.

## Quick Start (Windows)
1. Double-click `RUN_ME.bat`.
2. When prompted, enter the sender email (press Enter to keep the default from `config.json`).
3. When prompted, paste the SMTP app password (input is hidden).
4. Choose `y` to save the values for next time (optional).
5. Check the `logs` folder after completion.

## Folder Structure
- `src/`: Main automation script
- `templates/`: DOCX and email templates
- `data/`: Recipient CSV files
- `output/`: Generated DOCX/PDF files
- `logs/`: Run logs and reports

## Configuration Files
- `config.json`: SMTP settings and file paths
- `templates/email_subject.txt`: Email subject template
- `templates/email_body.txt`: Email body template
- `data/recipients.csv`: Recipient data (confidential)
- `requirements.txt`: Python dependencies
- `config.example.json`: Safe example config
- `data/recipients.example.csv`: Safe example CSV

## Requirements
- Python 3.9+
- LibreOffice must be installed
- `config.json` must include the correct LibreOffice path

## Install Dependencies
1. Open Command Prompt in this folder
2. Run: `pip install -r requirements.txt`

## Saved Credentials (Optional)
- SMTP app password is stored in `.env` as `SMTP_APP_PASSWORD`
- Sender email can be stored in `.env` as `SMTP_USERNAME`
- Optional display name can be stored in `.env` as `SMTP_FROM_NAME`

## Output
- Generated DOCX and PDF files are stored in the folder set by `output_dir`
- Logs are written to the `logs` folder
