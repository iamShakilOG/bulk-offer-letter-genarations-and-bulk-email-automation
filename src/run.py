
# (Full automation script shortened here for packaging clarity)
# Install: pip install python-docx
# Set env variable SMTP_APP_PASSWORD before running.

import os
import json
import csv
import subprocess
import logging
from pathlib import Path
from datetime import datetime
import getpass
import zipfile
import re
from docx import Document
import smtplib
from email.message import EmailMessage

def load_text(path):
    return Path(path).read_text(encoding="utf-8").strip()

def is_empty_bonus(value):
    if value is None:
        return True
    s = str(value).strip()
    if s == "":
        return True
    try:
        return float(s) == 0.0
    except ValueError:
        return False

def get_run_positions(paragraph):
    full = ""
    runs = []
    pos = 0
    for run in paragraph.runs:
        text = run.text or ""
        start = pos
        end = pos + len(text)
        runs.append((run, start, end))
        full += text
        pos = end
    return full, runs

def apply_range(paragraph, start, end, replacement):
    full, runs = get_run_positions(paragraph)
    if start < 0 or end > len(full) or start >= end:
        return

    insert_done = False
    for run, r_start, r_end in runs:
        if r_end <= start or r_start >= end:
            continue
        before = ""
        after = ""
        if r_start <= start < r_end:
            before = run.text[: start - r_start]
        if r_start < end <= r_end:
            after = run.text[end - r_start :]
        if not insert_done:
            run.text = before + replacement + after
            insert_done = True
        else:
            run.text = before + after

def replace_in_paragraph(paragraph, old, new):
    while True:
        full, _ = get_run_positions(paragraph)
        idx = full.find(old)
        if idx == -1:
            break
        apply_range(paragraph, idx, idx + len(old), new)

def strip_bonus_sentence(paragraph, bonus_value):
    if not is_empty_bonus(bonus_value):
        return
    pattern = r"Additionally you will be entitled for a bonus amount of\\s*BDT\\s*.*?based on your performance\\."
    while True:
        full, _ = get_run_positions(paragraph)
        match = re.search(pattern, full, flags=re.IGNORECASE | re.DOTALL)
        if not match:
            break
        apply_range(paragraph, match.start(), match.end(), "")

def replace_docx(doc, mapping):
    for p in doc.paragraphs:
        for k, v in mapping.items():
            replace_in_paragraph(p, f"{{{{ {k} }}}}", v)
            replace_in_paragraph(p, f"{{{{{k}}}}}", v)
        strip_bonus_sentence(p, mapping.get("Bonus"))

def replace_text(template, mapping):
    new = template
    for k, v in mapping.items():
        new = new.replace(f"{{{{ {k} }}}}", v)
        new = new.replace(f"{{{{{k}}}}}", v)
    return new

def extract_docx_placeholders(docx_path):
    try:
        with zipfile.ZipFile(docx_path) as z:
            data = z.read("word/document.xml").decode("utf-8")
    except Exception:
        return set()

    texts = re.findall(r"<w:t[^>]*>(.*?)</w:t>", data)
    full_text = "\n".join(texts)
    found = set(re.findall(r"\{\{\s*([^}]+?)\s*\}\}", full_text))
    return {f.strip() for f in found if f.strip()}

def validate_placeholders(cfg, logger):
    placeholders = extract_docx_placeholders(cfg["template_docx"])
    if not placeholders:
        logger.info("No placeholders found in DOCX.")
        return

    available = set(cfg["csv_columns"].keys()) - {"to_email"}
    missing = sorted(p for p in placeholders if p not in available)
    if missing:
        raise ValueError(
            "Template placeholders missing in config.csv_columns: "
            + ", ".join(missing)
        )
    logger.info("Template placeholders validated.")

def convert_pdf(docx_path, out_dir, soffice_path):
    subprocess.run([
        soffice_path, "--headless", "--convert-to", "pdf",
        "--outdir", str(out_dir), str(docx_path)
    ], check=True)
    return out_dir / (docx_path.stem + ".pdf")

def send_email(host, port, username, password, msg):
    with smtplib.SMTP(host, port) as server:
        server.starttls()
        server.login(username, password)
        server.send_message(msg)

def setup_logging():
    log_dir = Path("logs")
    log_dir.mkdir(exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = log_dir / f"automation_{ts}.log"

    logger = logging.getLogger("automation")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(logging.Formatter(
        "%(asctime)s | %(levelname)s | %(message)s"
    ))

    console_handler = logging.StreamHandler()
    console_handler.setFormatter(logging.Formatter(
        "%(levelname)s | %(message)s"
    ))

    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
    return logger, log_path

def load_env_value(key):
    env_path = Path(".env")
    if not env_path.exists():
        return None
    for line in env_path.read_text(encoding="utf-8").splitlines():
        if line.strip().startswith(f"{key}="):
            return line.split("=", 1)[1].strip()
    return None

def save_env_value(key, value):
    env_path = Path(".env")
    lines = []
    if env_path.exists():
        lines = env_path.read_text(encoding="utf-8").splitlines()
    updated = False
    for i, line in enumerate(lines):
        if line.strip().startswith(f"{key}="):
            lines[i] = f"{key}={value}"
            updated = True
            break
    if not updated:
        lines.append(f"{key}={value}")
    env_path.write_text("\n".join(lines) + "\n", encoding="utf-8")

def load_env_password():
    return load_env_value("SMTP_APP_PASSWORD")

def save_env_password(password):
    save_env_value("SMTP_APP_PASSWORD", password)

def ensure_smtp_username(logger, cfg):
    username = os.getenv("SMTP_USERNAME") or load_env_value("SMTP_USERNAME")
    if username:
        return username

    default = cfg.get("smtp", {}).get("username", "")
    prompt = f"Sender email [{default}]: " if default else "Sender email: "
    username = input(prompt).strip()
    if not username:
        if default:
            return default
        raise RuntimeError("Sender email is required to send emails.")

    save_choice = input("Save sender email to .env for next time? (y/n): ").strip().lower()
    if save_choice == "y":
        save_env_value("SMTP_USERNAME", username)
        logger.info("Saved sender email to .env")
    return username

def ensure_smtp_password(logger):
    password = os.getenv("SMTP_APP_PASSWORD")
    if password:
        return password

    password = load_env_password()
    if password:
        return password

    logger.info("SMTP app password not found.")
    print("Please paste your SMTP app password.")
    password = getpass.getpass("SMTP app password (hidden): ").strip()
    if not password:
        raise RuntimeError("SMTP app password is required to send emails.")

    save_choice = input("Save password to .env for next time? (y/n): ").strip().lower()
    if save_choice == "y":
        save_env_password(password)
        logger.info("Saved SMTP app password to .env")
    return password

def validate_config(cfg, logger):
    required = ["template_docx", "csv_path", "output_dir", "smtp", "csv_columns"]
    missing = [k for k in required if k not in cfg]
    if missing:
        raise ValueError(f"Missing required config keys: {', '.join(missing)}")

    smtp_required = ["host", "port"]
    smtp_missing = [k for k in smtp_required if k not in cfg["smtp"]]
    if smtp_missing:
        raise ValueError(f"Missing smtp keys: {', '.join(smtp_missing)}")

    if "to_email" not in cfg["csv_columns"]:
        raise ValueError("csv_columns must include to_email mapping.")

    for path_key in ["template_docx", "csv_path"]:
        if not Path(cfg[path_key]).exists():
            raise FileNotFoundError(f"Missing file: {cfg[path_key]}")

    logger.info("Config validated.")

def main():
    logger, log_path = setup_logging()
    logger.info("Starting automation run.")

    cfg = json.loads(Path("config.json").read_text(encoding="utf-8"))
    validate_config(cfg, logger)
    validate_placeholders(cfg, logger)

    subject_tpl = load_text("templates/email_subject.txt")
    body_tpl = load_text("templates/email_body.txt")

    with open(cfg["csv_path"], encoding="utf-8") as f:
        rows = list(csv.DictReader(f))

    out_dir = Path(cfg["output_dir"])
    out_dir.mkdir(exist_ok=True)

    soffice_path = cfg.get("libreoffice_path", "soffice")
    password = ensure_smtp_password(logger)
    smtp_username = ensure_smtp_username(logger, cfg)

    success = 0
    failed = 0
    results = []

    for row in rows:
        try:
            doc = Document(cfg["template_docx"])
            mapping = {
                k: row.get(v, "")
                for k, v in cfg["csv_columns"].items()
                if k != "to_email"
            }
            replace_docx(doc, mapping)

            name_col = cfg["csv_columns"].get("Name", "Name")
            out_name = (row.get(name_col) or "letter").replace(" ", "_")
            out_docx = out_dir / f"{out_name}.docx"
            doc.save(out_docx)
            pdf_path = convert_pdf(out_docx, out_dir, soffice_path)

            subject = replace_text(subject_tpl, mapping)
            body = replace_text(body_tpl, mapping)

            msg = EmailMessage()
            from_name = os.getenv("SMTP_FROM_NAME") or load_env_value("SMTP_FROM_NAME") or cfg["smtp"].get("from_name")
            from_addr = smtp_username
            msg["From"] = f"{from_name} <{from_addr}>" if from_name else from_addr
            msg["To"] = row.get(cfg["csv_columns"]["to_email"])
            msg["Subject"] = subject
            msg.set_content(body)
            msg.add_attachment(
                pdf_path.read_bytes(),
                maintype="application",
                subtype="pdf",
                filename=pdf_path.name
            )

            send_email(
                cfg["smtp"]["host"],
                cfg["smtp"]["port"],
                smtp_username,
                password,
                msg
            )
            success += 1
            logger.info("SUCCESS: Sent to %s", msg["To"])
            results.append({
                "email": msg["To"],
                "status": "SUCCESS",
                "docx": str(out_docx),
                "pdf": str(pdf_path),
                "error": ""
            })
        except Exception as e:
            failed += 1
            logger.exception("FAILED for %s: %s", row.get(cfg["csv_columns"]["to_email"]), str(e))
            results.append({
                "email": row.get(cfg["csv_columns"]["to_email"]),
                "status": "FAILED",
                "docx": "",
                "pdf": "",
                "error": str(e)
            })

    logger.info("Completed | Success=%s | Failed=%s", success, failed)
    report_path = log_path.with_name(f"report_{log_path.stem}.csv")
    with report_path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=["email", "status", "docx", "pdf", "error"]
        )
        writer.writeheader()
        writer.writerows(results)
    logger.info("Report saved to %s", report_path)
    print(f"Done. Log saved to {log_path}")

if __name__ == "__main__":
    main()
