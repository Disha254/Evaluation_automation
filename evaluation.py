# ─────────────────────────────────────────────────────────────
# IMPORTS
# ─────────────────────────────────────────────────────────────
import os
import smtplib
import logging
import pandas as pd
import imaplib
import time
import email.utils

from docx import Document
from email.message import EmailMessage


# ─────────────────────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────────────────────
EXCEL_PATH    = "student data"
TEMPLATE_PATH = "evaluation_template.docx"
OUTPUT_FOLDER = "evaluation_output"
LOG_FILE      = "evaluation.log"

SENDER_EMAIL = ""
PASSWORD     = ""

SMTP_HOST = "smtp.hostinger.com"
SMTP_PORT = 465

IMAP_HOST = "imap.hostinger.com"

EMAIL_SUBJECT = "Review-2 Evaluation Sheet"

EMAIL_BODY = (
"Dear Student,\n\n"
)

DRY_RUN = False


# ─────────────────────────────────────────────────────────────
# COLUMN SETTINGS  ← fixed to match your Excel
# ─────────────────────────────────────────────────────────────
COL_STUDENT_NAME = 0   # Column A
COL_EMAIL        = 1   # Column B
MARKS_COLS       = [2, 3, 4, 5]   # Columns C, D, E, F
COL_TOTAL        = 6   # Column G

PLACEHOLDER_NAME       = "{{StudentName}}"
MARKS_PLACEHOLDERS     = ["{{Marks1}}", "{{Marks2}}", "{{Marks3}}", "{{Marks4}}"]
PLACEHOLDER_TOTAL      = "{{Total}}"


# ─────────────────────────────────────────────────────────────
# LOGGING
# ─────────────────────────────────────────────────────────────
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────
# SAVE TO SENT (HOSTINGER) — FIXED
# ─────────────────────────────────────────────────────────────
def save_to_sent_folder(msg):
    try:
        imap = imaplib.IMAP4_SSL(IMAP_HOST)
        imap.login(SENDER_EMAIL, PASSWORD)

        # Auto-detect correct Sent folder name
        status, folder_list = imap.list()
        sent_folder = None

        for f in folder_list:
            decoded = f.decode()
            if "sent" in decoded.lower():
                parts = decoded.split('"')
                if len(parts) >= 2:
                    folder_name = parts[-2] if parts[-1].strip() == "" else parts[-1].strip()
                else:
                    folder_name = decoded.split()[-1]
                sent_folder = folder_name.strip()
                log.info(f"Detected Sent folder → '{sent_folder}'")
                break

        if not sent_folder:
            sent_folder = "INBOX.Sent"
            log.warning(f"Could not detect Sent folder, using fallback → '{sent_folder}'")

        imap.append(
            sent_folder,
            "\\Seen",
            imaplib.Time2Internaldate(time.time()),
            msg.as_bytes()
        )

        log.info(f"✔ Saved to Sent folder → '{sent_folder}'")
        imap.logout()

    except Exception as e:
        log.warning(f"Sent folder save failed: {e}")


# ─────────────────────────────────────────────────────────────
# WORD PLACEHOLDER REPLACEMENT
# ─────────────────────────────────────────────────────────────
def replace_all(doc, replacements):
    for p in doc.paragraphs:
        for k, v in replacements.items():
            if k in p.text:
                p.text = p.text.replace(k, str(v))

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for k, v in replacements.items():
                        if k in p.text:
                            p.text = p.text.replace(k, str(v))


# ─────────────────────────────────────────────────────────────
# DOCX → PDF
# ─────────────────────────────────────────────────────────────
def convert_to_pdf(docx_path, pdf_path):
    try:
        import win32com.client
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(docx_path)
        doc.SaveAs(pdf_path, FileFormat=17)
        doc.Close()
        word.Quit()
        return True
    except Exception as e:
        log.error(f"PDF conversion failed: {e}")
        return False


# ─────────────────────────────────────────────────────────────
# SEND EMAIL
# ─────────────────────────────────────────────────────────────
def send_email(to_email, name, pdf_path):
    msg = EmailMessage()

    msg["From"]       = SENDER_EMAIL
    msg["To"]         = to_email
    msg["Subject"]    = EMAIL_SUBJECT
    msg["Date"]       = email.utils.formatdate(localtime=True)
    msg["Message-ID"] = email.utils.make_msgid()
    

    msg.set_content(EMAIL_BODY)

    with open(pdf_path, "rb") as f:
        msg.add_attachment(
            f.read(),
            maintype="application",
            subtype="pdf",
            filename=os.path.basename(pdf_path)
        )

    if DRY_RUN:
        log.info(f"[DRY RUN] Not sent → {to_email}")
        return

    with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT) as smtp:
        smtp.login(SENDER_EMAIL, PASSWORD)
        smtp.send_message(msg)

    save_to_sent_folder(msg)


# ─────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────
def main():
    print("=" * 62)
    print("   STUDENT EVALUATION SHEET AUTOMATION")
    print(f"   Sender : {SENDER_EMAIL}")
    print("   MODE   : DRY RUN" if DRY_RUN else "   MODE   : LIVE (REAL EMAILS)")
    print("=" * 62)

    try:
        # header=None → no header row, skiprows=0 → read from row 1
        df = pd.read_excel(EXCEL_PATH, header=None, skiprows=0)
    except Exception as e:
        print("\n❌ ERROR reading Excel:", e)
        return

    total = len(df)
    print(f"\n📄 Total Rows Found: {total}")

    success = 0
    fail    = 0
    skipped = 0

    for i, row in df.iterrows():
        row_num = i + 1

        # ── safely read name ──
        try:
            name = str(row.iloc[COL_STUDENT_NAME]).strip()
        except Exception:
            name = ""

        # ── safely read email ──
        try:
            email_id = str(row.iloc[COL_EMAIL]).strip()
        except Exception:
            email_id = ""

        print(f"\n[{row_num}/{total}] → {name}")

        # Skip blank names
        if name.lower() in ("nan", "", "none"):
            print("  ⚠ Skipped: No Name")
            skipped += 1
            continue

        # Skip discontinued or invalid emails
        if (email_id.lower() in ("nan", "", "none")
                or "discontinued" in email_id.lower()
                or "@" not in email_id):
            print(f"  ⚠ Skipped: Invalid/Discontinued Email → '{email_id}'")
            skipped += 1
            continue

        # Skip discontinued students (name contains "Discontinued")
        if "discontinued" in name.lower():
            print(f"  ⚠ Skipped: Discontinued Student → '{name}'")
            skipped += 1
            continue

        try:
            rep = {PLACEHOLDER_NAME: name}

            for p, c in zip(MARKS_PLACEHOLDERS, MARKS_COLS):
                try:
                    val = row.iloc[c]
                    rep[p] = "" if pd.isna(val) else int(val)
                except Exception:
                    rep[p] = ""

            try:
                rep[PLACEHOLDER_TOTAL] = int(row.iloc[COL_TOTAL])
            except Exception:
                rep[PLACEHOLDER_TOTAL] = ""

            safe = "".join(
                c for c in name if c.isalnum() or c in " _-"
            ).replace(" ", "_")

            docx_out = os.path.join(OUTPUT_FOLDER, f"{safe}.docx")
            pdf_out  = os.path.join(OUTPUT_FOLDER, f"{safe}.pdf")

            doc = Document(TEMPLATE_PATH)
            replace_all(doc, rep)
            doc.save(docx_out)
            print("  📄 DOCX Created")

            if not convert_to_pdf(docx_out, pdf_out):
                print("  ✖ PDF Conversion Failed")
                fail += 1
                continue

            print("  📑 PDF Created")

            send_email(email_id, name, pdf_out)
            print(f"  ✔ Email Sent → {email_id}")
            success += 1

        except Exception as e:
            print(f"  ✖ Failed: {e}")
            log.error(f"Row {row_num} ({name}): {e}")
            fail += 1

    print("\n" + "=" * 62)
    print("   ✅ PROCESS COMPLETED")
    print("=" * 62)
    print(f"   ✔ Successfully Sent : {success}")
    print(f"   ⚠ Skipped          : {skipped}")
    print(f"   ✖ Failed           : {fail}")
    print(f"   📁 Output Folder   : {OUTPUT_FOLDER}")
    print(f"   📋 Log File        : {LOG_FILE}")
    print("=" * 62)


# ─────────────────────────────────────────────────────────────
# RUN
# ─────────────────────────────────────────────────────────────
if __name__ == "__main__":
    main()