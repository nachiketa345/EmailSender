from datetime import datetime
import os
import logging
import smtplib
import sys
import json
import time
import traceback
import schedule
import argparse
from dotenv import load_dotenv
from email.message import EmailMessage

#loading environment variables from .env file

load_dotenv()

SMTP_HOST= os .getenv("SMTP_HOST","smtp.office365.com")
SMTP_PORT= os .getenv("SMTP_PORT","587")
EMAIL_FROM=os.getenv("EMAIL_FROM")
EMAIL_PASSWORD=os.getenv("EMAIL_PASSWORD")
RECIPIENTS=[r.strip() for r in os.getenv("RECIPIENTS","").split(",") if r.strip()]
CC=[r.strip() for r in os.getenv("CC","").split(",") if r.strip()]
REPORT_PATHS_RAW = os.getenv("REPORT_PATHS", "").strip()
REPORT_PATHS=[p.strip() for p in REPORT_PATHS_RAW.split(",") if p.strip()]
SEND_DAY=os.getenv("SEND_DAY","sunday").strip()
SEND_TIME=os.getenv("SEND_TIME","12:00").strip()
LOG_PATH=os.getenv("LOG_PATH") or "weekly_report.log"
SEND_ONLY_IF_MODIFIED=os.getenv("SEND_ONLY_IF_MODIFIED","false").lower() in ("1","true","yes")
STATE_PATH = os.getenv("STATE_PATH", "send_state.json")


#logging configuration

file_handler = logging.FileHandler(LOG_PATH)
stream_handler = logging.StreamHandler(sys.stdout)
formatter = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
file_handler.setFormatter(formatter)
stream_handler.setFormatter(formatter)

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s", handlers=[file_handler, stream_handler])

# MIME: Multipurpose Internet Mail Extensions
# MIME types are used to indicate the nature and format of a file, allowing software to interpret and display it correctly.

#Utility function to guess MIME type based on file extension

def guess_mime_for_extension(path):
    ext= os.path.splitext(path)[1].lower()

    if ext in (".xlsx",):
        return ("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if ext in (".xls",):
        return ("application", "vnd.ms-excel")
    if ext in (".pptx",):
        return ("application", "vnd.openxmlformats-officedocument.presentationml.presentation")
    if ext in (".ppt",):
        return ("application", "vnd.ms-powerpoint")
    if ext in (".pdf",):
        return ("application", "pdf")
    if ext in (".txt",):
        return ("text", "plain")
    # fallback
    return ("application", "octet-stream")



# State helpers: remember last-modified times of sent files to 
# avoid resending unchanged reports


def load_state(path):
    try:
        with open(path,'r') as f:
            return json.load(f)
    except FileNotFoundError:
        return {}
    except Exception as e:
        logging.warning(f"Failed to load state from {path}: {e}")
        return {}

def save_state(path,state):
    try:
        with open(path,'w') as f:
            return json.dump(state,f)
    except Exception as e:
        logging.error(f"Failed to save state to {path}: {e}")

"""Return True if any file's mtime changed compared to saved state (or if no state exists)."""
    

def attachments_changed(attachment_paths, state_path):
    """Return True if any file's mtime changed compared to saved state (or if no state exists)."""
    state = load_state(state_path)
    changed = False
    current = {}
    for p in attachment_paths:
        try:
            mtime = os.path.getmtime(p)
        except FileNotFoundError:
            logging.error("Attachment not found while checking changes: %s", p)
            raise
        current[p] = mtime
        # compare with state (float -> string)
        prev = state.get(p)
        if prev is None or float(prev) != float(mtime):
            changed = True
    return changed, current



def compose_email(subject,attachments,body_text,body_html):
    msg=EmailMessage()
    msg['From']= EMAIL_FROM
    msg['To']=",".join(RECIPIENTS)
    if CC:
        msg['Cc']=",".join(CC)
    msg['Subject']=subject
    msg.set_content(body_text)
    msg.add_alternative(body_html, subtype="html")

    for path in attachments:
        try:
            with open(path, "rb") as f:
                data = f.read()
            maintype, subtype = guess_mime_for_extension(path)
            filename = os.path.basename(path)
            msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=filename)
            logging.info("Attached: %s", path)
        except Exception as e:
            logging.error("Failed to attach %s: %s", path, e)
            raise
    return msg

# Send Email

def send_email(msg):
    recipients_all = RECIPIENTS + CC
    logging.info("Connecting to SMTP %s:%s", SMTP_HOST, SMTP_PORT)
    try:
        if SMTP_PORT == 465:
            with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT) as server:
                server.login(EMAIL_FROM, EMAIL_PASSWORD)
                server.send_message(msg, from_addr=EMAIL_FROM, to_addrs=recipients_all)
        else:
            with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                server.login(EMAIL_FROM, EMAIL_PASSWORD)
                server.send_message(msg, from_addr=EMAIL_FROM, to_addrs=recipients_all)
        logging.info("Email sent to: %s", recipients_all)
    except Exception as e:
        logging.error("Failed to send email: %s", e)
        logging.error(traceback.format_exc())
        raise

# -----------------------
# Main job
# -----------------------
def job_send_report(attachments=None):
    try:
        attachment_paths = attachments if attachments is not None else REPORT_PATHS
        if not attachment_paths:
            logging.error("No attachment paths provided.")
            return

        # Validate files
        for p in attachment_paths:
            if not os.path.isfile(p):
                logging.error("Attachment not found: %s", p)
                raise FileNotFoundError(p)

        # Optionally check if changed
        if SEND_ONLY_IF_MODIFIED:
            changed, current_state = attachments_changed(attachment_paths, STATE_PATH)
            if not changed:
                logging.info("No attachments changed since last send. Skipping email send.")
                return
        else:
            current_state = None

        subject = f"Weekly Status & Presentation - {datetime.now().strftime('%Y-%m-%d')}"
        body_text = ("Hello,\n\nPlease find attached the weekly presentation and supporting report.\n\nRegards,\nYour Name / Team")
        body_html = f"""
        <html>
          <body>
            <p>Hello,</p>
            <p>Please find attached the <strong>weekly presentation</strong> and supporting report for <em>{datetime.now().strftime('%Y-%m-%d')}</em>.</p>
            <p>Regards,<br/>Your Name / Team</p>
          </body>
        </html>
        """
        msg = compose_email(subject,attachment_paths,body_text,body_html)
        send_email(msg)

        # If send successful and we tracked state, save new mtimes
        if SEND_ONLY_IF_MODIFIED and current_state is not None:
            # Convert mtimes to serializable form
            serial = {p: float(current_state[p]) for p in current_state}
            save_state(STATE_PATH, serial)
            logging.info("Saved updated state to %s", STATE_PATH)

    except Exception as e:
        logging.exception("Error in job_send_report: %s", e)

# -----------------------
# Scheduler / CLI
# -----------------------
def start_scheduler(send_day, send_time):
    day = send_day.lower()
    time_str = send_time.strip()
    logging.info("Scheduler configured: weekly on %s at %s", send_day, time_str)

    days_map = {
        #"monday": schedule.every().monday,
        #"tuesday": schedule.every().tuesday,
        #"wednesday": schedule.every().wednesday,
        #"thursday": schedule.every().thursday,
        #"friday": schedule.every().friday,
        #"saturday": schedule.every().saturday,
        #"sunday": schedule.every().sunday,
    }
    if day not in days_map:
        logging.error("Invalid SEND_DAY: %s. Defaulting to Monday.", send_day)
        schedule.every().monday.at(time_str).do(job_send_report)
    else:
        days_map[day].at(time_str).do(job_send_report)

    try:
        while True:
            schedule.run_pending()
            time.sleep(30)
    except KeyboardInterrupt:
        logging.info("Scheduler stopped by user.")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Weekly attachments sender")
    parser.add_argument("--send-now", action="store_true", help="Send immediately and exit")
    parser.add_argument("--attachments", nargs="*", help="Override attachments (space-separated paths)")
    args = parser.parse_args()

    # If attachments passed via CLI, use them, else fall back to env
    if args.attachments:
        REPORT_PATHS = args.attachments

    if args.send_now:
        logging.info("Immediate send requested.")
        job_send_report(attachments=REPORT_PATHS)
        logging.info("Immediate send complete.")
        sys.exit(0)
    else:
        start_scheduler(SEND_DAY, SEND_TIME)
