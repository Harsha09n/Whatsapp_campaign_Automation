"""Open up to ten WhatsApp drafts, one at a time, for manual sending."""

import argparse
import csv
import re
from datetime import date, datetime, timedelta
from pathlib import Path
from tempfile import NamedTemporaryFile
import sqlite3
import time
from urllib.parse import urlencode

from openpyxl import load_workbook
from playwright.sync_api import Error, sync_playwright

PROJECT = Path(__file__).resolve().parent
STATE = PROJECT / ".whatsapp_state"
DEFAULT_EXCEL = Path("students.xlsx")   # pass your real file with --file
DAILY_LIMIT = 30
BATCH_LIMIT = 10
SEND_DELAY = 6

MESSAGE = """Dear {name},

We are pleased to inform you that your profile has been shortlisted for a 1-month remote internship opportunity at Exposys Data Labs based on our academic criteria.

Upon completing the initial 1-month period, your performance will be evaluated, and top-performing candidates will advance to the next interview round for extended roles.

Program Highlights:
- Hands-on Project Access & Technical Support
- Resume Building Guidance
- Verified Internship E-Certificate
- Flexible Work-From-Home Schedule

To confirm your slot, a one-time registration fee of ₹1,000 applies.

Apply Online: https://exposysdata.in/registration.php
Application Deadline: {deadline}

If you have any questions regarding the program or registration process, feel free to reply here or call us directly.

Warm regards,
Team Exposys Data Labs
Website: www.exposysdata.com | www.exposysdata.in
Contact: +91 77952 07065 / +91 78920 53145"""

OUTGOING = """() => [...document.querySelectorAll('.message-out')].map(
    bubble => bubble.closest('[data-id]')?.getAttribute('data-id')
        || bubble.querySelector('[data-id]')?.getAttribute('data-id')
).filter(Boolean)"""

WAIT_FOR_SEND = r"""({previous, message}) => {
    const normalize = text => text.replace(/\s+/g, ' ').trim();
    return [...document.querySelectorAll('.message-out')].some(bubble => {
        const id = bubble.closest('[data-id]')?.getAttribute('data-id')
            || bubble.querySelector('[data-id]')?.getAttribute('data-id');
        if (!id || previous.includes(id)) return false;
        return [...bubble.querySelectorAll('.selectable-text')].some(
            content => normalize(content.innerText) === normalize(message)
        );
    });
}"""


def normalize_phone(raw):
    """Return a WhatsApp phone number as digits, with no leading '+'."""
    if not isinstance(raw, str):
        raw = str(raw)

    value = raw.strip()
    if not value:
        raise ValueError("Phone number cannot be empty.")

    # Permit only digits and common phone-number separators.
    if not re.fullmatch(r"\+?[0-9\s().-]+", value):
        raise ValueError("Use digits, an optional leading '+', and phone-number separators only.")

    digits = re.sub(r"\D", "", value)

    # Indian mobile number without country code.
    if re.fullmatch(r"[6-9]\d{9}", digits):
        return "91" + digits

    # Indian mobile number with country code, with or without '+'.
    if re.fullmatch(r"91[6-9]\d{9}", digits):
        return digits

    # International number: '+' is required to distinguish it from a local number.
    if value.startswith("+") and re.fullmatch(r"[1-9]\d{7,14}", digits):
        return digits

    raise ValueError(
        "Enter a 10-digit Indian mobile number, an Indian number with country code 91, "
        "or an international number starting with '+'."
    )


def read_contacts(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = workbook.worksheets[0].values
        headers = [str(value).strip().lower() for value in next(rows, ())]
        name_index = next(
            (headers.index(label) for label in ("name", "student name", "full name")
             if label in headers),
            None,
        )
        phone_index = next(
            (headers.index(label) for label in
             ("phone number", "phone", "contact_number", "contact number", "mobile number")
             if label in headers),
            None,
        )
        if name_index is None or phone_index is None:
            raise ValueError("The first worksheet needs Name and Phone Number columns.")
        contacts = {}
        for row_number, row in enumerate(rows, 2):
            name = str(row[name_index] or "").strip()
            phone = row[phone_index]
            if not name and phone is None:
                continue
            try:
                if not name:
                    raise ValueError("Student name is required.")
                normalized = normalize_phone(str(phone or ""))
            except ValueError as exc:
                print(f"Skipping Excel row {row_number}. {exc}")
                continue
            contacts.setdefault(normalized, name)
        return contacts
    finally:
        workbook.close()


def initialize_report(db):
    with db:
        db.execute(
            "CREATE TABLE IF NOT EXISTS outreach "
            "(phone TEXT PRIMARY KEY, day TEXT NOT NULL, status TEXT NOT NULL)"
        )
        columns = {column[1] for column in db.execute("PRAGMA table_info(outreach)")}
        if "name" not in columns:
            db.execute("ALTER TABLE outreach ADD COLUMN name TEXT")
        if "sent_at" not in columns:
            db.execute("ALTER TABLE outreach ADD COLUMN sent_at TEXT")


def export_report(db):
    report = PROJECT / "Student_Outreach_Report.csv"
    temporary_path = None
    try:
        with NamedTemporaryFile(
            mode="w", encoding="utf-8-sig", newline="", dir=PROJECT, delete=False
        ) as temporary:
            temporary_path = Path(temporary.name)
            writer = csv.writer(temporary)
            writer.writerow(["Student Name", "Phone Number", "Outreach Date", "Status", "Sent At"])
            rows = db.execute(
                "SELECT name, phone, day, status, sent_at FROM outreach ORDER BY day, rowid"
            )
            for name, phone, day, status, sent_at in rows:
                # Escape names that Excel could interpret as formulas.
                if name and name.lstrip().startswith(("=", "+", "-", "@")):
                    name = "'" + name
                writer.writerow([name, phone, day, status, sent_at])
        temporary_path.replace(report)
    except OSError as exc:
        print(f"Report could not be refreshed: {exc}. Use --report to retry.")
    finally:
        if temporary_path is not None:
            temporary_path.unlink(missing_ok=True)


def reserve(db, phone, day, name):
    with db:
        db.execute("BEGIN IMMEDIATE")
        if db.execute("SELECT 1 FROM outreach WHERE phone = ?", (phone,)).fetchone():
            return "skip"
        count = db.execute(
            "SELECT COUNT(*) FROM outreach WHERE day = ?", (day,)
        ).fetchone()[0]
        if count >= DAILY_LIMIT:
            return "limit"
        db.execute(
            "INSERT INTO outreach (phone, day, status, name) VALUES (?, ?, 'pending', ?)",
            (phone, day, name),
        )
    return "ready"


def send_manually(page, phone, message):
    query = urlencode({"phone": phone, "text": message})
    page.goto(f"https://web.whatsapp.com/send?{query}", wait_until="domcontentloaded")
    composer = page.locator('footer [contenteditable="true"]').last
    composer.wait_for(state="visible", timeout=90_000)
    previous = page.evaluate(OUTGOING)
    print("Review the draft and click Send in WhatsApp.", flush=True)
    page.wait_for_function(
        WAIT_FOR_SEND, arg={"previous": previous, "message": message}, timeout=180_000
    )


def run(path, setup):
    contacts = {} if setup else read_contacts(path)
    if not setup and not contacts:
        print("No valid contacts found.")
        return
    STATE.mkdir(exist_ok=True)
    with sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            str(STATE / "browser"), headless=False
        )
        try:
            page = context.pages[0] if context.pages else context.new_page()
            if setup:
                page.goto("https://web.whatsapp.com", wait_until="domcontentloaded")
                input("Sign in to WhatsApp Web, wait for your chats, then press Enter here. ")
                return
            with sqlite3.connect(STATE / "outreach.db") as db:
                initialize_report(db)
                export_report(db)
                sent = 0
                for phone, name in contacts.items():
                    if sent >= BATCH_LIMIT:
                        break
                    today = date.today()
                    result = reserve(db, phone, today.isoformat(), name)
                    if result == "skip":
                        continue
                    if result == "limit":
                        print("The daily limit of 30 has been reached.")
                        break
                    export_report(db)
                    message = MESSAGE.format(
                        name=name, deadline=f"{today + timedelta(days=1):%d.%m.%Y}"
                    )
                    suffix = phone[-4:]
                    print(f"Draft {sent + 1}/{BATCH_LIMIT} for {name} (ending {suffix}).")
                    try:
                        send_manually(page, phone, message)
                    except Error:
                        print("Send could not be verified. The batch stopped.")
                        print(f"The number ending {suffix} is held to prevent a duplicate.")
                        break
                    with db:
                        db.execute(
                            "UPDATE outreach SET status = 'sent', sent_at = ? WHERE phone = ?",
                            (datetime.now().astimezone().isoformat(timespec="seconds"), phone),
                        )
                    export_report(db)
                    sent += 1
                    print(f"Detected {sent} manual send(s) this run.")
                    if sent < BATCH_LIMIT:
                        time.sleep(SEND_DELAY)
                print(f"Manual sends detected this run: {sent}")
        finally:
            context.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--file", type=Path, default=DEFAULT_EXCEL)
    parser.add_argument("--setup", action="store_true", help="Sign in to WhatsApp Web once.")
    parser.add_argument("--report", action="store_true", help="Regenerate the CSV report.")
    args = parser.parse_args()
    try:
        if args.report:
            STATE.mkdir(exist_ok=True)
            with sqlite3.connect(STATE / "outreach.db") as db:
                initialize_report(db)
                export_report(db)
        else:
            run(args.file, args.setup)
    except KeyboardInterrupt:
        print("\nStopped. Any open draft remains held in the local log.")
    except (OSError, ValueError, Error) as exc:
        parser.exit(1, f"{exc}\n")


if __name__ == "__main__":
    main()
