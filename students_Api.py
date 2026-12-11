"""Open up to ten WhatsApp drafts, one at a time, for manual sending."""

import argparse
import csv
import re
from contextlib import closing
from datetime import date, datetime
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

FEE = "₹999"            # confirm this matches the real fee
DEADLINE = "09.12.2026"  # set the real deadline

MESSAGE = """Dear {name},

Exposys Data Labs is offering a 1-month remote internship program, and we would like to invite you to apply.

After the initial 1-month period, your performance will be evaluated, and top-performing candidates may be considered for the next interview round for extended roles.

Program Highlights:
- Hands-on Project Access & Technical Support
- Resume Building Guidance
- Verified Internship E-Certificate
- Flexible Work-From-Home Schedule

A one-time registration fee of {fee} applies.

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

NAME_LABELS = {
    "name", "student name", "students name", "full name", "candidate name",
}
PHONE_LABELS = {
    "phone number", "phone", "phone no", "contact number", "contact no",
    "contact", "mobile number", "mobile", "mobile no", "whatsapp number",
    "whatsapp no", "whatsapp",
}


def normalize_phone(raw):
    """Return a WhatsApp phone number as digits, with no leading '+'."""
    if raw is None:
        raise ValueError("Phone number cannot be empty.")
    # Excel stores numbers as floats (9876543210.0); convert before str().
    if isinstance(raw, float) and raw.is_integer():
        raw = int(raw)
    value = str(raw).strip()
    if not value:
        raise ValueError("Phone number cannot be empty.")

    if not re.fullmatch(r"\+?[0-9\s().-]+", value):
        raise ValueError("Use digits, an optional leading '+', and phone-number separators only.")

    digits = re.sub(r"\D", "", value)

    if re.fullmatch(r"[6-9]\d{9}", digits):          # 10-digit Indian mobile
        return "91" + digits
    if re.fullmatch(r"0[6-9]\d{9}", digits):         # with trunk prefix 0
        return "91" + digits[1:]
    if re.fullmatch(r"91[6-9]\d{9}", digits):        # with country code
        return digits
    if value.startswith("+") and re.fullmatch(r"[1-9]\d{7,14}", digits):
        return digits

    raise ValueError(
        "Enter a 10-digit Indian mobile number, an Indian number with country code 91, "
        "or an international number starting with '+'."
    )


def clean_header(value):
    text = str(value or "").replace("\u00a0", " ").lower()
    text = re.sub(r"[_\-.]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def find_columns(row):
    headers = [clean_header(v) for v in row]
    name_index = next((i for i, h in enumerate(headers) if h in NAME_LABELS), None)
    phone_index = next((i for i, h in enumerate(headers) if h in PHONE_LABELS), None)
    # Looser fallback: header merely contains the keyword.
    if name_index is None:
        name_index = next((i for i, h in enumerate(headers) if "name" in h), None)
    if phone_index is None:
        phone_index = next(
            (i for i, h in enumerate(headers)
             if any(k in h for k in ("phone", "mobile", "whatsapp", "contact"))),
            None,
        )
    return name_index, phone_index


def read_contacts(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        seen = []
        for sheet in workbook.worksheets:
            rows = list(sheet.values)
            for header_row, row in enumerate(rows[:10]):
                name_index, phone_index = find_columns(row)
                if name_index is None or phone_index is None:
                    if any(v is not None for v in row):
                        seen.append(f"{sheet.title!r} row {header_row + 1}: "
                                    f"{[v for v in row if v is not None]}")
                    continue

                def cell(r, i):
                    return r[i] if i < len(r) else None

                contacts = {}
                for row_number, data in enumerate(rows[header_row + 1:], header_row + 2):
                    name = str(cell(data, name_index) or "").strip()
                    phone = cell(data, phone_index)
                    if not name and phone is None:
                        continue
                    try:
                        if not name:
                            raise ValueError("Student name is required.")
                        normalized = normalize_phone(phone)
                    except ValueError as exc:
                        print(f"Skipping Excel row {row_number}. {exc}")
                        continue
                    contacts.setdefault(normalized, name)
                print(f"Using sheet {sheet.title!r}, header on row {header_row + 1}.")
                return contacts

        raise ValueError(
            "Could not find Name and Phone Number columns. Headers I saw:\n  "
            + "\n  ".join(seen[:10] or ["(no non-empty rows found)"])
        )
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
            with closing(sqlite3.connect(STATE / "outreach.db")) as db:
                initialize_report(db)
                export_report(db)
                sent = 0
                for phone, name in contacts.items():
                    if sent >= BATCH_LIMIT:
                        break
                    result = reserve(db, phone, date.today().isoformat(), name)
                    if result == "skip":
                        continue
                    if result == "limit":
                        print(f"The daily limit of {DAILY_LIMIT} has been reached.")
                        break
                    export_report(db)
                    message = MESSAGE.format(name=name, fee=FEE, deadline=DEADLINE)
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
            with closing(sqlite3.connect(STATE / "outreach.db")) as db:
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
