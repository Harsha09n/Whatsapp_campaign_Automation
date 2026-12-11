"""Open WhatsApp drafts one at a time for manual sending, with console confirmation."""

import argparse
import csv
import ctypes
import msvcrt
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

WAIT_FOR_SEND = r"""({previous, marker}) => {
    const normalize = text => text.replace(/\s+/g, ' ').trim();
    return [...document.querySelectorAll('.message-out')].some(bubble => {
        const id = bubble.closest('[data-id]')?.getAttribute('data-id')
            || bubble.querySelector('[data-id]')?.getAttribute('data-id');
        if (!id || previous.includes(id)) return false;
        return normalize(bubble.innerText).includes(marker);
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


def resolve_pending(db, action):
    """Settle rows left 'pending' after an unverified send.

    action='sent'   -> mark them sent (you sent them manually)
    action='unsent' -> delete them so they can be retried
    """
    with db:
        if action == "sent":
            cursor = db.execute(
                "UPDATE outreach SET status = 'sent', sent_at = ? WHERE status = 'pending'",
                (datetime.now().astimezone().isoformat(timespec="seconds"),),
            )
        elif action == "unsent":
            cursor = db.execute("DELETE FROM outreach WHERE status = 'pending'")
        else:
            raise ValueError("action must be 'sent' or 'unsent'.")
    return cursor.rowcount


def focus_console():
    """Best effort: bring the console window to the front and beep."""
    print("\a", end="", flush=True)
    try:
        hwnd = ctypes.windll.kernel32.GetConsoleWindow()
        if hwnd:
            ctypes.windll.user32.ShowWindow(hwnd, 9)  # SW_RESTORE
            ctypes.windll.user32.SetForegroundWindow(hwnd)
    except Exception:
        pass


def flush_keys():
    while msvcrt.kbhit():
        msvcrt.getwch()


def open_draft(page, phone, message):
    query = urlencode({"phone": phone, "text": message})
    page.goto(f"https://web.whatsapp.com/send?{query}", wait_until="domcontentloaded")
    composer = page.locator('footer [contenteditable="true"]').last
    composer.wait_for(state="visible", timeout=90_000)
    page.wait_for_timeout(2000)  # let the chat history finish loading
    return page.evaluate(OUTGOING)


def wait_for_send(page, previous, name, timeout=180):
    """Return when a new message to this person appears, or when you press a
    key in the console, or after the timeout. Never decides 'sent' by itself."""
    marker = " ".join(f"Dear {name},".split())
    flush_keys()
    for _ in range(timeout):
        try:
            if page.evaluate(WAIT_FOR_SEND, {"previous": previous, "marker": marker}):
                print("Send detected.")
                break
        except Error:
            pass
        if msvcrt.kbhit():
            flush_keys()
            break
        page.wait_for_timeout(1000)
    focus_console()


def confirm_sent(name):
    while True:
        answer = input(f"Did you send the message to {name}? [y = yes, n = no, q = quit]: ")
        answer = answer.strip().lower()
        if answer in ("y", "n", "q"):
            return answer
        print("Please type y, n or q.")


def run(path, setup, batch):
    contacts = {} if setup else read_contacts(path)
    if not setup and not contacts:
        print("No valid contacts found.")
        return
    STATE.mkdir(exist_ok=True)
    with sync_playwright() as playwright:
        context = playwright.chromium.launch_persistent_context(
            str(STATE / "browser"), channel="msedge", headless=False, viewport=None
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
                    if sent >= batch:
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
                    print(f"\nDraft {sent + 1}/{batch} for {name} (ending {suffix}).")

                    try:
                        previous = open_draft(page, phone, message)
                    except Error:
                        print("The chat did not load. Skipping this number.")
                        with db:
                            db.execute("DELETE FROM outreach WHERE phone = ?", (phone,))
                        export_report(db)
                        continue

                    print("Click Send in WhatsApp. I will bring you back here when it is sent.")
                    wait_for_send(page, previous, name)
                    answer = confirm_sent(name)

                    if answer == "y":
                        with db:
                            db.execute(
                                "UPDATE outreach SET status = 'sent', sent_at = ? WHERE phone = ?",
                                (datetime.now().astimezone().isoformat(timespec="seconds"), phone),
                            )
                        export_report(db)
                        sent += 1
                        print(f"Recorded {sent}/{batch}.")
                        if sent < batch:
                            time.sleep(SEND_DELAY)
                    else:
                        with db:
                            db.execute("DELETE FROM outreach WHERE phone = ?", (phone,))
                        export_report(db)
                        if answer == "q":
                            print("Stopped. Unsent numbers are free to retry.")
                            break
                        print("Not sent. It will be offered again on the next run.")
                print(f"\nSends recorded this run: {sent}")
        finally:
            context.close()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--file", type=Path, default=DEFAULT_EXCEL)
    parser.add_argument("--setup", action="store_true", help="Sign in to WhatsApp Web once.")
    parser.add_argument("--report", action="store_true", help="Regenerate the CSV report.")
    parser.add_argument(
        "--resolve", choices=["sent", "unsent"],
        help="Settle pending rows: 'sent' marks them sent, 'unsent' deletes them for retry.",
    )
    parser.add_argument("--batch", type=int, default=BATCH_LIMIT,
                        help=f"Drafts to open this run (default {BATCH_LIMIT}).")
    args = parser.parse_args()
    try:
        if args.resolve:
            STATE.mkdir(exist_ok=True)
            with closing(sqlite3.connect(STATE / "outreach.db")) as db:
                initialize_report(db)
                count = resolve_pending(db, args.resolve)
                export_report(db)
            print(f"{count} pending row(s) resolved as '{args.resolve}'.")
        elif args.report:
            STATE.mkdir(exist_ok=True)
            with closing(sqlite3.connect(STATE / "outreach.db")) as db:
                initialize_report(db)
                export_report(db)
        else:
            run(args.file, args.setup, max(1, args.batch))
    except KeyboardInterrupt:
        print("\nStopped. Any open draft remains held in the local log.")
    except (OSError, ValueError, Error) as exc:
        parser.exit(1, f"{exc}\n")


if __name__ == "__main__":
    main()
