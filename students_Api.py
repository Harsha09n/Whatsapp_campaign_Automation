"""Open WhatsApp drafts one contact at a time for manual sending.

For each contact: open a fresh browser, load the draft, wait for you to click
Send, detect the send automatically, record it, close the browser, move on.
Results are written to an Excel report (Sent / Pending / Failed / To Be Sent).
"""

import argparse
import re
import sqlite3
import time
from contextlib import closing
from datetime import date, datetime, timedelta
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.parse import urlencode

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from playwright.sync_api import Error, sync_playwright

PROJECT = Path(__file__).resolve().parent
STATE = PROJECT / ".whatsapp_state"
DEFAULT_EXCEL = Path("students.xlsx")   # pass your real file with --file
REPORT_FILE = "Student_Outreach_Report.xlsx"

DAILY_LIMIT = 30
BATCH_LIMIT = 10
SEND_DELAY = 6
SEND_TIMEOUT = 180      # seconds to wait for you to click Send
BROWSER_CHANNEL = "msedge"   # use "chrome" if you prefer Chrome

FEE = "₹999"            # confirm this matches the real fee
DEADLINE_DAYS = 2       # application deadline = run date + this many days
DEBUG = False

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

SNAPSHOT = r"""(marker) => {
    const norm = t => (t || '').replace(/\s+/g, ' ').trim();
    const composer = document.querySelector('footer [contenteditable="true"]');
    const main = document.querySelector('#main');
    let markerCount = 0, icons = 0;
    if (main) {
        const clone = main.cloneNode(true);
        clone.querySelectorAll('footer').forEach(n => n.remove());
        markerCount = norm(clone.textContent).split(marker).length - 1;
        icons = main.querySelectorAll(
            '[data-icon="msg-time"], [data-icon^="msg-check"], [data-icon^="msg-dblcheck"]'
        ).length;
    }
    const ids = [...document.querySelectorAll('[data-id^="true_"]')]
        .map(e => e.getAttribute('data-id'));
    return {
        composer: composer ? norm(composer.innerText).length : -1,
        ids, markerCount, icons, hasMain: !!main,
    };
}"""

NAME_LABELS = {
    "name", "student name", "students name", "full name", "candidate name",
}
PHONE_LABELS = {
    "phone number", "phone", "phone no", "contact number", "contact no",
    "contact", "mobile number", "mobile", "mobile no", "whatsapp number",
    "whatsapp no", "whatsapp",
}

STATUS_LABELS = {"sent": "Sent", "pending": "Pending", "failed": "Failed"}
STATUS_COLORS = {
    "Sent": "C6EFCE", "Pending": "FFEB9C", "To Be Sent": "D9D9D9", "Failed": "FFC7CE",
}


# ----------------------------------------------------------------- contacts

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


def load_contacts_for_report(path):
    try:
        return read_contacts(path)
    except Exception as exc:
        print(f"Input file not read ({exc}). The report will list logged records only.")
        return None


def current_deadline():
    """Application deadline shown in messages: run date + DEADLINE_DAYS (DD.MM.YYYY)."""
    return f"{date.today() + timedelta(days=DEADLINE_DAYS):%d.%m.%Y}"


# ----------------------------------------------------------------- database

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


def set_status(db, phone, status):
    with db:
        db.execute(
            "UPDATE outreach SET status = ?, sent_at = ? WHERE phone = ?",
            (
                status,
                datetime.now().astimezone().isoformat(timespec="seconds")
                if status == "sent" else None,
                phone,
            ),
        )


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


_report_warned = False


def export_report(db, contacts=None):
    """Write the Excel report: logged records plus contacts still to be sent."""
    global _report_warned
    rows = db.execute(
        "SELECT name, phone, day, status, sent_at FROM outreach ORDER BY day, rowid"
    ).fetchall()
    logged = {row[1] for row in rows}

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Outreach"
    sheet.append(["Student Name", "Phone Number", "Outreach Date", "Status", "Sent At"])
    for name, phone, day, status, sent_at in rows:
        sheet.append([name, phone, day, STATUS_LABELS.get(status, str(status).title()), sent_at])
    for phone, name in (contacts or {}).items():
        if phone not in logged:
            sheet.append([name, phone, None, "To Be Sent", None])

    for cell in sheet["A"][1:]:  # keep names like "=SUM(1)" as plain text
        if isinstance(cell.value, str) and cell.value.startswith("="):
            cell.data_type = "s"
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for row in sheet.iter_rows(min_row=2, min_col=4, max_col=4):
        color = STATUS_COLORS.get(row[0].value)
        if color:
            row[0].fill = PatternFill("solid", start_color=color, end_color=color)
    for column, width in zip("ABCDE", (28, 16, 15, 13, 26)):
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "A2"

    targets = [PROJECT / REPORT_FILE, PROJECT / "Student_Outreach_Report_latest.xlsx"]
    for index, target in enumerate(targets):
        for _ in range(4):
            try:
                with NamedTemporaryFile(dir=PROJECT, suffix=".xlsx", delete=False) as temp:
                    staged = Path(temp.name)
                try:
                    workbook.save(staged)
                    staged.replace(target)
                finally:
                    staged.unlink(missing_ok=True)
                if index == 1 and not _report_warned:
                    print(f"{REPORT_FILE} is locked. Saved to {target.name} instead.")
                    _report_warned = True
                return target
            except OSError:
                time.sleep(0.5)
    if not _report_warned:
        print("Report could not be saved. Close the Excel file, then run --report.")
        _report_warned = True


# ------------------------------------------------------------------ browser

def launch_browser(playwright):
    return playwright.chromium.launch_persistent_context(
        str(STATE / "browser"), channel=BROWSER_CHANNEL, headless=False, viewport=None
    )


def snapshot(page, marker):
    return page.evaluate(SNAPSHOT, marker)


def open_draft(page, phone, message):
    """Open the draft and return a baseline snapshot to compare against."""
    query = urlencode({"phone": phone, "text": message})
    page.goto(f"https://web.whatsapp.com/send?{query}", wait_until="domcontentloaded")
    composer = page.locator('footer [contenteditable="true"]').last
    composer.wait_for(state="visible", timeout=90_000)
    marker = " ".join(message.splitlines()[0].split())   # "Dear <name>,"
    baseline = None
    for _ in range(10):                      # wait until the draft text is filled in
        page.wait_for_timeout(1000)
        baseline = snapshot(page, marker)
        if baseline["composer"] > 0:
            break
    baseline["marker"] = marker
    if DEBUG:
        print(f"  [debug] baseline: {baseline}")
    return baseline


def wait_for_send(page, baseline, name, timeout=SEND_TIMEOUT):
    """True once a send is detected. False on timeout or if the window closes."""
    marker = baseline["marker"]
    empty_polls = 0
    for second in range(timeout):
        if page.is_closed():
            return False
        try:
            now = snapshot(page, marker)
        except Error as exc:
            if page.is_closed():
                return False
            if DEBUG:
                print(f"  [debug] snapshot error: {exc}")
            page.wait_for_timeout(1000)
            continue

        if DEBUG and second % 3 == 0:
            print(f"  [debug] {now}")

        reason = None
        if set(now["ids"]) - set(baseline["ids"]):
            reason = "new outgoing message"
        elif now["markerCount"] > baseline["markerCount"]:
            reason = "message text appeared in chat"
        elif now["icons"] > baseline["icons"]:
            reason = "new delivery tick"

        if baseline["composer"] > 0 and now["composer"] == 0:
            empty_polls += 1
        else:
            empty_polls = 0
        if reason is None and empty_polls >= 3:
            reason = "draft box emptied"

        if reason:
            print(f"Send detected ({reason}).")
            return True
        page.wait_for_timeout(1000)
    return False


def let_delivery_finish(page):
    """Brief wait so closing the browser can't cancel the send."""
    try:
        page.wait_for_function(
            "() => !document.querySelector('[data-icon=\"msg-time\"]')", timeout=6_000
        )
    except Error:
        pass
    page.wait_for_timeout(1000)


def close_browser(context):
    """Close every page without the 'leave site?' prompt, then the browser."""
    for page in list(context.pages):
        try:
            page.close(run_before_unload=False)
        except Error:
            pass
    try:
        context.close()
    except Error:
        pass


# ------------------------------------------------------------------ commands

def run(path, setup, batch):
    STATE.mkdir(exist_ok=True)
    with sync_playwright() as playwright:
        if setup:
            context = launch_browser(playwright)
            try:
                page = context.pages[0] if context.pages else context.new_page()
                page.goto("https://web.whatsapp.com", wait_until="domcontentloaded")
                input("Sign in to WhatsApp Web, wait for your chats, then press Enter here. ")
            finally:
                close_browser(context)
            return

        deadline = current_deadline()
        print(f"Application deadline in messages: {deadline}")
        contacts = read_contacts(path)
        if not contacts:
            print("No valid contacts found.")
            return

        with closing(sqlite3.connect(STATE / "outreach.db")) as db:
            initialize_report(db)
            export_report(db, contacts)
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
                export_report(db, contacts)
                message = MESSAGE.format(name=name, fee=FEE, deadline=deadline)
                print(f"\nDraft {sent + 1}/{batch} for {name} (ending {phone[-4:]}).")

                status = "pending"
                context = launch_browser(playwright)
                try:
                    page = context.pages[0] if context.pages else context.new_page()
                    try:
                        baseline = open_draft(page, phone, message)
                    except Error:
                        print("The chat did not load. Marked as Failed.")
                        status = "failed"
                    else:
                        print("Click Send in WhatsApp. It is detected automatically.")
                        if wait_for_send(page, baseline, name):
                            print("Closing browser...")
                            let_delivery_finish(page)
                            status = "sent"
                        else:
                            print("No send detected. Closing browser...")
                finally:
                    close_browser(context)
                    print("Browser closed.")

                set_status(db, phone, status)
                export_report(db, contacts)
                if status == "sent":
                    sent += 1
                    print(f"Recorded {sent}/{batch}.")
                    if sent < batch:
                        print("Loading next contact...")
                        time.sleep(SEND_DELAY)
                elif status == "pending":
                    print("Left as Pending. Check the chat, then use --resolve sent or unsent.")
            print(f"\nSends recorded this run: {sent}")


def main():
    global DEBUG
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--file", type=Path, default=DEFAULT_EXCEL)
    parser.add_argument("--setup", action="store_true", help="Sign in to WhatsApp Web once.")
    parser.add_argument("--report", action="store_true", help="Regenerate the Excel report.")
    parser.add_argument(
        "--resolve", choices=["sent", "unsent"],
        help="Settle pending rows: 'sent' marks them sent, 'unsent' deletes them for retry.",
    )
    parser.add_argument("--batch", type=int, default=BATCH_LIMIT,
                        help=f"Contacts to process this run (default {BATCH_LIMIT}).")
    parser.add_argument("--debug", action="store_true",
                        help="Print what the send detector sees every few seconds.")
    args = parser.parse_args()
    DEBUG = args.debug

    try:
        if args.resolve or args.report:
            STATE.mkdir(exist_ok=True)
            contacts = load_contacts_for_report(args.file)
            with closing(sqlite3.connect(STATE / "outreach.db")) as db:
                initialize_report(db)
                if args.resolve:
                    count = resolve_pending(db, args.resolve)
                    print(f"{count} pending row(s) resolved as '{args.resolve}'.")
                report_path = export_report(db, contacts)
            if report_path:
                print(f"Report saved to {report_path}")
        else:
            run(args.file, args.setup, max(1, args.batch))
    except KeyboardInterrupt:
        print("\nStopped. Any open draft stays Pending in the log.")
    except (OSError, ValueError, Error) as exc:
        parser.exit(1, f"{exc}\n")


if __name__ == "__main__":
    main()
