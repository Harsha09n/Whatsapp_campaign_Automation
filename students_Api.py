"""Open WhatsApp drafts one contact at a time for manual sending.

For each contact: open a fresh browser, load the draft, wait for you to click
Send, detect the send automatically, record it, close the browser, move on.
All results live in SQLite tables (students, outreach, events) and the views
report, summary and today in .whatsapp_state/outreach.db.
"""

import argparse
import re
import sqlite3
import time
from contextlib import closing
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import urlencode

from openpyxl import load_workbook
from playwright.sync_api import Error, sync_playwright

PROJECT = Path(__file__).resolve().parent
STATE = PROJECT / ".whatsapp_state"
DEFAULT_EXCEL = Path("students.xlsx")   # pass your real file with --file

DAILY_LIMIT = 30
BATCH_LIMIT = 10
SEND_DELAY = 6
SEND_TIMEOUT = 180      # seconds to wait for you to click Send
MAX_LOAD_FAILURES = 2   # stop the batch after this many chats in a row fail to load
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

VERIFY = r"""(args) => {
    const norm = t => (t || '').replace(/\s+/g, ' ').trim();
    const greeting = norm(args.greeting);
    const hits = [...document.querySelectorAll(
            '#main .message-out, #main [data-id^="true_"]')]
        .filter(b => {
            const t = norm(b.innerText);
            return t.includes(greeting) && t.toLowerCase().includes('exposys data labs');
        });
    const stamp = hits.length
        ? (hits[0].querySelector('[data-pre-plain-text]')
            ?.getAttribute('data-pre-plain-text') || '')
        : '';
    return {count: hits.length, stamp: stamp};
}"""

NAME_LABELS = {
    "name", "student name", "students name", "full name", "candidate name",
}
PHONE_LABELS = {
    "phone number", "phone", "phone no", "contact number", "contact no",
    "contact", "mobile number", "mobile", "mobile no", "whatsapp number",
    "whatsapp no", "whatsapp",
}

# Country codes accepted when written before the number (e.g. "44 7911 123456").
# Add more if a row is skipped with "Unknown country code".
COUNTRY_CODES = {
    "1", "7", "20", "27", "30", "31", "32", "33", "34", "39", "40", "41", "43",
    "44", "45", "46", "47", "48", "49", "52", "54", "55", "56", "57", "60", "61",
    "62", "63", "64", "65", "66", "81", "82", "84", "86", "90", "91", "92", "93",
    "94", "95", "98", "212", "213", "216", "234", "254", "255", "256", "852",
    "853", "855", "856", "880", "886", "960", "965", "966", "968", "971", "972",
    "973", "974", "977",
}


# ----------------------------------------------------------------- contacts

def normalize_phone(raw):
    """Return a WhatsApp phone number as digits, with no leading '+'.

    Accepts Indian numbers with or without 91 or a leading 0, and international
    numbers with the country code attached or separated by a space
    ("+44 7911 123456", "44 7911 123456", "0091 98765 43210")."""
    if raw is None:
        raise ValueError("Phone number cannot be empty.")
    # Excel stores numbers as floats (9876543210.0); convert before str().
    if isinstance(raw, float) and raw.is_integer():
        raw = int(raw)
    value = str(raw).strip()
    if not value:
        raise ValueError("Phone number cannot be empty.")

    if re.search(r"[/,;&]|\bor\b", value, re.IGNORECASE):
        raise ValueError("More than one number in one cell. Put each number in its own row.")
    if not re.fullmatch(r"[+0-9\s().-]+", value):
        raise ValueError("Use digits, an optional leading '+', and phone-number separators only.")

    plus = value.lstrip("( ").startswith("+")
    digits = re.sub(r"\D", "", value)
    if not plus and digits.startswith("00"):        # 0091 98765 43210
        plus, digits = True, digits[2:]

    if not plus:
        if re.fullmatch(r"[6-9]\d{9}", digits):     # 10-digit Indian mobile
            return "91" + digits
        if re.fullmatch(r"0[6-9]\d{9}", digits):    # with trunk prefix 0
            return "91" + digits[1:]
        if re.fullmatch(r"91[6-9]\d{9}", digits):   # with country code 91
            return digits
        # Country code written first and separated by a space: "44 7911 123456"
        parts = value.split()
        if len(parts) > 1 and re.sub(r"\D", "", parts[0]) in COUNTRY_CODES:
            plus = True

    if plus:
        code = next((digits[:n] for n in (3, 2, 1) if digits[:n] in COUNTRY_CODES), None)
        if code is None:
            raise ValueError("Unknown country code. Add it to COUNTRY_CODES if it is valid.")
        national = digits[len(code):]
        if national.startswith("0"):                # drop the trunk 0 after the code
            national = national[1:]
        if code == "91":
            if not re.fullmatch(r"[6-9]\d{9}", national):
                raise ValueError("An Indian number needs 10 digits after 91, starting 6-9.")
        elif not 6 <= len(national) <= 12:
            raise ValueError("The number after the country code has the wrong length.")
        return code + national

    raise ValueError(
        "Enter a 10-digit Indian mobile number, an Indian number with country code 91, "
        "or an international number with its country code."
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
        print(f"Input file not read ({exc}). Showing logged records only.")
        return None


def current_deadline():
    """Application deadline shown in messages: run date + DEADLINE_DAYS (DD.MM.YYYY)."""
    return f"{date.today() + timedelta(days=DEADLINE_DAYS):%d.%m.%Y}"


# ----------------------------------------------------------------- database

def _now():
    return datetime.now().astimezone().isoformat(timespec="seconds")


def _event(db, phone, event, detail=None):
    """Add a row to the events log. The caller's transaction commits it."""
    db.execute(
        "INSERT INTO events (at, phone, event, detail) VALUES (?, ?, ?, ?)",
        (_now(), phone, event, detail),
    )


def initialize_report(db):
    with db:
        db.execute(
            "CREATE TABLE IF NOT EXISTS outreach "
            "(phone TEXT PRIMARY KEY, day TEXT NOT NULL, status TEXT NOT NULL)"
        )
        columns = {column[1] for column in db.execute("PRAGMA table_info(outreach)")}
        for column, definition in (
            ("name", "TEXT"),
            ("sent_at", "TEXT"),
            ("draft", "TEXT"),
            ("updated_at", "TEXT"),
            ("attempts", "INTEGER NOT NULL DEFAULT 0"),
        ):
            if column not in columns:
                db.execute(f"ALTER TABLE outreach ADD COLUMN {column} {definition}")

        db.execute(
            "CREATE TABLE IF NOT EXISTS students ("
            "phone TEXT PRIMARY KEY, name TEXT NOT NULL, imported_at TEXT NOT NULL)"
        )
        db.execute(
            "CREATE TABLE IF NOT EXISTS events ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT, at TEXT NOT NULL, "
            "phone TEXT, event TEXT NOT NULL, detail TEXT)"
        )
        db.execute("CREATE INDEX IF NOT EXISTS idx_events_phone ON events (phone)")

        # Views are rebuilt each run so changes here always apply.
        db.execute("DROP VIEW IF EXISTS today")
        db.execute("DROP VIEW IF EXISTS summary")
        db.execute("DROP VIEW IF EXISTS report")
        db.execute(
            "CREATE VIEW report AS "
            "SELECT COALESCE(o.name, s.name) AS name, s.phone AS phone, "
            "       o.day AS outreach_date, COALESCE(o.status, 'to_be_sent') AS status, "
            "       o.sent_at AS sent_at, COALESCE(o.attempts, 0) AS attempts "
            "FROM students s LEFT JOIN outreach o ON o.phone = s.phone "
            "UNION ALL "
            "SELECT o.name, o.phone, o.day, o.status, o.sent_at, o.attempts "
            "FROM outreach o WHERE o.phone NOT IN (SELECT phone FROM students)"
        )
        db.execute(
            "CREATE VIEW summary AS "
            "SELECT status, COUNT(*) AS contacts FROM report GROUP BY status"
        )
        db.execute(
            "CREATE VIEW today AS "
            "SELECT * FROM report WHERE outreach_date = date('now', 'localtime')"
        )


def sync_students(db, contacts=None):
    """Store the contacts read from the input file in the students table."""
    if not contacts:
        return
    now = _now()
    with db:
        db.executemany(
            "INSERT INTO students (phone, name, imported_at) VALUES (?, ?, ?) "
            "ON CONFLICT(phone) DO UPDATE SET name = excluded.name",
            [(phone, name, now) for phone, name in contacts.items()],
        )


def reserve(db, phone, day, name, message):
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
            "INSERT INTO outreach (phone, day, status, name, draft, updated_at) "
            "VALUES (?, ?, 'pending', ?, ?, ?)",
            (phone, day, name, message, _now()),
        )
        _event(db, phone, "reserved", name)
    return "ready"


def release(db, phone):
    """Delete a reservation so the contact can be offered again on a later run."""
    with db:
        db.execute("DELETE FROM outreach WHERE phone = ?", (phone,))
        _event(db, phone, "released")


def set_status(db, phone, status):
    now = _now()
    with db:
        db.execute(
            "UPDATE outreach SET status = ?, sent_at = ?, updated_at = ?, "
            "attempts = attempts + 1 WHERE phone = ?",
            (status, now if status == "sent" else None, now, phone),
        )
        _event(db, phone, status)


def resolve_pending(db, action):
    """Settle rows left 'pending' after an unverified send.

    action='sent'   -> mark them sent (you sent them manually)
    action='unsent' -> delete them so they can be retried
    """
    if action not in ("sent", "unsent"):
        raise ValueError("action must be 'sent' or 'unsent'.")
    now = _now()
    with db:
        phones = [row[0] for row in db.execute(
            "SELECT phone FROM outreach WHERE status = 'pending'")]
        if action == "sent":
            db.execute(
                "UPDATE outreach SET status = 'sent', sent_at = ?, updated_at = ? "
                "WHERE status = 'pending'",
                (now, now),
            )
        else:
            db.execute("DELETE FROM outreach WHERE status = 'pending'")
        for phone in phones:
            _event(db, phone, f"resolved_{action}")
    return len(phones)


def clear_rows(db, which, assume_yes=False):
    """Delete failed and/or pending rows after listing them and saving a backup."""
    statuses = ["failed", "pending"] if which == "both" else [which]
    marks = ",".join("?" * len(statuses))
    rows = db.execute(
        f"SELECT name, phone, status FROM outreach WHERE status IN ({marks}) ORDER BY rowid",
        statuses,
    ).fetchall()
    if not rows:
        print(f"No {' or '.join(statuses)} rows found.")
        return 0

    print(f"{len(rows)} row(s) will be removed:")
    for name, phone, status in rows:
        print(f"  [{status}] {name or '(no name)'} (ending {phone[-4:]})")
    if "pending" in statuses:
        print("\nPending contacts may already have received the message. Once removed, "
              "they are offered again as new contacts and could be messaged twice. "
              "Run --verify-pending first.")
    if not assume_yes and input("\nType YES to continue: ").strip() != "YES":
        print("Cancelled. Nothing was changed.")
        return 0

    backup = STATE / f"outreach_backup_{datetime.now():%Y%m%d_%H%M%S}.db"
    with closing(sqlite3.connect(backup)) as destination:
        db.backup(destination)
    with db:
        db.execute(f"DELETE FROM outreach WHERE status IN ({marks})", statuses)
        for _, phone, _ in rows:
            _event(db, phone, "cleared")
    print(f"Removed {len(rows)} row(s). Backup saved as {backup.name}.")
    return len(rows)


def show_report(db, status=None):
    """Print the summary and the contact list straight from the database."""
    print("\nSummary")
    for state, count in db.execute("SELECT status, contacts FROM summary ORDER BY status"):
        print(f"  {state:<11} {count}")

    query = "SELECT name, phone, outreach_date, status, sent_at, attempts FROM report"
    params = ()
    if status:
        query += " WHERE status = ?"
        params = (status,)
    rows = db.execute(query + " ORDER BY outreach_date, name", params).fetchall()
    print(f"\n{len(rows)} contact(s){f' with status {status}' if status else ''}:")
    for name, phone, day, state, sent_at, attempts in rows:
        print(f"  {name or '(no name)':<28} ...{phone[-4:]}  {state:<11} "
              f"{day or '-':<11} tries={attempts}")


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


def diagnose_page(page, phone):
    """Return (reason, detail) explaining why the chat did not load."""
    try:
        text = " ".join(page.get_by_role("dialog").all_inner_texts()).lower()
    except Error:
        return "stuck", "the page could not be read"
    try:
        folder = STATE / "failures"
        folder.mkdir(exist_ok=True)
        page.screenshot(path=str(folder / f"{datetime.now():%Y%m%d_%H%M%S}_{phone[-4:]}.png"))
    except (OSError, Error):
        pass
    if any(p in text for p in ("invalid phone", "shared via url is invalid",
                               "not on whatsapp", "isn't on whatsapp")):
        return "invalid", "this number is not on WhatsApp"
    if any(k in text for k in ("restrict", "spam", "unusual", "temporarily",
                               "try again later", "banned")):
        return "restricted", "WhatsApp is showing a limit or restriction notice"
    try:
        logged_out = "qr code" in text or page.get_by_text(
            "Log in with phone number", exact=True).count() > 0
    except Error:
        logged_out = False
    if logged_out:
        return "logged_out", "WhatsApp is logged out. Run --setup again"
    return "stuck", "the chat never opened (see the screenshot in .whatsapp_state/failures)"


def attempt_send(playwright, db, phone, name, message, check_existing=False):
    """Open the draft in a fresh browser, wait for the send, close the browser.

    Returns (status, problem): status is sent/pending/failed, and problem is
    None, invalid, restricted, logged_out or stuck. With check_existing (used
    for retries), a greeting already in the chat counts as sent, not resent."""
    status, problem = "pending", None
    context = launch_browser(playwright)
    try:
        page = context.pages[0] if context.pages else context.new_page()
        try:
            baseline = open_draft(page, phone, message)
        except Error:
            problem, detail = diagnose_page(page, phone)
            print(f"The chat did not load: {detail}.")
            if problem == "invalid":
                status = "failed"
        else:
            if check_existing and baseline["markerCount"] > 0:
                print("The message is already in the chat. Recorded as Sent (not resent).")
                status = "sent"
                set_status(db, phone, status)
            else:
                print("Click Send in WhatsApp. It is detected automatically.")
                if wait_for_send(page, baseline, name):
                    print("Closing browser...")
                    status = "sent"
                    set_status(db, phone, status)
                    let_delivery_finish(page)
                else:
                    print("No send detected. Closing browser...")
    finally:
        close_browser(context)
        print("Browser closed.")
    return status, problem


# ------------------------------------------------------------------ commands

def run(path, setup, batch, include_pending=True):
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
            sync_students(db, contacts)

            # Queue: pending contacts first (with their saved draft), then new ones.
            queue = []
            if include_pending:
                rows = db.execute(
                    "SELECT phone, name, draft FROM outreach "
                    "WHERE status = 'pending' ORDER BY rowid"
                ).fetchall()
                for phone, name, draft in rows:
                    if draft:
                        queue.append((phone, name or "Student", draft, True))
                    else:
                        print(f"Ending {phone[-4:]} is pending but has no saved draft. "
                              "Run --verify-pending, or check the chat and use "
                              "--resolve sent or unsent.")
                print(f"{len(queue)} pending contact(s) will be retried first.")
            queue += [(phone, name, None, False) for phone, name in contacts.items()]

            sent = opened = failures_in_row = 0
            for phone, name, saved, is_retry in queue:
                if opened >= batch:
                    break
                day = date.today().isoformat()

                if is_retry:
                    message = saved
                    with db:
                        db.execute("BEGIN IMMEDIATE")
                        count = db.execute(
                            "SELECT COUNT(*) FROM outreach WHERE day = ? AND phone <> ?",
                            (day, phone),
                        ).fetchone()[0]
                        if count >= DAILY_LIMIT:
                            print(f"The daily limit of {DAILY_LIMIT} has been reached.")
                            break
                        db.execute(
                            "UPDATE outreach SET day = ? WHERE phone = ? AND status = 'pending'",
                            (day, phone),
                        )
                else:
                    message = MESSAGE.format(name=name, fee=FEE, deadline=deadline)
                    result = reserve(db, phone, day, name, message)
                    if result == "skip":
                        continue
                    if result == "limit":
                        print(f"The daily limit of {DAILY_LIMIT} has been reached.")
                        break

                opened += 1
                label = "Retry" if is_retry else "Draft"
                print(f"\n{label} {opened}/{batch} for {name} (ending {phone[-4:]}).")

                try:
                    status, problem = attempt_send(
                        playwright, db, phone, name, message, check_existing=is_retry
                    )
                except Error:
                    if not is_retry:
                        release(db, phone)
                    raise

                if problem in ("stuck", "restricted", "logged_out") and not is_retry:
                    release(db, phone)          # free the number for a later run
                    status = None
                elif status != "sent":
                    set_status(db, phone, status)

                if problem in ("restricted", "logged_out"):
                    failures_in_row = MAX_LOAD_FAILURES
                elif problem == "stuck":
                    failures_in_row += 1
                else:
                    failures_in_row = 0

                if status == "sent":
                    sent += 1
                    print(f"Recorded {sent}/{batch}.")
                    if opened < batch:
                        print("Loading next contact...")
                        time.sleep(SEND_DELAY)
                elif status == "pending":
                    print("Left as Pending. It will be retried on the next run.")
                if failures_in_row >= MAX_LOAD_FAILURES:
                    print("Stopping the batch. Check the WhatsApp Web notice and your "
                          "phone before retrying.")
                    break
            print(f"\nSends recorded this run: {sent}")


def retry_pending(batch):
    """Retry only the pending drafts, reusing each saved draft for duplicate checks."""
    STATE.mkdir(exist_ok=True)
    with closing(sqlite3.connect(STATE / "outreach.db")) as db:
        initialize_report(db)
        pending = db.execute(
            "SELECT phone, name, draft FROM outreach WHERE status = 'pending' ORDER BY rowid"
        ).fetchall()
        if not pending:
            print("No pending contacts.")
            return

        done = failures_in_row = 0
        with sync_playwright() as playwright:
            for phone, name, message in pending[:batch]:
                if not message:
                    print(f"Ending {phone[-4:]} has no saved draft. "
                          "Run --verify-pending for it.")
                    continue
                day = date.today().isoformat()
                with db:
                    db.execute("BEGIN IMMEDIATE")
                    count = db.execute(
                        "SELECT COUNT(*) FROM outreach WHERE day = ? AND phone <> ?",
                        (day, phone),
                    ).fetchone()[0]
                    if count >= DAILY_LIMIT:
                        print(f"The daily limit of {DAILY_LIMIT} has been reached.")
                        break
                    db.execute(
                        "UPDATE outreach SET day = ? WHERE phone = ? AND status = 'pending'",
                        (day, phone),
                    )
                print(f"\nRetry for {name or 'Student'} (ending {phone[-4:]}).")
                status, problem = attempt_send(
                    playwright, db, phone, name or "Student", message, check_existing=True
                )
                if status != "sent":
                    set_status(db, phone, status)

                if problem in ("restricted", "logged_out"):
                    failures_in_row = MAX_LOAD_FAILURES
                elif problem == "stuck":
                    failures_in_row += 1
                else:
                    failures_in_row = 0
                if status == "sent":
                    done += 1
                if failures_in_row >= MAX_LOAD_FAILURES:
                    print("Stopping the batch. Check the WhatsApp Web notice before retrying.")
                    break
                time.sleep(SEND_DELAY)
        print(f"\nPending contacts resolved as sent this run: {done}")


def verify_pending():
    """Open each Pending chat (no draft, nothing is sent) and mark it Sent if the
    message is already there. Works for rows that have no saved draft."""
    STATE.mkdir(exist_ok=True)
    with closing(sqlite3.connect(STATE / "outreach.db")) as db:
        initialize_report(db)
        pending = db.execute(
            "SELECT phone, name FROM outreach WHERE status = 'pending' ORDER BY rowid"
        ).fetchall()
        if not pending:
            print("No pending contacts.")
            return
        print(f"Checking {len(pending)} pending chat(s). Nothing will be typed or sent.")

        found = missing = 0
        with sync_playwright() as playwright:
            context = launch_browser(playwright)
            try:
                page = context.pages[0] if context.pages else context.new_page()
                for number, (phone, name) in enumerate(pending, 1):
                    print(f"\n{number}/{len(pending)} {name or '(no name)'} (ending {phone[-4:]})")
                    if not name:
                        print("  No saved name, so the greeting can't be matched. Left Pending.")
                        missing += 1
                        continue

                    page.goto(f"https://web.whatsapp.com/send?phone={phone}",
                              wait_until="domcontentloaded")
                    try:
                        page.locator('#main footer [contenteditable="true"]').last.wait_for(
                            state="visible", timeout=60_000
                        )
                    except Error:
                        reason, detail = diagnose_page(page, phone)
                        print(f"  The chat did not load: {detail}.")
                        if reason == "invalid":
                            set_status(db, phone, "failed")
                        elif reason in ("restricted", "logged_out"):
                            print("Stopping. Check WhatsApp Web and your phone first.")
                            break
                        missing += 1
                        continue

                    page.wait_for_timeout(3000)   # let the chat history load
                    result = page.evaluate(
                        VERIFY, {"greeting": " ".join(f"Dear {name},".split())}
                    )
                    if result["count"] > 0:
                        stamp = result["stamp"].strip("[] :").split("]")[0] or "verified in chat"
                        with db:
                            db.execute(
                                "UPDATE outreach SET status = 'sent', sent_at = ?, "
                                "updated_at = ? WHERE phone = ? AND status = 'pending'",
                                (stamp, _now(), phone),
                            )
                            _event(db, phone, "verified_sent", stamp)
                        found += 1
                        print(f"  Message found ({stamp}). Marked as Sent.")
                    else:
                        missing += 1
                        print("  No matching message in the chat. Left Pending.")
                    time.sleep(2)
            finally:
                close_browser(context)
        print(f"\nMarked Sent: {found}. Still Pending: {missing}.")


def preview(path, batch):
    """Dry run: show who would be messaged and what the message says."""
    deadline = current_deadline()
    contacts = read_contacts(path)
    if not contacts:
        print("No valid contacts found.")
        return

    logged = {}
    today_count = 0
    db_path = STATE / "outreach.db"
    if db_path.is_file():
        with closing(sqlite3.connect(f"{db_path.as_uri()}?mode=ro", uri=True)) as db:
            try:
                logged = dict(db.execute("SELECT phone, status FROM outreach"))
                today_count = db.execute(
                    "SELECT COUNT(*) FROM outreach WHERE day = ?",
                    (date.today().isoformat(),),
                ).fetchone()[0]
            except sqlite3.Error:
                pass

    todo = [(p, n) for p, n in contacts.items() if p not in logged]
    capacity = max(0, DAILY_LIMIT - today_count)
    this_run = todo[:min(batch, capacity)]

    counts = {}
    for status in logged.values():
        counts[status] = counts.get(status, 0) + 1
    print(f"Valid contacts in file : {len(contacts)}")
    print(f"Already sent           : {counts.get('sent', 0)}")
    print(f"Pending / failed       : {counts.get('pending', 0)} / {counts.get('failed', 0)}")
    print(f"Still to be sent       : {len(todo)}")
    print(f"Daily limit used today : {today_count}/{DAILY_LIMIT}")
    print(f"Application deadline   : {deadline}")
    print(f"This run would open    : {len(this_run)} draft(s)\n")

    for number, (phone, name) in enumerate(this_run, 1):
        print(f"  {number}. {name} (ending {phone[-4:]})")

    if this_run:
        first = this_run[0][1]
        print(f"\n--- Message preview (for {first}) ---")
        print(MESSAGE.format(name=first, fee=FEE, deadline=deadline))
        print("--- end of preview ---")
    print("\nPreview only: nothing was opened, sent or saved.")


def main():
    global DEBUG
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--file", type=Path, default=DEFAULT_EXCEL)
    parser.add_argument("--setup", action="store_true", help="Sign in to WhatsApp Web once.")
    parser.add_argument("--batch", type=int, default=BATCH_LIMIT,
                        help=f"Contacts to process this run (1-{BATCH_LIMIT}, default {BATCH_LIMIT}).")
    parser.add_argument("--preview", action="store_true",
                        help="Dry run: show who would be messaged and the message text.")
    parser.add_argument("--retry-pending", action="store_true",
                        help="Only retry contacts left Pending.")
    parser.add_argument("--skip-pending", action="store_true",
                        help="Only message new contacts; do not retry Pending ones.")
    parser.add_argument("--verify-pending", action="store_true",
                        help="Open Pending chats and mark them Sent if the message is there.")
    parser.add_argument("--resolve", choices=["sent", "unsent"],
                        help="Settle all Pending rows: 'sent' marks them sent, 'unsent' "
                             "deletes them so they are retried.")
    parser.add_argument("--clear", choices=["failed", "pending", "both"],
                        help="Delete rows with this status (lists them, asks YES, backs up).")
    parser.add_argument("--yes", action="store_true", help="With --clear: skip the YES prompt.")
    parser.add_argument("--report", action="store_true",
                        help="Print the summary and contact list from the database.")
    parser.add_argument("--status", choices=["sent", "pending", "failed", "to_be_sent"],
                        help="With --report: list only contacts with this status.")
    parser.add_argument("--debug", action="store_true",
                        help="Print what the send detector sees every few seconds.")
    args = parser.parse_args()
    if not 1 <= args.batch <= BATCH_LIMIT:
        parser.error(f"--batch must be between 1 and {BATCH_LIMIT}.")
    DEBUG = args.debug

    try:
        if args.preview:
            preview(args.file, args.batch)
        elif args.verify_pending:
            verify_pending()
        elif args.retry_pending:
            retry_pending(args.batch)
        elif args.clear:
            STATE.mkdir(exist_ok=True)
            with closing(sqlite3.connect(STATE / "outreach.db")) as db:
                initialize_report(db)
                clear_rows(db, args.clear, args.yes)
        elif args.resolve or args.report:
            STATE.mkdir(exist_ok=True)
            contacts = load_contacts_for_report(args.file) if args.file.is_file() else None
            with closing(sqlite3.connect(STATE / "outreach.db")) as db:
                initialize_report(db)
                if args.resolve:
                    count = resolve_pending(db, args.resolve)
                    print(f"{count} pending row(s) resolved as '{args.resolve}'.")
                sync_students(db, contacts)
                show_report(db, args.status)
        else:
            run(args.file, args.setup, args.batch, include_pending=not args.skip_pending)
    except KeyboardInterrupt:
        print("\nStopped. Any open draft stays Pending in the log.")
    except (OSError, ValueError, sqlite3.Error, Error) as exc:
        parser.exit(1, f"{exc}\n")


if __name__ == "__main__":
    main()
