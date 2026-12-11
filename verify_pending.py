"""Check Pending chats and mark them Sent if the message is already there.

Opens each pending contact's chat (no draft, nothing is typed or sent) and looks
for an outgoing message containing "Dear <name>," and "Exposys Data Labs".
"""

import argparse
import sqlite3
import time
from contextlib import closing
from pathlib import Path

from playwright.sync_api import Error, sync_playwright

from students_batch import (
    STATE,
    close_browser,
    diagnose_page,
    export_report,
    initialize_report,
    launch_browser,
    load_contacts_for_report,
    set_status,
)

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


def verify_pending(contacts=None):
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
                            export_report(db, contacts)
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
                                "UPDATE outreach SET status = 'sent', sent_at = ? "
                                "WHERE phone = ? AND status = 'pending'",
                                (stamp, phone),
                            )
                        export_report(db, contacts)
                        found += 1
                        print(f"  Message found ({stamp}). Marked as Sent.")
                    else:
                        missing += 1
                        print("  No matching message in the chat. Left Pending.")
                    time.sleep(2)
            finally:
                close_browser(context)
        print(f"\nMarked Sent: {found}. Still Pending: {missing}.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--file", type=Path, default=None,
                        help="Optional student Excel file, so the report also lists "
                             "contacts still to be sent.")
    args = parser.parse_args()
    contacts = load_contacts_for_report(args.file) if args.file else None
    try:
        verify_pending(contacts)
    except KeyboardInterrupt:
        print("\nStopped. Rows not yet checked stay Pending.")
    except (OSError, sqlite3.Error, Error) as exc:
        parser.exit(1, f"{exc}\n")


if __name__ == "__main__":
    main()
