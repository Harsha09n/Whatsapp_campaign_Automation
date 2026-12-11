import argparse
import shutil
import sqlite3
from datetime import datetime
from pathlib import Path

STATE = Path(__file__).resolve().parent / ".whatsapp_state"
DB_PATH = STATE / "outreach.db"


def main():
    parser = argparse.ArgumentParser(description="Clear Failed and/or Pending rows.")
    parser.add_argument("--pending", action="store_true",
                        help="Also clear rows with status 'pending'.")
    parser.add_argument("--yes", action="store_true", help="Skip the confirmation prompt.")
    args = parser.parse_args()

    if not DB_PATH.is_file():
        print("No outreach.db found. Nothing to clear.")
        return

    statuses = ["failed"] + (["pending"] if args.pending else [])
    marks = ",".join("?" * len(statuses))

    with sqlite3.connect(DB_PATH) as db:
        rows = db.execute(
            f"SELECT name, phone, status FROM outreach WHERE status IN ({marks}) ORDER BY rowid",
            statuses,
        ).fetchall()
        if not rows:
            print(f"No {' or '.join(statuses)} rows found.")
            return

        print(f"{len(rows)} row(s) will be removed:")
        for name, phone, status in rows:
            print(f"  [{status}] {name or '(no name)'} (ending {phone[-4:]})")
        if args.pending:
            print("\nPending contacts may already have received the message. "
                  "Once removed, they are offered again as new contacts and could be "
                  "messaged twice. Check their chats first.")

        if not args.yes and input("\nType YES to continue: ").strip() != "YES":
            print("Cancelled. Nothing was changed.")
            return

        backup = STATE / f"outreach_backup_{datetime.now():%Y%m%d_%H%M%S}.db"
        shutil.copy2(DB_PATH, backup)

        count = db.execute(
            f"DELETE FROM outreach WHERE status IN ({marks})", statuses
        ).rowcount
    print(f"Removed {count} row(s). Backup saved as {backup.name}.")


if __name__ == "__main__":
    main()
