"""Local JSON API for student validation and outreach reporting."""

import argparse
from contextlib import closing
from datetime import date
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import sqlite3
from urllib.parse import urlsplit

from students_batch import (
    DAILY_LIMIT,
    STATE,
    initialize_report,
    normalize_phone,
    resolve_pending,
)

ROUTES = {
    "/": "GET",
    "/health": "GET",
    "/students/validate": "POST",
    "/reports/outreach": "GET",
    "/reports/outreach/resolve": "POST",
}


class OutreachHandler(BaseHTTPRequestHandler):
    def respond(self, status, payload, *, allow=None):
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        if allow is not None:
            self.send_header("Allow", allow)
        self.end_headers()
        self.wfile.write(body)

    def request_path(self):
        return urlsplit(self.path).path.rstrip("/") or "/"

    def route_error(self, path):
        if path in ROUTES:
            self.respond(
                405,
                {
                    "error": "Method not allowed.",
                    "method": self.command,
                    "path": path,
                    "expected_method": ROUTES[path],
                },
                allow=ROUTES[path],
            )
        else:
            self.respond(
                404,
                {
                    "error": "Endpoint not found.",
                    "method": self.command,
                    "path": path,
                    "available_endpoints": ROUTES,
                },
            )

    def read_json(self):
        """Return the parsed JSON object, or None after sending an error."""
        if self.headers.get_content_type() != "application/json":
            self.respond(415, {"error": "Use Content-Type: application/json."})
            return None

        try:
            size = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            self.respond(400, {"error": "Invalid Content-Length."})
            return None

        if size < 1 or size > 8192:
            self.respond(
                400 if size < 1 else 413,
                {"error": "Expected 1 to 8192 JSON bytes."},
            )
            return None

        try:
            data = json.loads(self.rfile.read(size))
        except (ValueError, UnicodeError):
            self.respond(400, {"error": "Invalid JSON."})
            return None

        if not isinstance(data, dict):
            self.respond(400, {"error": "Provide a JSON object."})
            return None
        return data

    def do_GET(self):
        path = self.request_path()

        if path == "/":
            self.respond(
                200,
                {
                    "service": "Student Outreach API",
                    "endpoints": [f"{method} {route}" for route, method in ROUTES.items()],
                },
            )
        elif path == "/health":
            self.respond(200, {"status": "ok"})
        elif path == "/reports/outreach":
            self.outreach_report()
        else:
            self.route_error(path)

    def do_POST(self):
        path = self.request_path()
        if path == "/students/validate":
            self.validate_student()
        elif path == "/reports/outreach/resolve":
            self.resolve_report()
        else:
            self.route_error(path)

    def validate_student(self):
        data = self.read_json()
        if data is None:
            return

        name = data.get("name")
        phone = data.get("phone")

        if not isinstance(name, str) or not name.strip():
            self.respond(422, {"error": "Student name is required."})
            return

        if type(phone) not in (str, int, float):
            self.respond(422, {"error": "Provide the phone as text or a number."})
            return

        try:
            normalized = normalize_phone(phone)
        except ValueError as exc:
            self.respond(422, {"error": str(exc)})
            return

        self.respond(200, {"name": name.strip(), "phone": normalized, "valid": True})

    def resolve_report(self):
        """Settle pending rows. Body: {"action": "sent"} or {"action": "unsent"}."""
        data = self.read_json()
        if data is None:
            return

        action = data.get("action")
        if action not in ("sent", "unsent"):
            self.respond(422, {"error": "action must be 'sent' or 'unsent'."})
            return

        STATE.mkdir(exist_ok=True)
        try:
            with closing(sqlite3.connect(STATE / "outreach.db")) as db:
                initialize_report(db)
                count = resolve_pending(db, action)
        except sqlite3.Error:
            self.respond(503, {"error": "The outreach database could not be updated."})
            return

        self.respond(200, {"action": action, "resolved": count})

    def outreach_report(self):
        today = date.today().isoformat()
        empty = {
            "sent": 0,
            "pending": 0,
            "failed": 0,
            "today": 0,
            "daily_limit": DAILY_LIMIT,
            "records": [],
        }
        database_path = STATE / "outreach.db"
        if not database_path.is_file():
            self.respond(200, empty)
            return

        try:
            database_uri = database_path.as_uri() + "?mode=ro"
            with closing(sqlite3.connect(database_uri, uri=True)) as db:
                db.row_factory = sqlite3.Row
                columns = {
                    row["name"] for row in db.execute("PRAGMA table_info(outreach)")
                }
                if columns:
                    name = "name" if "name" in columns else "NULL AS name"
                    sent_at = "sent_at" if "sent_at" in columns else "NULL AS sent_at"
                    rows = db.execute(
                        f"SELECT {name}, phone, day, status, {sent_at} "
                        "FROM outreach ORDER BY day DESC, rowid DESC"
                    )
                    records = [dict(row) for row in rows]
                else:
                    records = []
        except sqlite3.Error:
            self.respond(503, {"error": "The outreach database could not be read."})
            return

        self.respond(
            200,
            {
                "sent": sum(row["status"] == "sent" for row in records),
                "pending": sum(row["status"] == "pending" for row in records),
                "failed": sum(row["status"] == "failed" for row in records),
                "today": sum(row["day"] == today for row in records),
                "daily_limit": DAILY_LIMIT,
                "records": records,
            },
        )


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--port", type=int, default=8000)
    args = parser.parse_args()

    with ThreadingHTTPServer(("127.0.0.1", args.port), OutreachHandler) as server:
        print(
            f"Outreach API running at http://127.0.0.1:{server.server_port}",
            flush=True,
        )
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass


if __name__ == "__main__":
    main()
