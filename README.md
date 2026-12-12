# WhatsApp Student Outreach

A small Python toolkit that prepares internship outreach drafts on WhatsApp Web.
**You review every draft and click Send yourself.** The scripts never send
anything for you.

| Tool | Use it for | Needs |
|------|------------|-------|
| `students_auto.py` | One recipient at a time, opened in your default browser | Python 3 only |
| `students_Api.py` | A list of students from Excel, with send detection and a database report | Python 3, `playwright`, `openpyxl` |

## Features (batch tool)

- Reads names and phone numbers from an Excel file. Header names are matched
  flexibly (`Name`, `Student Name`, `Mobile`, `WhatsApp Number`, and so on), on
  any sheet, in the first 10 rows.
- Normalises phone numbers: Indian 10-digit numbers, `+91` and `0091` forms, a
  leading `0`, and international numbers with the country code attached or
  separated by a space (`+44 7911 123456`).
- Opens a fresh browser window per contact with the draft filled in, detects
  your send, waits for delivery, closes the browser and loads the next contact.
- Stores every result in SQLite tables. There is no Excel report.
- Keeps contacts it couldn't confirm as **Pending** and retries them, checking
  the chat first so nobody is messaged twice.
- Stops early if WhatsApp shows a restriction notice, you are logged out, or
  chats repeatedly fail to load. A screenshot of each failure is saved.
- Enforces a daily limit and a per-run batch size.

## Setup

1. Install Python 3 on Windows.
2. Install the dependencies:
   ```
   pip install -r requirements.txt
   ```
3. Sign in to WhatsApp Web once:
   ```
   python students_Api.py --setup
   ```
   A browser opens. Scan the QR code, wait for your chats to load, then press
   Enter in the terminal. The script uses Microsoft Edge, which ships with
   Windows. To use Chrome, change `BROWSER_CHANNEL` in the script to `"chrome"`.

## Your Excel file

The first row of a sheet needs a name column and a phone column. The file is
only read, never changed. Rows with an invalid number are skipped with a message
that says why, for example two numbers in one cell, a wrong length, or an unknown
country code.

## Usage

```
python students_Api.py --preview --file students.xlsx        # dry run: nothing is opened or sent
python students_Api.py --file students.xlsx                  # run a batch (Pending contacts first)
python students_Api.py --file students.xlsx --batch 5        # smaller batch (1-10)
python students_Api.py --file students.xlsx --skip-pending   # new contacts only
python students_Api.py --retry-pending                       # Pending contacts only
python students_Api.py --verify-pending                      # mark Pending as Sent if the message is already in the chat
python students_Api.py --resolve sent                        # mark every Pending row as sent
python students_Api.py --resolve unsent                      # delete Pending rows so they are retried
python students_Api.py --clear failed|pending|both           # delete rows (lists them, asks YES, saves a backup)
python students_Api.py --report --file students.xlsx         # summary and contact list from the database
python students_Api.py --report --status pending             # filter by sent, pending, failed or to_be_sent
python students_Api.py --file students.xlsx --debug          # show what the send detector sees
```

Statuses: **to_be_sent** (not tried yet), **pending** (opened but no send
confirmed), **sent**, **failed** (the number is not on WhatsApp).

## Database

Everything is stored in `.whatsapp_state/outreach.db` (SQLite).

| Name | Contents |
|------|----------|
| `students` | Every contact imported from the Excel file |
| `outreach` | One row per contact attempted: status, day, sent time, saved draft, attempts |
| `events` | Log of every change (reserved, sent, pending, failed, released, resolved, cleared) |
| `report` (view) | All contacts with their status, including `to_be_sent` |
| `summary` (view) | Contact counts by status |
| `today` (view) | Contacts handled today |

Open the file with [DB Browser for SQLite](https://sqlitebrowser.org/) or query it:

```sql
SELECT * FROM summary;
SELECT name, phone, status, sent_at FROM report WHERE status = 'pending';
SELECT * FROM today;
SELECT at, event, detail FROM events WHERE phone = '91XXXXXXXXXX' ORDER BY id;
```

## Local API (optional)

```
python outreach_api.py --port 8000
```

Binds to `127.0.0.1` only and has no authentication. Do not expose it on a network.

| Endpoint | Purpose |
|----------|---------|
| `GET /health` | Health check |
| `POST /students/validate` | Validate and normalise `{"name": "...", "phone": "..."}` |
| `GET /reports/outreach` | Counts and records from the `outreach` table |
| `POST /reports/outreach/resolve` | `{"action": "sent"}` or `{"action": "unsent"}` for all Pending rows |

Run the tests:

```
python -m unittest test_outreach_api -v
```

## Single recipient tool (`students_auto.py`)

1. Open the project folder in PowerShell.
2. Run `py students_auto.py`. If the Python launcher is unavailable, try `python students_auto.py`.
3. Enter the student name and WhatsApp number. Use 10 digits for an Indian mobile number, or include the country code with a leading plus sign.
4. The script sets the application deadline to tomorrow and opens the prefilled draft in your default browser. If prompted, continue to WhatsApp and sign in.
5. Check the recipient and message, then click Send manually.

If the browser fails to open, paste the printed link into your browser.
Edit the `MESSAGE` constant in the script to change the message text.

## Settings

Edit these constants at the top of `students_Api.py`:

| Constant | Default | Meaning |
|----------|---------|---------|
| `DAILY_LIMIT` | 30 | Maximum contacts handled per day |
| `BATCH_LIMIT` | 10 | Maximum contacts per run |
| `SEND_TIMEOUT` | 180 | Seconds to wait for you to click Send |
| `MAX_LOAD_FAILURES` | 2 | Stop after this many stuck chats in a row |
| `DEADLINE_DAYS` | 2 | The deadline in each message is the run date plus this |
| `FEE` | ₹999 | Registration fee shown in the message |
| `BROWSER_CHANNEL` | `msedge` | `"chrome"` to use Chrome |
| `MESSAGE` | | The message template |

## Responsible use

- Only message students who have agreed to hear from you. WhatsApp limits and
  bans accounts that start many conversations with people who have not.
- If chats stop loading or a restriction notice appears, stop and wait. Do not
  retry repeatedly.
- Keep the fee, deadline and every claim in the message accurate.

## Project files

```
students_auto.py        single-recipient tool
students_Api.py       batch tool: send, retry, verify, clear and report
outreach_api.py         optional local JSON API
test_outreach_api.py    tests for phone parsing and the API
requirements.txt        dependencies
```

## Privacy

Student names, phone numbers, the database, screenshots and the WhatsApp login
session are git-ignored. Never commit them, and keep the repository private.
