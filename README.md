# WhatsApp Student Outreach

Two small tools that prepare internship outreach drafts for WhatsApp. In both,
**you check each draft and click Send yourself**.

| Tool | Use it for | Needs |
|------|------------|-------|
| `students_auto.py` | One recipient at a time, opened in your default browser | Python 3 only |
| `students_batch.py` | A list of students from Excel, with send detection and a report | Python 3, `playwright`, `openpyxl` |

## Tool 1: single recipient (`students_auto.py`)

1. Install Python 3 if needed.
2. Extract the ZIP and open the project folder in PowerShell.
3. Run `py students_auto.py`. If the Python launcher is unavailable, try `python students_auto.py`.
4. Enter the student name and WhatsApp number. Use 10 digits for an Indian mobile number, or include the country code with a leading plus sign.
5. The script sets the application deadline to tomorrow and opens the prefilled draft in your default browser. If prompted, continue to WhatsApp and sign in.
6. Check the recipient and message, then click Send manually.

If the browser fails to open, paste the printed link into your browser.
Edit the `MESSAGE` constant in the script to change the message text.

## Tool 2: batch from Excel (`students_batch.py`)

For each student, a fresh browser window opens with the draft. You click Send,
the script detects the send, records it, closes the browser and loads the next
student. Contacts that could not be confirmed stay **Pending** and are retried
on the next run.

### Setup
```
pip install -r requirements.txt
python students_batch.py --setup
```
A browser opens. Scan the QR code, wait for your chats to load, then press Enter.
It uses Microsoft Edge by default; change `BROWSER_CHANNEL` in the script to
`"chrome"` to use Chrome.

### Your Excel file
The first row of a sheet should have a name column and a phone column
(for example `Name` and `Phone Number`). Other common spellings such as
`Student Name`, `Mobile` or `WhatsApp Number` are also recognised.

### Commands
```
python students_batch.py --preview --file students.xlsx        # dry run, nothing is opened or sent
python students_batch.py --file students.xlsx                  # run a batch (Pending first)
python students_batch.py --file students.xlsx --batch 5        # smaller batch
python students_batch.py --file students.xlsx --skip-pending   # only new contacts
python students_batch.py --retry-pending                       # only Pending contacts
python students_batch.py --report --file students.xlsx         # rebuild the Excel report
python students_batch.py --resolve sent                        # mark every Pending row as sent
python students_batch.py --resolve unsent                      # delete Pending rows so they are retried
python students_batch.py --file students.xlsx --debug          # show what the send detector sees
```

### Extra tools
```
python verify_pending.py                  # open Pending chats and mark them Sent if the message is already there
python clear_failed.py [--pending]        # remove Failed (and optionally Pending) rows, with a backup
python outreach_api.py --port 8000        # local JSON API (127.0.0.1 only)
python -m unittest test_outreach_api -v   # tests
```

### Output
`Student_Outreach_Report.xlsx` lists every contact with a colour-coded status:
Sent, Pending, Failed, or To Be Sent. Keep it closed in Excel while a batch
runs. If it is locked, the script saves `Student_Outreach_Report_latest.xlsx`.

### Limits and safety
- The daily limit is 30 contacts and a run handles at most 10. Change
  `DAILY_LIMIT` and `BATCH_LIMIT` in the script.
- The application deadline in each message is the run date plus `DEADLINE_DAYS` (2).
- If chats stop loading or WhatsApp shows a restriction notice, the batch stops.
  Wait before trying again.
- Only message students who have agreed to hear from you.

## Files
- `students_auto.py`: single-recipient tool.
- `students_batch.py`: batch tool.
- `verify_pending.py`, `clear_failed.py`: maintenance tools.
- `outreach_api.py`, `test_outreach_api.py`: local API and its tests.
- `requirements.txt`: dependencies.

Student data, reports and the WhatsApp login session are git-ignored.
Never commit them.
