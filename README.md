# WhatsApp Student Outreach

Two Python tools for preparing internship outreach drafts in WhatsApp. In both tools, **you review the recipient and message, then click Send yourself**.

| Script | Purpose | Requirements |
|---|---|---|
| `students_auto.py` | Prepare a draft for one recipient in your default browser | Python 3 |
| `students_Api.py` | Read contacts from Excel, detect manual sends, and generate an outreach report | Python 3, Playwright, openpyxl, Microsoft Edge |

## Single recipient

Open PowerShell in the project folder and run:

```powershell
py .\students_auto.py
```

Enter the student's name and WhatsApp number. Use a 10-digit Indian mobile number or an international number with a leading `+`. The script sets the application deadline to tomorrow and opens the draft in your default browser. If the browser fails to open, paste the printed link into your browser.

Edit `MESSAGE` in the script to change the outreach text.

## Batch outreach from Excel

### Setup

```powershell
py -m pip install -r requirements.txt
py .\students_Api.py --setup
```

Scan the WhatsApp Web QR code, wait for your chats to load, and press Enter in PowerShell. The batch uses Microsoft Edge by default. To use Chrome, set `BROWSER_CHANNEL` to `"chrome"`.

### Prepare the workbook

Use one student per row with `Name` and `Phone Number` columns. The script also accepts common headers such as `Student Name`, `Mobile`, and `WhatsApp Number`. Format the phone column as **Text** to preserve a leading `+`.

### Preview and run

```powershell
py .\students_Api.py --preview --file students.xlsx
py .\students_Api.py --file students.xlsx
py .\students_Api.py --file students.xlsx --batch 5
```

The preview lists eligible contacts and shows a sample message. During a batch, the script opens one draft at a time. After you click **Send**, it checks for the outgoing message and updates the report. A send it cannot confirm stays **Pending**.

### Manage pending contacts and reports

| Command | What it does |
|---|---|
| `py .\students_Api.py --file students.xlsx --skip-pending` | Process new contacts only |
| `py .\students_Api.py --retry-pending` | Process pending contacts only |
| `py .\students_Api.py --report --file students.xlsx` | Rebuild the Excel report |
| `py .\students_Api.py --resolve sent` | Mark every pending record as sent |
| `py .\students_Api.py --resolve unsent` | Remove pending records from the tracking log so they become eligible again |
| `py .\students_Api.py --file students.xlsx --debug` | Show send detection details |

Check the corresponding WhatsApp chats before using either `--resolve` command. Both apply to **every** pending record.

### Report and limits

`Student_Outreach_Report.xlsx` shows each contact's status: **Sent**, **Pending**, **Failed**, or **To Be Sent**. If Excel has the report open, the script tries to save `Student_Outreach_Report_latest.xlsx` instead.

- The default limits are 10 contacts per run and 30 per day.
- The batch application deadline defaults to the run date plus two days.
- If chats repeatedly fail to load or WhatsApp shows a restriction notice, the batch stops.
- Only contact students who have agreed to receive outreach.

## Maintenance and API testing

| Command | What it does |
|---|---|
| `py .\verify_pending.py` | Check pending chats and record messages already sent |
| `py .\clear_failed.py` | Back up and remove failed records |
| `py .\clear_failed.py --pending` | Include pending records in the cleanup |
| `py .\outreach_api.py --port 8000` | Start the local JSON API on `127.0.0.1:8000` |
| `py -m unittest test_outreach_api -v` | Run the API tests |

## GitHub

Keep student workbooks, generated reports, the tracking database, and the WhatsApp browser session on your computer. Check `git diff --cached --name-only` before committing to make sure only project source files are staged.
