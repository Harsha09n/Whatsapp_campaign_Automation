"""Open WhatsApp drafts one contact at a time for manual sending.

For each contact: open a fresh browser, load the draft, wait for you to click
Send, detect the send automatically, record it, close the browser, move on.
The console y/n prompt is only a fallback when a send is not detected.
"""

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
SEND_TIMEOUT = 180      # seconds to wait for you to click Send
BROWSER_CHANNEL = "msedge"   # use "chrome" if you prefer Chrome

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
        return
