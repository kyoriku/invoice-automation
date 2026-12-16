# Invoice Automation

Python CLI tool for automating bi-weekly invoice generation from schedule emails

**Tech Stack:** Python, Gmail IMAP/SMTP, Google Sheets API, Google Drive API, OAuth2

**Key Features:** Email parsing • Auto hour calculation • Google Sheets integration • PDF/Excel export • Email delivery • Shift review and editing • Tax summaries

**Why I built it:** Reduced invoicing time by ~80%. Replaced manual process of copying shifts, calculating hours, updating spreadsheets, exporting files, and sending emails.

![Invoice Automation System](assets/banner.webp)

<details>
<summary><b>Built With</b></summary>

[![Python](https://img.shields.io/badge/Python-3776AB.svg?style=for-the-badge&logo=Python&logoColor=white)](https://www.python.org/)
[![Google Sheets](https://img.shields.io/badge/Google%20Sheets-34A853.svg?style=for-the-badge&logo=Google-Sheets&logoColor=white)](https://developers.google.com/sheets/api)
[![Gmail](https://img.shields.io/badge/Gmail%20IMAP%2FSMTP-EA4335.svg?style=for-the-badge&logo=Gmail&logoColor=white)](https://developers.google.com/gmail/imap/imap-smtp)

</details>

## Technical Details

**Email Processing**
- IMAP connection to Gmail; every unread Homebase schedule email is processed, oldest first
- Emails are fetched without marking them read, and marked read only after their shifts are saved
- One parser reads the email's visible text rather than its markup, so plain-text emails, the older HTML layout and the November 2026 redesign all work the same way
- Open shifts on offer are never counted; an email that yields no shifts is saved locally for a look at what changed

**Pay Periods**
- Configurable bi-weekly pay periods; each shift files into the period its own date falls in
- Each week counts toward its period once, so a re-sent or updated schedule is safe to process again
- Deleted shifts stay deleted when an email is read again
- Dates resolve correctly across New Year's
- A period is ready to invoice once both weeks are in and its last shift has ended; force complete covers holidays and closures

**Invoice Generation**
- Template copied via the Google Drive API and filled with one Google Sheets batch update
- Hours calculated from shift times, with manual hours and per-shift rate overrides
- Money calculated to the cent with `Decimal` and half-up rounding, HST (13%) included; a shift with unreadable times blocks the invoice instead of billing a guess
- Sequential invoice numbering; the rate used is saved with each invoiced period, so a raise doesn't change past invoices

**Data Safety**
- JSON storage for shifts and the invoice counter
- Saves go to a temporary file that replaces the original only once fully written, so a failed save leaves the old file intact
- A data file that can't be read stops the script instead of being overwritten
- Data from older versions is upgraded once at startup, with a backup of the original

**Export & Delivery**
- PDF and Excel export with custom formatting
- SMTP email with both attachments
- Interactive CLI: every invoice's shifts are shown for review and editing, and nothing is emailed without confirmation
- Tax summary of invoiced income and HST by year

## Setup

1. Create a virtual environment and install the dependencies:
   ```bash
   python -m venv venv
   source venv/bin/activate
   pip install -r requirements.txt
   ```
2. Copy `.env.example` to `.env` and fill it in. `GMAIL_PASSWORD` is a Gmail app password, and `SPREADSHEET_ID` is the invoice template's Google Sheets ID.
3. Create an OAuth client (Desktop app) in Google Cloud with the Sheets and Drive APIs enabled, and save it as `credentials.json`. The first run opens a browser to sign in and saves `token.json`.
4. Run it:
   ```bash
   python invoice.py
   ```

`.env`, `credentials.json`, `token.json` and the data files are gitignored.

## Demo

https://github.com/user-attachments/assets/487b60f2-390f-4f1c-8f61-746f908efb38

```bash
python demo.py
```

Runs the real menu on four sample schedule emails in `demo/emails`, for a made-up person and company. No `.env`, `credentials.json`, Gmail login or Google account is needed, only the dependencies from step 1. Gmail and Google Sheets are swapped for local stand-ins (`src/demo.py`), so `invoice.py` runs unchanged. Shifts and the invoice counter go in a temporary folder that's deleted on exit, the filled invoice sheet is shown and saved to `demo/output` as a CSV, and nothing is emailed. Pick option 1 to process the emails, then 5 and 6 to see the pay periods and the tax summary.

## Testing

```bash
python tests/test.py
```

20 tests covering email parsing, pay periods, totals, data file protection, failed saves, the invoice sheet layout and demo mode. The first two check that `.env` is filled in; the rest use fake IMAP, Drive and Sheets clients and a temporary folder, so they never touch your real data or Google account.

## License
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg?style=for-the-badge&logo=mit)](https://opensource.org/licenses/MIT)

This project is licensed under the [MIT](https://opensource.org/licenses/MIT) license.

## Questions
For questions, email me at devkyoriku@gmail.com.
