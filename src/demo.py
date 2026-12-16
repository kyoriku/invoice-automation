"""
Demo mode: `python demo.py` runs the real invoice.py menu on the sample emails in demo/emails,
with no .env, Gmail login or Google account. invoice.py isn't changed: its automator is swapped
for one with local stand-ins for Gmail and Google. Shifts and the invoice counter go in a
temporary folder that's deleted on exit, the invoice sheet is a local copy saved to demo/output
as a CSV, and nothing is emailed.
"""

import atexit
import csv
import glob
import os
import re
import shutil
import tempfile
from contextlib import contextmanager
from datetime import datetime
from decimal import Decimal
from email import message_from_bytes
from email.utils import parseaddr

from src.colours import CYAN, GREEN, YELLOW, RESET

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EMAILS_DIR = os.path.join(PROJECT_DIR, 'demo', 'emails')
OUTPUT_DIR = os.path.join(PROJECT_DIR, 'demo', 'output')

# Made-up details for the sample invoice: the person and the company don't exist
DEMO_SETTINGS = {
  'YOUR_NAME': 'Alex Sample',
  'RECIPIENT_NAME': 'Acme Robotics',
  'RECIPIENT_EMAIL': 'ap@acme-robotics.example',
  'GMAIL_USER': 'alex.sample@example.com',
  'HOURLY_RATE': '25.00',
  'FIRST_PAY_PERIOD_START': '2025-02-01',
}

# The demo runs as if it's Friday evening, Nov 20, 2026, after the last shift of the Nov 7-20 pay period
DEMO_NOW = datetime(2026, 11, 20, 18, 0)


def _short_path(path):
  """A path relative to the project folder, for messages"""
  return os.path.relpath(path, PROJECT_DIR)


@contextmanager
def _settings_in_env(settings):
  """Set the demo settings as environment variables while the automator is created, then put them back"""
  saved = {key: os.environ.get(key) for key in settings}
  os.environ.update(settings)
  try:
    yield
  finally:
    for key, value in saved.items():
      if value is None:
        os.environ.pop(key, None)
      else:
        os.environ[key] = value


class DemoMailbox:
  """Stands in for the Gmail IMAP connection: every .eml file in demo/emails is an unread email, oldest first by name"""

  def __init__(self, emails_dir):
    self.messages = {}
    for uid, path in enumerate(sorted(glob.glob(os.path.join(emails_dir, '*.eml'))), start=1):
      with open(path, 'rb') as f:
        raw = f.read()
      message = message_from_bytes(raw)
      self.messages[uid] = {
        'raw': raw,
        'from': parseaddr(message.get('From', ''))[1].lower(),
        'subject': str(message.get('Subject', '')).lower(),
        'seen': False,
      }

  def select(self, mailbox):
    return 'OK', [str(len(self.messages)).encode()]

  def uid(self, command, *args):
    command = command.lower()
    if command == 'search':
      criteria = args[-1]
      sender = re.search(r'FROM "([^"]+)"', criteria)
      subject = re.search(r'SUBJECT "([^"]+)"', criteria)
      unread_only = criteria.startswith('UNSEEN')
      uids = [uid for uid, message in self.messages.items()
              if (not sender or sender.group(1).lower() in message['from'])
              and (not subject or subject.group(1).lower() in message['subject'])
              and not (unread_only and message['seen'])]
      return 'OK', [' '.join(str(uid) for uid in sorted(uids)).encode()]
    if command == 'fetch':
      uid = int(args[0])
      raw = self.messages[uid]['raw']
      return 'OK', [(f'{uid} (UID {uid} BODY[] {{{len(raw)}}}'.encode(), raw), b')']
    if command == 'store':
      self.messages[int(args[0])]['seen'] = True
      return 'OK', [b'']
    return 'NO', [b'']

  def close(self):
    pass

  def logout(self):
    pass


class _Request:
  """A finished Google API request: execute() returns its result"""

  def __init__(self, result):
    self._result = result

  def execute(self):
    return self._result


class DemoDrive:
  """Stands in for the Drive API: copying the template gives a new local sheet ID"""

  def __init__(self):
    self.copies = []

  def files(self):
    return self

  def copy(self, fileId, body):
    new_id = f"demo-sheet-{len(self.copies) + 1}"
    self.copies.append({'id': new_id, 'name': body.get('name'), 'template': fileId})
    return _Request({'id': new_id})


class DemoSheets:
  """Stands in for the Sheets API: batch updates are kept in memory, cell by cell"""

  def __init__(self):
    self.sheets = {}

  def spreadsheets(self):
    return self

  def values(self):
    return self

  def batchUpdate(self, spreadsheetId, body):
    cells = self.sheets.setdefault(spreadsheetId, {})
    for update in body.get('data', []):
      cells[update['range']] = update['values'][0][0]
    return _Request({'totalUpdatedCells': len(body.get('data', []))})

  def cells(self, spreadsheet_id):
    return self.sheets.get(spreadsheet_id, {})


def _money(value):
  return f"${Decimal(str(value)):,.2f}"


def make_demo_automator(base_class, data_dir=None, output_dir=OUTPUT_DIR, emails_dir=EMAILS_DIR):
  """Build the automator for demo mode. `base_class` is BiWeeklyInvoiceAutomator, passed in so this
  module doesn't import invoice.py when it loads. Without a data_dir, a temporary one is made and
  deleted on exit."""

  class DemoInvoiceAutomator(base_class):
    def now(self):
      return DEMO_NOW

    def authenticate_gmail(self, email_address, password):
      print(f"{YELLOW}Demo mode: reading the sample emails in {_short_path(emails_dir)} instead of Gmail{RESET}")
      return DemoMailbox(emails_dir)

    def authenticate_google_sheets(self):
      return self.demo_sheets, self.demo_drive

    def invoice_sheet_rows(self, cells):
      """The 14 day rows of the filled invoice sheet: date, start, end, hours, rate, amount"""
      columns = (self.DATE_COLUMN, self.START_TIME_COLUMN, self.END_TIME_COLUMN,
                 self.HOURS_COLUMN, self.RATE_COLUMN, self.AMOUNT_COLUMN)
      return [[cells.get(f"{column}{row}", '') for column in columns]
              for row in range(self.INVOICE_START_ROW, self.INVOICE_START_ROW + self.PAY_PERIOD_LENGTH_DAYS)]

    def export_and_send_invoice(self, spreadsheet_id, pay_period, invoice_number, recipient_email, gmail_user, gmail_password):
      """Demo stand-in for the PDF/Excel export and email: shows the filled sheet, saves it as a CSV, sends nothing"""
      cells = self.demo_sheets.cells(spreadsheet_id)
      rows = self.invoice_sheet_rows(cells)
      total_hours = sum(float(hours) for _, _, _, hours, _, _ in rows if hours != '')

      print("\n" + "="*50)
      print(f"{CYAN}INVOICE SHEET (local copy of the template){RESET}")
      print("="*50)
      print(f"{cells.get(self.INVOICE_NUMBER_CELL, '')}    {cells.get(self.INVOICE_DATE_CELL, '')}")
      print(f"From: {self.YOUR_NAME}    Bill to: {self.RECIPIENT_NAME}")
      print("-"*50)
      print(f"{'Date':<8}{'Start':>7}{'End':>7}{'Hours':>7}{'Rate':>9}{'Amount':>11}")
      for day, start, end, hours, rate, amount in rows:
        if hours == '':
          print(f"{day:<8}")
          continue
        print(f"{day:<8}{start:>7}{end:>7}{float(hours):>7.2f}{_money(rate):>9}{_money(amount):>11}")
      print("-"*50)
      print(f"{'Total hours:':<14}{total_hours:>10.2f}")
      print(f"{'Subtotal:':<14}{_money(cells.get(self.SUBTOTAL_CELL, 0)):>10}")
      print(f"{'HST (13%):':<14}{_money(cells.get(self.HST_CELL, 0)):>10}")
      print(f"{GREEN}{'Total:':<14}{_money(cells.get(self.TOTAL_CELL, 0)):>10}{RESET}")

      # Save the sheet as a CSV so there's something to open
      os.makedirs(output_dir, exist_ok=True)
      csv_path = os.path.join(output_dir, f"{self.YOUR_NAME} Invoice {pay_period['end'].strftime('%Y_%m_%d')}.csv")
      with open(csv_path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow([cells.get(self.INVOICE_NUMBER_CELL, ''), cells.get(self.INVOICE_DATE_CELL, '')])
        writer.writerow(['From', self.YOUR_NAME, 'Bill to', self.RECIPIENT_NAME])
        writer.writerow(['Date', 'Start', 'End', 'Hours', 'Rate', 'Amount'])
        writer.writerows(rows)
        writer.writerow(['Total hours', round(total_hours, 2)])
        writer.writerow(['Subtotal', cells.get(self.SUBTOTAL_CELL, '')])
        writer.writerow(['HST (13%)', cells.get(self.HST_CELL, '')])
        writer.writerow(['Total', cells.get(self.TOTAL_CELL, '')])

      print("\n" + "="*50)
      print(f"{CYAN}READY TO SEND INVOICE EMAIL{RESET}")
      print("="*50)
      print(f"Invoice #: {invoice_number}")
      print(f"Pay Period: {self.format_period_display(pay_period['start'], pay_period['end'])}")
      print(f"Recipient: {recipient_email}")
      print(f"Sheet saved as: {_short_path(csv_path)}")
      print("="*50)

      if self.get_user_confirmation("Send invoice email now?", default="y"):
        print(f"{YELLOW}Demo mode: no email sent. A real run exports the sheet as PDF and Excel{RESET}")
        print(f"{YELLOW}and emails both files to {recipient_email}.{RESET}")
      else:
        print(f"{YELLOW}Email sending cancelled by user{RESET}")
      return True

  if data_dir is None:
    data_dir = tempfile.mkdtemp(prefix='invoice-demo-')
    atexit.register(shutil.rmtree, data_dir, ignore_errors=True)

  with _settings_in_env(DEMO_SETTINGS):
    automator = DemoInvoiceAutomator()
  automator.YOUR_NAME = DEMO_SETTINGS['YOUR_NAME']
  automator.RECIPIENT_NAME = DEMO_SETTINGS['RECIPIENT_NAME']
  automator.SHIFTS_DATA_FILE = os.path.join(data_dir, 'shifts_data.json')
  automator.INVOICE_COUNTER_FILE = os.path.join(data_dir, 'invoice_counter.json')
  automator.UNPARSED_EMAIL_FILE = os.path.join(data_dir, 'last_unparsed_email.html')
  automator.demo_sheets = DemoSheets()
  automator.demo_drive = DemoDrive()
  return automator


def main(data_dir=None, output_dir=OUTPUT_DIR, emails_dir=EMAILS_DIR):
  """Run invoice.py's own menu with the demo automator swapped in. Returns the automator it used."""
  # invoice.py checks these before showing the menu. load_dotenv() doesn't override variables
  # that are already set, so a real .env can't leak into the demo.
  settings = dict(DEMO_SETTINGS, GMAIL_PASSWORD='not-used-in-demo', SPREADSHEET_ID='demo-template')
  used = []
  with _settings_in_env(settings):
    import invoice
    real_class = invoice.BiWeeklyInvoiceAutomator

    def demo_automator():
      automator = make_demo_automator(real_class, data_dir, output_dir, emails_dir)
      used.append(automator)
      return automator

    print(f"{YELLOW}Demo mode: sample emails, a temporary data folder and no Google account. Nothing real is read or sent.{RESET}")
    invoice.BiWeeklyInvoiceAutomator = demo_automator
    try:
      invoice.main_menu()
    finally:
      invoice.BiWeeklyInvoiceAutomator = real_class
  return used[0] if used else None
