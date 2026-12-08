"""
Invoice Automation Script for Bi-Weekly Invoicing from Weekly Schedules
Handles email parsing, data storage, automatic invoice numbering, and bi-weekly invoice generation
"""

import sys
import os
from dotenv import load_dotenv
from src.colours import GREEN, RED, YELLOW, CYAN, RESET

# Message colours: red = something failed or was rejected, yellow = worth noticing,
# green = done, cyan = section headers. Leading blank lines stay outside the colour.
def _coloured(colour, message):
  text = str(message)
  stripped = text.lstrip("\n")
  return "\n" * (len(text) - len(stripped)) + f"{colour}{stripped}{RESET}"

def print_error(message):
  print(_coloured(RED, message))

def print_warning(message):
  print(_coloured(YELLOW, message))

def print_success(message):
  print(_coloured(GREEN, message))

def print_header(title):
  print(_coloured(CYAN, title))

# Load environment variables from .env file
load_dotenv()

print_success(f"Gmail user loaded: {os.getenv('GMAIL_USER')}")
print_success(f"Recipient loaded: {os.getenv('RECIPIENT_EMAIL')}")

# Check if we're in a virtual environment
def check_environment():
  if not hasattr(sys, 'real_prefix') and not (hasattr(sys, 'base_prefix') and sys.base_prefix != sys.prefix):
    print_warning("Warning: You don't appear to be in a virtual environment.")
    print("   Consider running: python -m venv venv && source venv/bin/activate (Linux/Mac) or venv\\Scripts\\activate (Windows)")
    response = input("Continue anyway? (y/n): ")
    if response.lower() != 'y':
      sys.exit(1)

# Check for required files
def check_required_files():
  required_files = ['credentials.json']
  missing_files = [f for f in required_files if not os.path.exists(f)]

  if missing_files:
    print_error("Missing required files:")
    for file in missing_files:
      print(f"   - {file}")
    print("\nPlease follow the setup instructions to add these files.")
    return False
  return True

# Import necessary libraries
import imaplib
import email
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import smtplib
import re
import html
import json
import shutil
import tempfile
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP

try:
  from googleapiclient.discovery import build
  from google.auth.transport.requests import Request
  from google.oauth2.credentials import Credentials
  from google_auth_oauthlib.flow import InstalledAppFlow
  import requests
  print_success("All Google API libraries imported successfully")
except ImportError as e:
  print_error(f"Missing required library: {e}")
  print("Run: pip install google-api-python-client google-auth-httplib2 google-auth-oauthlib requests")
  sys.exit(1)

# Custom JSON encoder to handle datetime/date objects
class DateTimeEncoder(json.JSONEncoder):
  def default(self, obj):
    if isinstance(obj, (datetime, date)):
      return obj.isoformat()
    return super().default(obj)

# Raised when a data file exists but can't be read, so the script stops instead of overwriting it
class DataFileError(Exception):
  pass

# Typed times: 8:00am, 8:00 am, 8am, 08:00PM, 12:00 p.m.
TIME_INPUT_PATTERN = re.compile(r'^(\d{1,2})(?::(\d{2}))?\s*([ap])\.?\s*m\.?$', re.IGNORECASE)
# Typed dates: MM/DD or MM/DD/YYYY
DATE_INPUT_PATTERN = re.compile(r'^(\d{1,2})/(\d{1,2})(?:/(\d{4}))?$')
# Shift dates saved by older versions of this script (no year)
LEGACY_DATE_PATTERN = re.compile(r'^(\d{1,2})/(\d{1,2})$')
# Homebase sender addresses (new, then old)
HOMEBASE_SENDERS = ('noreply@joinhomebase.com', 'no-reply@joinhomebase.com')

# Schedule emails list each shift as a day ('Mon Nov 23' or 'Monday 07/21') followed by its time ('08:00AM-03:00PM')
_DAY_LABEL = (r'(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*\.?,?\s+'
              r'(?:(?P<month>jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+(?P<day>\d{1,2})'
              r'|(?P<numeric>\d{1,2}/\d{1,2}))')
_TIME_RANGE = (r'(?P<start>\d{1,2}:\d{2})\s*(?P<start_ampm>[ap])\.?m\.?\s*(?:-|\u2013|\u2014|to)\s*'
               r'(?P<end>\d{1,2}:\d{2})\s*(?P<end_ampm>[ap])\.?m\.?')
SHIFT_DAY_LINE = re.compile(rf'^{_DAY_LABEL}$', re.IGNORECASE)
SHIFT_DAY_AND_TIME_LINE = re.compile(rf'^{_DAY_LABEL}\W*{_TIME_RANGE}', re.IGNORECASE)
SHIFT_TIME = re.compile(_TIME_RANGE, re.IGNORECASE)
MONTH_NUMBERS = {'jan': 1, 'feb': 2, 'mar': 3, 'apr': 4, 'may': 5, 'jun': 6,
                 'jul': 7, 'aug': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dec': 12}
# Where the open shifts on offer start - nothing from there on is counted as your shifts
OPEN_SHIFT_PHRASES = ('want some extra hours', 'need extra hours', 'available open shift',
                      'here is an available', 'claim open shift', 'sign in to trade shifts')

def to_cents(amount):
  """Round a money amount to the cent, half up like a calculator (34.125 -> 34.13)"""
  return Decimal(str(amount)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)

# Class to handle all invoice automation tasks
class BiWeeklyInvoiceAutomator:
  def __init__(self):
    # Gmail IMAP settings
    self.GMAIL_IMAP = "imap.gmail.com"
    self.GMAIL_SMTP = "smtp.gmail.com"

    # Google Sheets API scopes
    self.SCOPES = [
      'https://www.googleapis.com/auth/spreadsheets',
      'https://www.googleapis.com/auth/drive'
    ]

    # Your personal info - load from environment
    hourly_rate = os.getenv('HOURLY_RATE')
    if not hourly_rate:
      print_error("HOURLY_RATE not set in .env file")
      sys.exit(1)

    self.HOURLY_RATE = float(hourly_rate)
    self.HST_RATE = 0.13
    self.YOUR_NAME = os.getenv('YOUR_NAME', 'Your Name')
    self.RECIPIENT_NAME = os.getenv('RECIPIENT_NAME', 'Recipient')

    # Pay period pattern (starts on Saturdays, bi-weekly)
    pay_period_start = os.getenv('FIRST_PAY_PERIOD_START')
    if not pay_period_start:
      print_error("FIRST_PAY_PERIOD_START not set in .env file")
      sys.exit(1)

    try:
      self.FIRST_PAY_PERIOD_START = datetime.strptime(pay_period_start, '%Y-%m-%d')
    except ValueError:
      print_error("FIRST_PAY_PERIOD_START must be in YYYY-MM-DD format (e.g., 2025-02-01)")
      sys.exit(1)
    self.PAY_PERIOD_LENGTH_DAYS = 14  # Bi-weekly

    # Spreadsheet layout constants
    self.INVOICE_START_ROW = 13
    self.INVOICE_NUMBER_CELL = 'G3'
    self.INVOICE_DATE_CELL = 'G4'
    self.DATE_COLUMN = 'B'
    self.START_TIME_COLUMN = 'C'
    self.END_TIME_COLUMN = 'D'
    self.HOURS_COLUMN = 'E'
    self.RATE_COLUMN = 'F'
    self.AMOUNT_COLUMN = 'G'
    # Total Hours (C27, merged C27:E27) is the template's own =SUM(E13:E26), so it isn't written
    self.SUBTOTAL_CELL = 'G27'
    self.HST_CELL = 'G28'
    self.TOTAL_CELL = 'G30'

    # Data storage files
    self.SHIFTS_DATA_FILE = "shifts_data.json"
    self.INVOICE_COUNTER_FILE = "invoice_counter.json"
    self.UNPARSED_EMAIL_FILE = "last_unparsed_email.html"  # copy of the last email the parser couldn't read

    # Google credentials and API clients are created on first use and reused for the rest of the run
    self._google_creds = None
    self._google_services = None
    self._google_services_creds = None

  # ------------------------------------------------------------------
  # Dates and display helpers
  # ------------------------------------------------------------------
  def now(self):
    """Current date and time (a method so tests can pretend it's a different moment)"""
    return datetime.now()

  def today(self):
    """Today's date"""
    return self.now().date()

  def to_date(self, value):
    """Return a date from a date, a datetime, or an ISO string like '2026-11-09' or '2026-11-09T00:00:00'"""
    if isinstance(value, datetime):
      return value.date()
    if isinstance(value, date):
      return value
    return date.fromisoformat(str(value)[:10])

  def resolve_date(self, text, reference=None):
    """Turn a typed 'MM/DD' or 'MM/DD/YYYY' into a date.
    Without a year, picks whichever year puts the date closest to the reference day (today by default),
    so 12/29 typed in January means last December and 01/02 typed in December means next January."""
    match = DATE_INPUT_PATTERN.match((text or '').strip())
    if not match:
      raise ValueError(f"'{text}' isn't a valid date (use MM/DD or MM/DD/YYYY)")
    month, day = int(match.group(1)), int(match.group(2))
    reference = self.to_date(reference) if reference else self.today()
    if match.group(3):
      years = [int(match.group(3))]
    else:
      years = [reference.year - 1, reference.year, reference.year + 1]
    candidates = []
    for year in years:
      try:
        candidates.append(date(year, month, day))
      except ValueError:
        pass  # e.g. 02/29 outside a leap year
    if not candidates:
      raise ValueError(f"'{text}' isn't a valid date")
    return min(candidates, key=lambda d: abs((d - reference).days))

  def week_start(self, day):
    """Monday of the week containing `day` (Homebase schedules run Monday to Sunday)"""
    return day - timedelta(days=day.weekday())

  def format_shift_date(self, value):
    """Shift dates are shown as MM/DD everywhere, same as before"""
    return self.to_date(value).strftime('%m/%d')

  def period_dates(self, period_info):
    """Return (start, end) of a pay period as dates"""
    return self.to_date(period_info['start']), self.to_date(period_info['end'])

  def format_period_dates(self, period_info):
    """Format period start and end dates consistently"""
    start_date = period_info.get('start', 'Unknown')
    end_date = period_info.get('end', 'Unknown')

    # Handle unknown dates
    if start_date == 'Unknown' or end_date == 'Unknown':
      return str(start_date), str(end_date)

    try:
      start_date = self.to_date(start_date)
      end_date = self.to_date(end_date)
    except (ValueError, TypeError):
      return str(start_date), str(end_date)

    # Format dates
    start_str = f"{start_date.strftime('%B')} {start_date.day}, {start_date.year}"
    end_str = f"{end_date.strftime('%B')} {end_date.day}, {end_date.year}"

    return start_str, end_str

  def convert_period_dates_to_datetime(self, period_info):
    """Return a copy of period_info with start/end as datetime objects (the stored data isn't modified)"""
    converted = dict(period_info)
    for field in ('start', 'end'):
      if isinstance(converted.get(field), str):
        converted[field] = datetime.fromisoformat(converted[field])
    return converted

  def format_period_display(self, start_date, end_date):
    """Format pay period for console display"""
    if start_date.year == end_date.year:
        return f"{start_date.strftime('%B %d')} - {end_date.strftime('%B %d, %Y')}"
    else:
        return f"{start_date.strftime('%B %d, %Y')} - {end_date.strftime('%B %d, %Y')}"

  def select_period_from_list(self, periods_dict, prompt_message="Select period"):
    """Let user select a period from a dictionary of periods"""
    if len(periods_dict) == 1:
      # Only one period, return it directly
      period_key = list(periods_dict.keys())[0]
      return period_key, periods_dict[period_key]

    # Multiple periods - let user choose
    print(f"\n{prompt_message}:")
    period_list = list(periods_dict.items())

    for i, (key, data) in enumerate(period_list, 1):
      period_info = data['period_info']
      start_str, end_str = self.format_period_dates(period_info)

      # Simplify if same year
      current_year = str(datetime.now().year)
      if start_str.endswith(current_year) and end_str.endswith(current_year):
        start_parts = start_str.rsplit(', ', 1)
        end_parts = end_str.rsplit(', ', 1)
        date_range = f"{start_parts[0]} to {end_parts[0]}, {end_parts[1]}"
      else:
        date_range = f"{start_str} to {end_str}"

      print(f"{i}. {date_range}")

    try:
      selection = int(input(f"\nSelect period (1-{len(period_list)}): ")) - 1
      if 0 <= selection < len(period_list):
        return period_list[selection]
      else:
        print_error("Invalid selection")
        return None, None
    except ValueError:
      print_error("Invalid input")
      return None, None

  # ------------------------------------------------------------------
  # Data files
  # ------------------------------------------------------------------
  def _read_json_file(self, path, description):
    """Read a JSON data file. Raises DataFileError (instead of returning a default) if it can't be read."""
    try:
      with open(path, 'r', encoding='utf-8') as f:
        return json.load(f)
    except (json.JSONDecodeError, UnicodeDecodeError, OSError) as e:
      raise DataFileError(
        f"Could not read {description} ({path}): {e}\n"
        "Nothing was changed. Fix the file or restore it from a backup, then run the script again."
      )

  def _write_json_atomic(self, path, data):
    """Write JSON to a temp file next to `path`, then swap it in.
    If anything fails part-way, the original file is left untouched."""
    directory = os.path.dirname(os.path.abspath(path))
    fd, temp_path = tempfile.mkstemp(dir=directory, prefix=f".{os.path.basename(path)}.", suffix=".tmp")
    try:
      with os.fdopen(fd, 'w', encoding='utf-8') as f:
        json.dump(data, f, indent=2, cls=DateTimeEncoder)
        f.flush()
        os.fsync(f.fileno())
      if os.path.exists(path):
        shutil.copymode(path, temp_path)  # keep the original file's permissions
      os.replace(temp_path, path)
    except BaseException:
      try:
        os.remove(temp_path)
      except OSError:
        pass
      raise

  def load_shifts_data(self):
    """Load stored shifts data from file.
    Raises DataFileError if the file exists but can't be read, rather than starting from an
    empty dict and wiping your history on the next save."""
    if not os.path.exists(self.SHIFTS_DATA_FILE):
      return {}
    data = self._read_json_file(self.SHIFTS_DATA_FILE, "shifts data")
    if not isinstance(data, dict):
      raise DataFileError(f"{self.SHIFTS_DATA_FILE} doesn't look like shifts data. Nothing was changed.")
    self.upgrade_shifts_data(data)
    return data

  def save_shifts_data(self, data):
    """Save shifts data to file"""
    try:
      self._write_json_atomic(self.SHIFTS_DATA_FILE, data)
      return True
    except Exception as e:
      print_error(f"Error saving shifts data: {e}")
      return False

  def load_invoice_counter(self):
    """Load the current invoice counter (raises DataFileError if the file exists but can't be read)"""
    if not os.path.exists(self.INVOICE_COUNTER_FILE):
      return 3
    data = self._read_json_file(self.INVOICE_COUNTER_FILE, "invoice counter")
    try:
      return int(data.get('next_invoice_number', 3))
    except (AttributeError, TypeError, ValueError):
      raise DataFileError(f"{self.INVOICE_COUNTER_FILE} doesn't contain a valid next_invoice_number. Nothing was changed.")

  def save_invoice_counter(self, invoice_number):
    """Save the next invoice counter"""
    try:
      self._write_json_atomic(self.INVOICE_COUNTER_FILE, {'next_invoice_number': invoice_number + 1})
      return True
    except Exception as e:
      print_error(f"Error saving invoice counter: {e}")
      return False

  def upgrade_shifts_data(self, data):
    """Bring data saved by older versions of the script up to date (in place). Returns True if anything changed.
    - Shift dates stored as 'MM/DD' become 'YYYY-MM-DD'. The year comes from the pay period, exactly the
      way invoices were generated before, so periods that cross into January come out right.
    - Periods that were part-way through get 'received_weeks', so a re-sent schedule for a week that
      was already counted isn't counted again."""
    changed = False
    for period_data in data.values():
      if not isinstance(period_data, dict) or not isinstance(period_data.get('shifts'), list):
        continue
      try:
        start, end = self.period_dates(period_data['period_info'])
      except (KeyError, TypeError, ValueError):
        continue

      for shift in period_data['shifts']:
        legacy = LEGACY_DATE_PATTERN.match(str(shift.get('date', '')))
        if not legacy:
          continue
        month, day = int(legacy.group(1)), int(legacy.group(2))
        try:
          shift_date = date(start.year, month, day)
          # If shift date is before period start, it's in the next year (e.g., Jan in a Dec-Jan period)
          if shift_date < start:
            shift_date = date(end.year, month, day)
        except ValueError:
          continue
        shift['date'] = shift_date.isoformat()
        changed = True

      if ('received_weeks' not in period_data and not period_data.get('complete', False)
          and period_data.get('weeks_received', 0) > 0):
        mondays = set()
        for shift in period_data['shifts']:
          try:
            monday = self.week_start(self.to_date(shift['date']))
          except (KeyError, ValueError):
            continue
          if start <= monday <= end:
            mondays.add(monday.isoformat())
        period_data['received_weeks'] = sorted(mondays)[:period_data['weeks_received']]
        changed = True
    return changed

  def migrate_shifts_file(self):
    """One-time upgrade of shifts_data.json saved by older versions of the script.
    Saves a copy of the original first. Does nothing if the file is already up to date."""
    if not os.path.exists(self.SHIFTS_DATA_FILE):
      return False
    data = self._read_json_file(self.SHIFTS_DATA_FILE, "shifts data")
    if not isinstance(data, dict):
      raise DataFileError(f"{self.SHIFTS_DATA_FILE} doesn't look like shifts data. Nothing was changed.")
    if not self.upgrade_shifts_data(data):
      return False
    root, ext = os.path.splitext(self.SHIFTS_DATA_FILE)
    backup_path = f"{root}.pre-upgrade{ext}"
    if not os.path.exists(backup_path):
      shutil.copy2(self.SHIFTS_DATA_FILE, backup_path)
    self._write_json_atomic(self.SHIFTS_DATA_FILE, data)
    print_success(f"Updated {self.SHIFTS_DATA_FILE} to the new date format (original saved as {backup_path})")
    return True

  def get_pay_period_for_date(self, date_obj):
    """Get the pay period that contains a given date (date or datetime)"""
    if not isinstance(date_obj, datetime):
      date_obj = datetime(date_obj.year, date_obj.month, date_obj.day)

    # Calculate days since first pay period start
    days_since_first = (date_obj - self.FIRST_PAY_PERIOD_START).days

    if days_since_first < 0:
      return None  # Date is before our tracking started

    # Calculate which pay period this date belongs to
    period_number = days_since_first // self.PAY_PERIOD_LENGTH_DAYS

    # Calculate the actual start and end dates for this period
    period_start = self.FIRST_PAY_PERIOD_START + timedelta(days=period_number * self.PAY_PERIOD_LENGTH_DAYS)
    period_end = period_start + timedelta(days=self.PAY_PERIOD_LENGTH_DAYS - 1)

    return {
      'start': period_start,
      'end': period_end,
      'period_number': period_number + 1,  # 1-based for display
      'period_key': f"{period_start.strftime('%Y_%m_%d')}"  # Unique identifier
    }

  def new_period_record(self, pay_period):
    """Empty record for a pay period that hasn't been stored yet"""
    return {
      'period_info': pay_period,
      'shifts': [],
      'weeks_received': 0,
      'received_weeks': [],
      'complete': False,
      'invoice_generated': False
    }

  # ------------------------------------------------------------------
  # Google / Gmail connections
  # ------------------------------------------------------------------
  def authenticate_gmail(self, email_address, password):
    """Connect to Gmail via IMAP"""
    try:
      mail = imaplib.IMAP4_SSL(self.GMAIL_IMAP)
      mail.login(email_address, password)
      return mail
    except Exception as e:
      print_error(f"Gmail authentication failed: {e}")
      return None

  def get_google_credentials(self):
    """Load, refresh or create Google credentials once, then reuse them for the rest of the run"""
    creds = self._google_creds
    if creds is None and os.path.exists('token.json'):
      creds = Credentials.from_authorized_user_file('token.json', self.SCOPES)

    if not creds or not creds.valid:
      if creds and creds.expired and creds.refresh_token:
        creds.refresh(Request())
      else:
        flow = InstalledAppFlow.from_client_secrets_file(
          'credentials.json', self.SCOPES)
        creds = flow.run_local_server(port=0)
      with open('token.json', 'w') as token:
        token.write(creds.to_json())

    self._google_creds = creds
    return creds

  def authenticate_google_sheets(self):
    """Authenticate with Google Sheets API (the clients are built once per run)"""
    creds = self.get_google_credentials()
    if self._google_services is None or self._google_services_creds is not creds:
      self._google_services = (build('sheets', 'v4', credentials=creds), build('drive', 'v3', credentials=creds))
      self._google_services_creds = creds
    return self._google_services

  # ------------------------------------------------------------------
  # Email parsing
  # ------------------------------------------------------------------
  def email_text_lines(self, email_content):
    """The email's visible text, one line per piece of text. For HTML, styles, scripts and comments
    are dropped and every tag counts as a line break, so parsing depends on what the email shows
    rather than how Homebase happens to mark it up."""
    text = email_content or ''
    if re.search(r'<(?:html|body|table|div|span|td|br|p|b)\b', text, re.IGNORECASE):
      text = re.sub(r'(?is)<(style|script|head)\b.*?</\1\s*>', '\n', text)
      text = re.sub(r'(?s)<!--.*?-->', '\n', text)
      text = re.sub(r'<[^>]*>', '\n', text)
      text = html.unescape(text)
    lines = []
    for line in text.splitlines():
      line = ' '.join(line.split())
      if line:
        lines.append(line)
    return lines

  def shift_label_date(self, day_match):
    """'MM/DD' from a matched day like 'Mon Nov 23' or 'Monday 07/21'"""
    if day_match.group('numeric'):
      month, day = day_match.group('numeric').split('/')
      return f"{int(month):02d}/{int(day):02d}"
    return f"{MONTH_NUMBERS[day_match.group('month').lower()]:02d}/{int(day_match.group('day')):02d}"

  def parse_homebase_email(self, email_content):
    """Parse Homebase schedule email and extract shift information.
    Reads the email's visible text, so the plain-text emails, the older HTML layout (<b>Mon Nov 2</b>)
    and the Nov 2026 redesign (styled spans) all work the same way: a day like 'Mon Nov 23' or
    'Monday 07/21', then its time like '08:00AM-03:00PM'. Open shifts on offer are never counted."""
    lines = self.email_text_lines(email_content)

    # Ignore the open shifts section and everything after it
    for index, line in enumerate(lines):
      if any(phrase in line.lower() for phrase in OPEN_SHIFT_PHRASES):
        lines = lines[:index]
        break

    shifts = []
    seen_dates = set()
    for index, line in enumerate(lines):
      time_match = SHIFT_DAY_AND_TIME_LINE.match(line)
      day_match = time_match or SHIFT_DAY_LINE.match(line)
      if not day_match:
        continue
      if not time_match:
        # The time is on one of the next few lines, before the next day starts
        for next_line in lines[index + 1:index + 6]:
          if SHIFT_DAY_LINE.match(next_line) or SHIFT_DAY_AND_TIME_LINE.match(next_line):
            break
          time_match = SHIFT_TIME.search(next_line)
          if time_match:
            break
      if not time_match:
        continue

      date_str = self.shift_label_date(day_match)
      start_time = self.normalize_time_input(f"{time_match.group('start')}{time_match.group('start_ampm')}m")
      end_time = self.normalize_time_input(f"{time_match.group('end')}{time_match.group('end_ampm')}m")
      if date_str in seen_dates or not start_time or not end_time:
        continue
      seen_dates.add(date_str)
      shifts.append({'date': date_str, 'start_time': start_time, 'end_time': end_time})

    print(f"Parsed {len(shifts)} shifts from email")
    return shifts

  # ------------------------------------------------------------------
  # Times, hours and money (every total in the script goes through these)
  # ------------------------------------------------------------------
  def normalize_time_input(self, time_str):
    """Return a time as '8:00am' style, or None if it isn't a valid 12-hour time"""
    match = TIME_INPUT_PATTERN.match((time_str or '').strip())
    if not match:
      return None
    hour = int(match.group(1))
    minute = int(match.group(2) or 0)
    if not (1 <= hour <= 12 and 0 <= minute <= 59):
      return None
    return f"{hour}:{minute:02d}{match.group(3).lower()}m"

  def normalize_time_display(self, time_str):
    """Remove leading zeros from time for cleaner display (08:00am -> 8:00am)"""
    if time_str and time_str[0] == '0':
        return time_str[1:]
    return time_str

  def convert_time_to_24h_simple(self, time_str):
    """Convert 12-hour format to simple 24-hour format (e.g., '8:00' not '08:00'); blank if missing"""
    normalized = self.normalize_time_input(time_str)
    if not normalized:
      return ""
    time_obj = datetime.strptime(normalized, "%I:%M%p")
    return f"{time_obj.hour}:{time_obj.minute:02d}"

  def calculate_shift_hours(self, start_time, end_time):
    """Calculate hours worked from start and end times.
    Raises ValueError for a time it can't read, instead of quietly billing a default."""
    start_normalized = self.normalize_time_input(start_time)
    end_normalized = self.normalize_time_input(end_time)
    if not start_normalized or not end_normalized:
      raise ValueError(f"Can't read shift times '{start_time}' to '{end_time}'")

    start_obj = datetime.strptime(start_normalized, "%I:%M%p")
    end_obj = datetime.strptime(end_normalized, "%I:%M%p")

    # Handle overnight shifts (though probably not applicable for your case)
    if end_obj < start_obj:
      end_obj += timedelta(days=1)

    hours = (end_obj - start_obj).total_seconds() / 3600
    return round(hours, 2)  # Round to 2 decimal places

  def has_manual_hours(self, shift):
    """True if the shift has a manual hours override"""
    return shift.get('hours') is not None

  def shift_hours(self, shift):
    """Hours for a shift: the manual override if set, otherwise calculated from its times"""
    if self.has_manual_hours(shift):
      return float(shift['hours'])
    return self.calculate_shift_hours(shift.get('start_time', ''), shift.get('end_time', ''))

  def shift_rate(self, shift, period_data=None):
    """Rate for a shift: per-shift override, then the rate saved when the period was invoiced, then HOURLY_RATE"""
    if shift.get('rate') is not None:
      return float(shift['rate'])
    if period_data and period_data.get('hourly_rate') is not None:
      return float(period_data['hourly_rate'])
    return self.HOURLY_RATE

  def line_amount(self, hours, rate):
    """Amount for one shift, rounded to the cent"""
    return to_cents(Decimal(str(hours)) * Decimal(str(rate)))

  def summarize_amounts(self, total_hours, subtotal):
    """Finish a set of totals: HST and grand total, all rounded to the cent"""
    subtotal = to_cents(subtotal)
    hst = to_cents(subtotal * Decimal(str(self.HST_RATE)))
    return {'hours': round(total_hours, 2), 'subtotal': subtotal, 'hst': hst, 'total': subtotal + hst}

  def period_totals(self, period_data):
    """Totals for a stored period. Shifts with unreadable times are skipped and counted in 'invalid'."""
    total_hours = 0.0
    subtotal = Decimal('0')
    invalid = 0
    for shift in period_data.get('shifts', []):
      try:
        hours = self.shift_hours(shift)
      except ValueError:
        invalid += 1
        continue
      total_hours += hours
      subtotal += self.line_amount(hours, self.shift_rate(shift, period_data))
    totals = self.summarize_amounts(total_hours, subtotal)
    totals['invalid'] = invalid
    return totals

  def invoice_totals(self, invoice_data):
    """Totals for the rows written to the invoice sheet"""
    total_hours = sum(row['hours'] for row in invoice_data if row['hours'])
    subtotal = sum((Decimal(str(row['amount'])) for row in invoice_data), Decimal('0'))
    return self.summarize_amounts(total_hours, subtotal)

  # ------------------------------------------------------------------
  # Shift display helpers (used by every list of shifts)
  # ------------------------------------------------------------------
  def describe_shift_times(self, shift, separator=" - "):
    """'8:00am - 3:00pm', or 'no times' for a shift entered with manual hours only"""
    start = self.normalize_time_display(shift.get('start_time') or '')
    end = self.normalize_time_display(shift.get('end_time') or '')
    if not start and not end:
      return "no times"
    return f"{start}{separator}{end}"

  def describe_shift_hours(self, shift):
    """' (7.0h calculated)', ' (7.5h manual)', or a warning if the times can't be read"""
    if self.has_manual_hours(shift):
      return f" ({float(shift['hours'])}h manual)"
    try:
      return f" ({self.shift_hours(shift)}h calculated)"
    except ValueError:
      return f" {RED}(INVALID TIME - edit this shift){RESET}"

  def describe_rate_override(self, shift):
    """' @ $50.0/hr' if the shift has its own rate, otherwise nothing"""
    if shift.get('rate') is not None:
      return f" @ ${float(shift['rate'])}/hr"
    return ""

  def format_shift_line(self, shift, separator=" - "):
    """One line describing a shift, e.g. '11/09: 8:00am - 3:00pm (7.0h calculated)'"""
    return (f"{self.format_shift_date(shift['date'])}: {self.describe_shift_times(shift, separator)}"
            f"{self.describe_shift_hours(shift)}{self.describe_rate_override(shift)}")

  def sort_shifts_by_date(self, shifts):
    """Sort shifts list chronologically by date (YYYY-MM-DD sorts correctly across years)"""
    return sorted(shifts, key=lambda s: str(s.get('date', '')))

  # ------------------------------------------------------------------
  # Storing shifts from schedule emails
  # ------------------------------------------------------------------
  def store_weekly_shifts(self, shifts):
    """Store shifts from a weekly email. Returns the pay period key if that period is now complete
    and ready to invoice, otherwise None.
    Each shift goes into the pay period its own date falls in. The email counts as one week toward
    the period containing that week's Monday, and a week that was already counted (a re-sent or
    updated schedule) isn't counted again. Dates that already have a shift are left as they are."""
    if not shifts:
      return None

    # Load existing data
    all_shifts_data = self.load_shifts_data()
    today = self.today()

    # Work out each shift's full date (handles schedules that cross into a new year)
    dated_shifts = []
    for shift in shifts:
      try:
        dated_shifts.append((self.resolve_date(shift['date'], today), shift))
      except ValueError as e:
        print_warning(f"Skipping shift: {e}")
    if not dated_shifts:
      return None
    dated_shifts.sort(key=lambda item: item[0])

    week_monday = self.week_start(dated_shifts[0][0])
    week_period = self.get_pay_period_for_date(week_monday)
    if not week_period:
      print_error(f"Could not determine pay period for date {self.format_shift_date(dated_shifts[0][0])}")
      return None
    week_key = week_period['period_key']

    # Add each new shift to its own pay period (avoid duplicates based on date)
    added_counts = {}
    skipped_periods = set()
    for shift_date, shift in dated_shifts:
      pay_period = self.get_pay_period_for_date(shift_date)
      if not pay_period:
        print_error(f"Could not determine pay period for date {self.format_shift_date(shift_date)}")
        continue
      period_key = pay_period['period_key']
      period_data = all_shifts_data.get(period_key)

      if period_data and period_data.get('invoice_generated', False):
        if period_key not in skipped_periods:
          print(f"Invoice already generated for pay period {period_key} - skipping")
          skipped_periods.add(period_key)
        continue

      if period_data is None:
        period_data = all_shifts_data[period_key] = self.new_period_record(pay_period)
      if any(s.get('date') == shift_date.isoformat() for s in period_data['shifts']):
        continue
      if shift_date.isoformat() in period_data.get('deleted_dates', []):
        print_warning(f"Skipping {self.format_shift_date(shift_date)} - you deleted that shift")
        continue

      period_data['shifts'].append(self.build_shift(shift_date, shift['start_time'], shift['end_time']))
      added_counts[period_key] = added_counts.get(period_key, 0) + 1

    for period_key, count in added_counts.items():
      all_shifts_data[period_key]['shifts'] = self.sort_shifts_by_date(all_shifts_data[period_key]['shifts'])
      print_success(f"Stored {count} new shifts for pay period {period_key}")
    if not added_counts:
      print(f"No new shifts found for pay period {week_key}")

    # Count this week toward its pay period, once
    week_data = all_shifts_data.get(week_key)
    if week_data is None:
      week_data = all_shifts_data[week_key] = self.new_period_record(week_period)
    if not week_data.get('invoice_generated', False):
      received_weeks = week_data.setdefault('received_weeks', [])
      if week_monday.isoformat() in received_weeks:
        print(f"The schedule for the week of {self.format_shift_date(week_monday)} was already counted")
      else:
        received_weeks.append(week_monday.isoformat())
        week_data['weeks_received'] = min(week_data.get('weeks_received', 0) + 1, 2)
        # Check if we have both weeks (bi-weekly period complete)
        if week_data['weeks_received'] >= 2:
          week_data['complete'] = True
      print(f"Weeks received: {week_data['weeks_received']}/2")

    if not self.save_shifts_data(all_shifts_data):
      raise DataFileError("Could not save shifts data")

    if week_data.get('invoice_generated', False):
      print("All shifts for this pay period are already stored and invoice has been generated.")
      return None
    if week_data.get('complete', False):
      return week_key
    print(f"Waiting for week {week_data['weeks_received'] + 1} of this pay period to generate invoice.")
    return None

  def mark_invoice_generated(self, period_key):
    """Mark that an invoice has been generated for this period. Returns False if it couldn't be saved."""
    all_shifts_data = self.load_shifts_data()

    if period_key in all_shifts_data:
      all_shifts_data[period_key]['invoice_generated'] = True
      all_shifts_data[period_key]['hourly_rate'] = self.HOURLY_RATE
      if not self.save_shifts_data(all_shifts_data):
        return False
      print(f"Marked invoice as generated for period {period_key}")
      return True

    return False

  # ------------------------------------------------------------------
  # When a period is ready to invoice
  # ------------------------------------------------------------------
  def shift_end_datetime(self, shift):
    """When a shift ends. A shift without a readable end time (manual hours only) counts as
    ending at midnight that night, since there's no way to know when it finished."""
    shift_date = self.to_date(shift['date'])
    start = self.normalize_time_input(shift.get('start_time'))
    end = self.normalize_time_input(shift.get('end_time'))
    if not end:
      return datetime(shift_date.year, shift_date.month, shift_date.day) + timedelta(days=1)
    end_moment = datetime.strptime(f"{shift_date.isoformat()} {end}", "%Y-%m-%d %I:%M%p")
    if start and end_moment < datetime.strptime(f"{shift_date.isoformat()} {start}", "%Y-%m-%d %I:%M%p"):
      end_moment += timedelta(days=1)  # Overnight shift
    return end_moment

  def last_shift_end(self, period_data):
    """When the period's last shift ends, or None if it has no shifts"""
    ends = []
    for shift in period_data.get('shifts', []):
      try:
        ends.append(self.shift_end_datetime(shift))
      except (KeyError, ValueError):
        continue
    return max(ends) if ends else None

  def format_moment(self, moment):
    """'Fri Nov 20 at 3:00pm'"""
    hour = moment.hour % 12 or 12
    suffix = 'am' if moment.hour < 12 else 'pm'
    return f"{moment.strftime('%a %b')} {moment.day} at {hour}:{moment.minute:02d}{suffix}"

  def invoice_readiness(self, period_data, now=None):
    """Return (ready, status) for a pay period.
    Ready once both weeks' schedules are in AND the last shift has ended, so it can go out on the
    Friday as soon as you're done. Force completing makes it ready right away.
    Both weeks have to be in first: until then the script can't tell which shift is the last one,
    and week 1's Friday would look like the end of the period."""
    if period_data.get('invoice_generated', False):
      return False, "Invoice Generated"
    if period_data.get('forced', False):
      return True, "Ready to invoice (force completed)"
    if not period_data.get('complete', False):
      return False, f"Incomplete ({period_data.get('weeks_received', 0)}/2 weeks)"
    last_end = self.last_shift_end(period_data)
    if last_end is None or (now or self.now()) >= last_end:
      return True, "Ready to invoice"
    return False, f"Ready to invoice after {self.format_moment(last_end)}"

  def get_ready_periods(self):
    """Pay periods that are ready to invoice"""
    return {
      period_key: period_data
      for period_key, period_data in self.load_shifts_data().items()
      if isinstance(period_data, dict) and self.invoice_readiness(period_data)[0]
    }

  def print_waiting_periods(self):
    """For periods that have both weeks in but aren't ready yet, say when they will be"""
    for period_key, period_data in sorted(self.load_shifts_data().items()):
      if not isinstance(period_data, dict) or not period_data.get('complete', False):
        continue
      ready, status = self.invoice_readiness(period_data)
      if not ready and not period_data.get('invoice_generated', False):
        start_str, end_str = self.format_period_dates(period_data['period_info'])
        print(f"Pay period {start_str} to {end_str}: {status}")

  def format_period_range(self, period_info):
    """'November 7 to November 20, 2026' (both years shown if the period crosses New Year's)"""
    start, end = self.period_dates(period_info)
    if start.year == end.year:
      return f"{start.strftime('%B')} {start.day} to {end.strftime('%B')} {end.day}, {end.year}"
    return f"{start.strftime('%B')} {start.day}, {start.year} to {end.strftime('%B')} {end.day}, {end.year}"

  def print_ready_reminder(self):
    """Shown above the main menu: one line per pay period that's ready to invoice"""
    try:
      ready_periods = self.get_ready_periods()
    except DataFileError as e:
      print_error(e)
      return
    for period_key in sorted(ready_periods):
      print_success(f"Ready to invoice: {self.format_period_range(ready_periods[period_key]['period_info'])} (option 1)")

  # ------------------------------------------------------------------
  # Invoice sheet
  # ------------------------------------------------------------------
  def create_invoice_data(self, shifts, pay_period, period_data=None):
    """Create complete invoice data for the pay period with calculated hours"""
    invoice_rows = []
    current_date, end_date = self.period_dates(pay_period)

    # Create a lookup dictionary for shifts (dates are stored as YYYY-MM-DD)
    shift_lookup = {}
    for shift in shifts:
      try:
        shift_lookup[self.to_date(shift['date']).isoformat()] = shift
      except (ValueError, KeyError):
        continue

    # Generate all days in the pay period
    while current_date <= end_date:
      date_key = current_date.isoformat()
      formatted_date = current_date.strftime("%d-%b")

      if date_key in shift_lookup:
        # Work day
        shift = shift_lookup[date_key]

        # Hours - manual override if present, otherwise calculated
        hours = self.shift_hours(shift)
        if self.has_manual_hours(shift):
          print(f"Using manual hours for {self.format_shift_date(date_key)}: {hours}")
        else:
          print(f"Calculated hours for {self.format_shift_date(date_key)}: {hours}")

        # Per-shift rate if present, otherwise the default rate
        rate = self.shift_rate(shift, period_data)

        invoice_rows.append({
          'date': formatted_date,
          'start': self.convert_time_to_24h_simple(shift.get('start_time', '')),
          'end': self.convert_time_to_24h_simple(shift.get('end_time', '')),
          'hours': hours,
          'rate': rate,
          'amount': float(self.line_amount(hours, rate))
        })
      else:
        # Non-work day
        invoice_rows.append({
          'date': formatted_date,
          'start': '',
          'end': '',
          'hours': '',
          'rate': '',
          'amount': 0.00
        })

      current_date += timedelta(days=1)

    return invoice_rows

  def create_new_invoice_sheet(self, template_spreadsheet_id, pay_period):
    """Create a new invoice sheet for the pay period"""
    try:
      sheets_service, drive_service = self.authenticate_google_sheets()

      # Create new invoice filename
      period_end = pay_period['end'].strftime('%Y_%m_%d')
      new_title = f"{self.YOUR_NAME} Invoice {period_end}"

      # Copy the template spreadsheet
      copy_body = {'name': new_title}
      new_sheet = drive_service.files().copy(
        fileId=template_spreadsheet_id,
        body=copy_body
      ).execute()

      new_spreadsheet_id = new_sheet['id']
      print(f"Created new invoice sheet: {new_title}")
      print(f"New sheet ID: {new_spreadsheet_id}")

      return new_spreadsheet_id

    except Exception as e:
      print_error(f"Error creating new sheet: {e}")
      return None

  def update_google_sheet(self, spreadsheet_id, invoice_data, pay_period):
    """Update Google Sheet with invoice data. Returns the invoice number used, or None on failure."""
    try:
      # Get the next invoice number
      invoice_number = self.load_invoice_counter()
      sheets_service, drive_service = self.authenticate_google_sheets()

      # Invoice date is the end date of the pay period
      invoice_date = pay_period['end'].strftime('%m/%d/%Y')

      # Prepare the data for batch update
      updates = []

      # Update invoice number and date
      updates.extend([
        {'range': self.INVOICE_NUMBER_CELL, 'values': [[f'INVOICE #{invoice_number:04d}']]},
        {'range': self.INVOICE_DATE_CELL, 'values': [[f'DATE: {invoice_date}']]}
      ])

      # Update invoice rows
      for i, row_data in enumerate(invoice_data):
        row_num = self.INVOICE_START_ROW + i

        updates.extend([
          {'range': f'{self.DATE_COLUMN}{row_num}', 'values': [[row_data['date']]]},
          {'range': f'{self.START_TIME_COLUMN}{row_num}', 'values': [[row_data['start']]]},
          {'range': f'{self.END_TIME_COLUMN}{row_num}', 'values': [[row_data['end']]]},
          {'range': f'{self.HOURS_COLUMN}{row_num}', 'values': [[row_data['hours']]]},
          {'range': f'{self.RATE_COLUMN}{row_num}', 'values': [[row_data['rate']]]},
          {'range': f'{self.AMOUNT_COLUMN}{row_num}', 'values': [[row_data['amount']]]}
        ])

      # Totals, rounded to the cent (Total Hours is a SUM formula in the template)
      totals = self.invoice_totals(invoice_data)
      updates.extend([
        {'range': self.SUBTOTAL_CELL, 'values': [[float(totals['subtotal'])]]},
        {'range': self.HST_CELL, 'values': [[float(totals['hst'])]]},
        {'range': self.TOTAL_CELL, 'values': [[float(totals['total'])]]}
      ])

      # Batch update
      body = {'valueInputOption': 'USER_ENTERED', 'data': updates}
      sheets_service.spreadsheets().values().batchUpdate(
        spreadsheetId=spreadsheet_id, body=body).execute()

      # Save the updated invoice counter. If that fails, stop: the next run would reuse this number,
      # so nothing may be marked or emailed. The next run fills a fresh copy with the same number.
      if not self.save_invoice_counter(invoice_number):
        print_error(f"Invoice #{invoice_number:04d} was written to the sheet, but the invoice counter couldn't be saved.")
        print("Nothing was emailed and the pay period wasn't marked as invoiced. Fix the problem above and generate it again;")
        print(f"the unsent sheet (ID {spreadsheet_id}) can be deleted from Google Drive.")
        return None

      print(f"Updated {len(updates)} ranges in spreadsheet")
      print_success(f"Invoice #{invoice_number:04d} created with date {invoice_date}")
      return invoice_number

    except Exception as e:
      print_error(f"Error updating Google Sheet: {e}")
      return None

  # ------------------------------------------------------------------
  # Reports
  # ------------------------------------------------------------------
  def list_pay_periods(self):
    """List all stored pay periods and their status"""
    all_shifts_data = self.load_shifts_data()

    if not all_shifts_data:
      print("No pay periods found in shifts data")
      return

    print_header("Stored Pay Periods:")
    print("-" * 50)

    for period_key, data in sorted(all_shifts_data.items()):
      period_info = data.get('period_info', {})
      shift_count = len(data.get('shifts', []))

      # Use helper to format dates
      start_str, end_str = self.format_period_dates(period_info)
      status = self.invoice_readiness(data)[1]

      print(f"Period: {period_key}")
      print(f"  Dates: {start_str} to {end_str}")
      print(f"  Status: {status}")
      print(f"  Shifts: {shift_count}")

      # Show individual shifts with hours and rate info
      for shift in data.get('shifts', []):
        print(f"    {self.format_shift_line(shift, separator='-')}")

      # Then show financial summary after all shifts
      totals = self.period_totals(data)
      print(f"  Total Hours: {totals['hours']:.2f}h")
      print(f"  Subtotal: ${totals['subtotal']:.2f}")
      print(f"  HST (13%): ${totals['hst']:.2f}")
      print(f"  Total: ${totals['total']:.2f}")
      print()

  def view_tax_summary(self):
    """Display tax summary with totals for invoiced periods, grouped by year"""
    all_shifts_data = self.load_shifts_data()

    if not all_shifts_data:
      print("No pay periods found in shifts data")
      return

    # Group periods by year and status
    invoiced_by_year = {}
    pending_by_year = {}

    for period_key, data in all_shifts_data.items():
      year = self.to_date(data['period_info']['end']).year

      # Same totals the invoices use (per-shift rate, then period rate, then default)
      period_data = self.period_totals(data)
      period_data['period_key'] = period_key
      if period_data['invalid']:
        print_warning(f"Warning: {period_data['invalid']} shift(s) in period {period_key} have unreadable times and aren't counted")

      # Add to appropriate year bucket
      if data.get('invoice_generated', False):
        invoiced_by_year.setdefault(year, []).append(period_data)
      elif data.get('complete', False):
        pending_by_year.setdefault(year, []).append(period_data)

    # Display summary
    print("\n" + "="*50)
    print_header("TAX SUMMARY - BY YEAR")
    print("="*50)

    # Show invoiced periods by year
    if invoiced_by_year:
      print_header("\nINVOICED PERIODS (for tax reporting)")
      print("="*50)

      for year in sorted(invoiced_by_year.keys()):
        periods = invoiced_by_year[year]
        year_hours = sum(p['hours'] for p in periods)
        year_subtotal = sum(p['subtotal'] for p in periods)
        year_hst = sum(p['hst'] for p in periods)
        year_total = sum(p['total'] for p in periods)

        print(f"\n{year}:")
        print("-"*50)
        print(f"  Invoiced periods:      {len(periods)}")
        print(f"  Total hours worked:    {year_hours:.2f}h")
        print(f"  Total income:          ${year_subtotal:.2f}")
        print(f"  Total HST collected:   ${year_hst:.2f}")
        print(f"  Grand total:           ${year_total:.2f}")

      # Overall invoiced totals
      all_invoiced = [p for periods in invoiced_by_year.values() for p in periods]

      if len(invoiced_by_year) > 1:
        print(f"\n  ALL YEARS COMBINED:")
        print("-"*50)
        print(f"  Total periods:         {len(all_invoiced)}")
        print(f"  Total hours:           {sum(p['hours'] for p in all_invoiced):.2f}h")
        print(f"  Total income:          ${sum(p['subtotal'] for p in all_invoiced):.2f}")
        print(f"  Total HST collected:   ${sum(p['hst'] for p in all_invoiced):.2f}")
        print(f"  Grand total:           ${sum(p['total'] for p in all_invoiced):.2f}")

    # Show pending periods by year
    if pending_by_year:
      print_header("\n\nPENDING PERIODS (not yet invoiced)")
      print("="*50)

      for year in sorted(pending_by_year.keys()):
        periods = pending_by_year[year]
        year_hours = sum(p['hours'] for p in periods)
        year_subtotal = sum(p['subtotal'] for p in periods)
        year_hst = sum(p['hst'] for p in periods)
        year_total = sum(p['total'] for p in periods)

        print(f"\n{year}:")
        print("-"*50)
        print(f"  Pending periods:       {len(periods)}")
        print(f"  Total hours:           {year_hours:.2f}h")
        print(f"  Estimated income:      ${year_subtotal:.2f}")
        print(f"  Estimated HST:         ${year_hst:.2f}")
        print(f"  Estimated total:       ${year_total:.2f}")

    print("\n" + "="*50)

    # Tax filing reminder
    if invoiced_by_year:
      print_header("\nTax Filing Reminder:")
      for year in sorted(invoiced_by_year.keys()):
        year_hst = sum(p['hst'] for p in invoiced_by_year[year])
        year_subtotal = sum(p['subtotal'] for p in invoiced_by_year[year])
        print(f"   {year}: Income = ${year_subtotal:.2f}, HST = ${year_hst:.2f}")

  # ------------------------------------------------------------------
  # Force complete
  # ------------------------------------------------------------------
  def force_complete_period(self):
    """Manually mark or create a period as complete for invoice generation"""
    all_shifts_data = self.load_shifts_data()

    # Periods that aren't ready to invoice yet: incomplete ones (including ones with only manually
    # added shifts) and ones that have both weeks in but are waiting for the last shift to end
    incomplete_periods = {}
    for period_key, period_data in all_shifts_data.items():
      if ((period_data.get('weeks_received', 0) > 0 or period_data.get('shifts')) and
          not period_data.get('invoice_generated', False) and
          not self.invoice_readiness(period_data)[0]):
        incomplete_periods[period_key] = period_data

    print("\n" + "="*50)
    print_header("FORCE COMPLETE PERIOD")
    print("="*50)

    # Show options
    print("\nOptions:")
    print("1. Mark existing incomplete period as complete")
    print("2. Create and complete a new period (for holidays/closures)")
    print("3. Cancel")

    try:
      choice = input("\nSelect option (1-3): ").strip()

      if choice == "1":
        # Handle existing incomplete periods
        if not incomplete_periods:
          ready_periods = {key: data for key, data in all_shifts_data.items() if self.invoice_readiness(data)[0]}
          if ready_periods:
            for period_key in sorted(ready_periods):
              print(f"{self.format_period_range(ready_periods[period_key]['period_info'])} is already ready to invoice. "
                    "Use option 1 on the main menu to generate it.")
          else:
            print("No incomplete periods found")
          return False

        period_key, period_data = self.select_period_from_list(
          incomplete_periods,
          "Select period to mark as complete"
        )

        if period_key is None:
          return False

        # Show what will be marked complete
        start_str, end_str = self.format_period_dates(period_data['period_info'])

        print(f"\nPeriod: {start_str} to {end_str}")
        print(f"Weeks received: {period_data.get('weeks_received', 0)}/2")
        print(f"Shifts: {len(period_data.get('shifts', []))}")

        # Confirm
        if self.get_user_confirmation("\nMark this period as complete (ready to invoice now)?", default="y"):
          all_shifts_data[period_key]['complete'] = True
          all_shifts_data[period_key]['weeks_received'] = 2
          all_shifts_data[period_key]['forced'] = True

          if self.save_shifts_data(all_shifts_data):
            print_success("Period marked as complete!")
            print("You can now generate an invoice using option 1 on the main menu.")
            return True
          else:
            print_error("Failed to save changes")
            return False
        else:
          print("Cancelled")
          return False

      elif choice == "2":
        # Create a new period
        print("\nEnter a date within the period you want to create")
        date_input = input("Date (MM/DD format): ").strip()

        if not date_input:
          print_error("Date is required")
          return False

        try:
          date_obj = self.resolve_date(date_input)
        except ValueError as e:
          print_error(f"Invalid date format: {e}")
          return False

        pay_period = self.get_pay_period_for_date(date_obj)
        if not pay_period:
          print_error(f"Could not determine pay period for date {date_input}")
          return False

        period_key = pay_period['period_key']

        # Check if period already exists
        if period_key in all_shifts_data:
          print_error(f"\nPeriod {period_key} already exists!")
          print("Use '1. Mark existing incomplete period as complete' instead.")
          return False

        # Show period details
        start_str, end_str = self.format_period_dates(pay_period)
        print(f"\nCreating period:")
        print(f"  Dates: {start_str} to {end_str}")
        print(f"  Period key: {period_key}")

        # Shifts are entered with the same prompts as "Add shift manually"
        shifts = []
        if self.get_user_confirmation("\nDo you want to add any shifts to this period?", default="n"):
          print("\nAdd shifts (leave date blank when done):")
          while True:
            shift_date = self.ask_shift_date("Enter date (MM/DD format): ", period_info=pay_period)
            if not shift_date:
              break
            if any(s['date'] == shift_date.isoformat() for s in shifts):
              print_error(f"You already added a shift for {self.format_shift_date(shift_date)}")
              continue
            fields = self.prompt_shift_details()
            if fields is None:
              continue
            new_shift = self.build_shift(shift_date, **fields)
            shifts.append(new_shift)
            print(f"  Added shift: {self.format_shift_line(new_shift)}")
          shifts = self.sort_shifts_by_date(shifts)

        # Confirm creation
        print(f"\nSummary:")
        print(f"  Period: {start_str} to {end_str}")
        print(f"  Shifts: {len(shifts)}")

        if self.get_user_confirmation("\nCreate this period as complete?", default="y"):
          all_shifts_data[period_key] = {
            'period_info': pay_period,
            'shifts': shifts,
            'weeks_received': 2,  # Mark as both weeks received
            'complete': True,     # Mark as complete
            'forced': True,       # Ready to invoice right away
            'invoice_generated': False
          }

          if self.save_shifts_data(all_shifts_data):
            print_success("Period created and marked as complete!")
            print("You can now generate an invoice using option 1 on the main menu.")
            return True
          else:
            print_error("Failed to save changes")
            return False
        else:
          print("Cancelled")
          return False

      elif choice == "3":
        print("Cancelled")
        return False
      else:
        print_error("Invalid choice")
        return False

    except KeyboardInterrupt:
      print("\nCancelled")
      return False
    except Exception as e:
      print_error(f"Error: {e}")
      return False

  # ------------------------------------------------------------------
  # Export and email
  # ------------------------------------------------------------------
  def _download_sheet_export(self, spreadsheet_id, query, output_filename, label):
    """Download the sheet in the format described by `query` using the cached credentials"""
    try:
      creds = self.get_google_credentials()
      export_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/export?{query}"
      headers = {'Authorization': f'Bearer {creds.token}'}
      response = requests.get(export_url, headers=headers, timeout=120)

      if response.status_code == 200:
        with open(output_filename, 'wb') as f:
          f.write(response.content)
        print(f"{label} exported successfully: {output_filename}")
        return True
      else:
        print_error(f"Failed to export {label}. Status code: {response.status_code}")
        return False

    except Exception as e:
      print_error(f"Error exporting {label}: {e}")
      return False

  def export_sheet_as_pdf(self, spreadsheet_id, output_filename):
    """Export Google Sheet as PDF file without gridlines"""
    query = (
      "format=pdf&"
      "portrait=true&"
      "size=letter&"
      "scale=4&"
      "top_margin=0.3&"
      "bottom_margin=0.3&"
      "left_margin=0.6&"
      "right_margin=0.6&"
      "gridlines=false&"
      "printtitle=false&"
      "sheetnames=false&"
    )
    return self._download_sheet_export(spreadsheet_id, query, output_filename, "PDF")

  def export_sheet_as_excel(self, spreadsheet_id, output_filename):
    """Export Google Sheet as Excel file"""
    return self._download_sheet_export(spreadsheet_id, "format=xlsx", output_filename, "Excel file")

  def send_invoice_email_with_attachments(self, recipient_email, pdf_path, excel_path, sender_email, sender_password, pay_period, invoice_number=None):
    """Send invoice via email with PDF and Excel attachments"""

    def format_date_range(start_date, end_date):
      if start_date.year == end_date.year:
        # Same year
        if start_date.month == end_date.month:
          # Same month: "July 4 to 18, 2025"
          return f"{start_date.strftime('%B')} {start_date.day} to {end_date.day}, {end_date.year}"
        else:
          # Different months, same year: "June 21 to July 4, 2025"
          return f"{start_date.strftime('%B')} {start_date.day} to {end_date.strftime('%B')} {end_date.day}, {end_date.year}"
      else:
        # Different years: "December 31, 2024 to January 6, 2025"
        return f"{start_date.strftime('%B')} {start_date.day}, {start_date.year} to {end_date.strftime('%B')} {end_date.day}, {end_date.year}"

    def format_subject_date_range(start_date, end_date):
      if start_date.year == end_date.year:
        # Same year
        if start_date.month == end_date.month:
          # Same month: "July 4-18, 2025"
          return f"{start_date.strftime('%B')} {start_date.day}-{end_date.day}, {end_date.year}"
        else:
          # Different months, same year: "June 21-July 4, 2025"
          return f"{start_date.strftime('%B')} {start_date.day}-{end_date.strftime('%B')} {end_date.day}, {end_date.year}"
      else:
        # Different years: "December 31, 2024-January 6, 2025"
        return f"{start_date.strftime('%B')} {start_date.day}, {start_date.year}-{end_date.strftime('%B')} {end_date.day}, {end_date.year}"

    try:
      msg = MIMEMultipart()
      msg['From'] = sender_email
      msg['To'] = recipient_email

      # Format the date range for subject and body
      date_range = format_date_range(pay_period['start'], pay_period['end'])
      subject_date_range = format_subject_date_range(pay_period['start'], pay_period['end'])
      msg['Subject'] = f"Invoice #{invoice_number} ({subject_date_range})"

      body = f"""Hi {self.RECIPIENT_NAME},

Please find attached my invoice for the pay period {date_range}.

The invoice is attached in both PDF and Excel formats.

Best regards,
{self.YOUR_NAME}
"""

      msg.attach(MIMEText(body, 'plain'))

      # Attach PDF and Excel
      for path, label in ((pdf_path, "PDF"), (excel_path, "Excel")):
        if os.path.exists(path):
          with open(path, "rb") as attachment:
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(attachment.read())

          encoders.encode_base64(part)
          part.add_header(
            'Content-Disposition',
            f'attachment; filename={os.path.basename(path)}'
          )
          msg.attach(part)
          print(f"Attached {label}: {path}")
        else:
          print_warning(f"Warning: {label} file not found: {path}")

      # Send email
      server = smtplib.SMTP(self.GMAIL_SMTP, 587)
      server.starttls()
      server.login(sender_email, sender_password)
      text = msg.as_string()
      server.sendmail(sender_email, recipient_email, text)
      server.quit()

      print_success("Invoice email sent successfully with attachments!")
      return True

    except Exception as e:
      print_error(f"Error sending email: {e}")
      return False

  def export_and_send_invoice(self, spreadsheet_id, pay_period, invoice_number, recipient_email, gmail_user, gmail_password):
    """Export the invoice as PDF and Excel, confirm, then email it. Returns False only if the export failed."""
    # Generate filenames based on pay period
    date_str = pay_period['end'].strftime('%Y_%m_%d')
    pdf_filename = f"{self.YOUR_NAME} Invoice {date_str}.pdf"
    excel_filename = f"{self.YOUR_NAME} Invoice {date_str}.xlsx"

    # Generate the files FIRST, before asking for confirmation
    print("Generating invoice files...")
    print("Exporting PDF...")
    pdf_success = self.export_sheet_as_pdf(spreadsheet_id, pdf_filename)

    print("Exporting Excel...")
    excel_success = self.export_sheet_as_excel(spreadsheet_id, excel_filename)

    if not (pdf_success and excel_success):
      print_error("Failed to export files - cannot proceed with email")
      return False

    # Show invoice summary and ask for confirmation
    print("\n" + "="*50)
    print_header("READY TO SEND INVOICE EMAIL")
    print("="*50)
    print(f"Invoice #: {invoice_number}")
    print(f"Pay Period: {self.format_period_display(pay_period['start'], pay_period['end'])}")
    print(f"Recipient: {recipient_email}")
    print(f"PDF File: {pdf_filename}")
    print(f"Excel File: {excel_filename}")
    print(f"Files saved to: {os.getcwd()}")
    print("="*50)

    # Get user confirmation
    if self.get_user_confirmation("Send invoice email now?", default="y"):
      print("Proceeding with email...")

      email_success = self.send_invoice_email_with_attachments(
        recipient_email,
        pdf_filename,
        excel_filename,
        gmail_user,
        gmail_password,
        pay_period,
        invoice_number
      )

      if email_success:
        print_success("Invoice files exported and emailed successfully!")

        try:
          os.remove(pdf_filename)
          os.remove(excel_filename)
          print("Temporary files cleaned up")
        except OSError:
          print_warning("Note: Could not clean up temporary files")
      else:
        print_error("Failed to send email")
        print(f"Files are still available: {pdf_filename}, {excel_filename}")
    else:
      print_warning("Email sending cancelled by user")
      print(f"Invoice files have been generated and saved:")
      print(f"   PDF: {pdf_filename}")
      print(f"   Excel: {excel_filename}")
      print(f"   Location: {os.getcwd()}")
      print("   You can send these files manually or run the script again.")

    return True

  # ------------------------------------------------------------------
  # Shared prompts - every add and edit goes through these
  # ------------------------------------------------------------------
  def get_user_confirmation(self, message, default="n"):
    """Get yes/no confirmation from user"""
    valid_responses = {'yes': True, 'y': True, 'no': False, 'n': False}
    default_text = " [Y/n]" if default.lower() == "y" else " [y/N]"

    while True:
      try:
        response = input(f"{message}{default_text}: ").lower().strip()

        if response == "":
          return valid_responses[default.lower()]
        elif response in valid_responses:
          return valid_responses[response]
        else:
          print_error("Please answer yes or no (y/n)")
      except KeyboardInterrupt:
        print("\nOperation cancelled by user")
        return False

  def ask_time(self, prompt):
    """Ask for a time until it's valid. Returns it as '8:00am' style, or '' if left blank."""
    while True:
      raw = input(prompt).strip()
      if not raw:
        return ''
      normalized = self.normalize_time_input(raw)
      if normalized:
        return normalized
      print_error("  Invalid time. Use a format like 8:00am or 3:30pm.")

  def ask_number(self, prompt):
    """Ask for a number greater than 0 until it's valid. Returns None if left blank."""
    while True:
      raw = input(prompt).strip()
      if not raw:
        return None
      try:
        value = float(raw)
        if value > 0:
          return value
      except ValueError:
        pass
      print_error("  Please enter a number greater than 0, or leave it blank.")

  def ask_shift_date(self, prompt, period_info=None):
    """Ask for a shift date (MM/DD or MM/DD/YYYY) until it's valid. Returns None if left blank.
    With period_info, the date has to fall inside that pay period."""
    while True:
      raw = input(prompt).strip()
      if not raw:
        return None
      try:
        if period_info:
          start, end = self.period_dates(period_info)
          shift_date = self.resolve_date(raw, reference=start)
          if not (start <= shift_date <= end):
            print_error(f"  {self.format_shift_date(shift_date)} isn't in this pay period ({self.format_period_display(start, end)})")
            continue
        else:
          shift_date = self.resolve_date(raw)
        return shift_date
      except ValueError as e:
        print_error(f"  {e}")

  def shift_fields_problem(self, start_time, end_time, hours):
    """Why these shift details aren't valid, or None if they are"""
    if start_time or end_time:
      if not (start_time and end_time):
        return "A shift needs both a start and an end time (or neither, with manual hours)"
      try:
        self.calculate_shift_hours(start_time, end_time)
      except ValueError as e:
        return str(e)
      return None
    if hours is None:
      return "A shift needs either start and end times or manual hours"
    return None

  def prompt_shift_details(self, current=None):
    """Ask for a shift's times, manual hours and rate. Used for adding and editing.
    When editing (current is the existing shift), blank answers keep the current value.
    Returns the shift's new details as a dict, or None if they don't make a valid shift."""
    editing = current is not None
    if editing:
      print("(Leave blank to keep current value)")

    start_input = self.ask_time("Start time (e.g., 8:00am): ")
    end_input = self.ask_time("End time (e.g., 3:00pm): ")
    hours_input = self.ask_number("Manual hours override (leave blank to auto-calculate): ")
    rate_input = self.ask_number("Hourly rate override (leave blank for default): ")

    if editing:
      start_time = start_input or current.get('start_time', '')
      end_time = end_input or current.get('end_time', '')
      if hours_input is not None:
        hours = hours_input
      elif start_input or end_input:
        hours = None  # Times changed, so recalculate instead of keeping old manual hours
      else:
        hours = current.get('hours')
      rate = rate_input if rate_input is not None else current.get('rate')
    else:
      start_time, end_time, hours, rate = start_input, end_input, hours_input, rate_input

    if hours is not None and bool(start_time) != bool(end_time):
      # Manual hours with only one time: don't put a half-filled time on the invoice
      print_warning("\nNote: Start/end times will be left blank since manual hours were provided without both times")
      start_time = end_time = ''

    problem = self.shift_fields_problem(start_time, end_time, hours)
    if problem:
      if not start_time and not end_time and hours is None:
        print_error("\nError: You must provide either:")
        print("  1. Both start time AND end time, OR")
        print("  2. Manual hours override")
      else:
        print_error(f"\nError: {problem}")
      return None

    return {'start_time': start_time, 'end_time': end_time, 'hours': hours, 'rate': rate}

  def choose_shift(self, entries, title):
    """Show shifts as a numbered list and return the chosen (period_key, period_data, shift), or None"""
    print(f"\n{title}:")
    print("-" * 50)
    show_periods = len({entry[0] for entry in entries}) > 1
    current_period = None
    for number, (period_key, period_data, shift) in enumerate(entries, 1):
      if show_periods and period_key != current_period:
        start, end = self.period_dates(period_data['period_info'])
        print(f"Pay period {self.format_period_display(start, end)}:")
        current_period = period_key
      print(f"{number:2d}. {self.format_shift_line(shift)}")
    print("-" * 50)

    try:
      selection = int(input(f"Enter shift number (1-{len(entries)}): ").strip()) - 1
    except ValueError:
      print_error("Invalid input")
      return None
    if 0 <= selection < len(entries):
      return entries[selection]
    print_error("Invalid shift number")
    return None

  # ------------------------------------------------------------------
  # Adding, editing and deleting shifts
  # ------------------------------------------------------------------
  def build_shift(self, shift_date, start_time, end_time, hours=None, rate=None):
    """A shift record as it's saved in shifts_data.json"""
    shift = {
      'date': self.to_date(shift_date).isoformat(),
      'start_time': start_time or '',
      'end_time': end_time or ''
    }
    if hours is not None:
      shift['hours'] = float(hours)
    if rate is not None:
      shift['rate'] = float(rate)
    return shift

  def get_editable_shifts(self, all_shifts_data, period_key=None):
    """(period_key, period_data, shift) for every shift that can still be changed (non-invoiced periods), in date order"""
    entries = []
    for key, period_data in all_shifts_data.items():
      if period_key is not None and key != period_key:
        continue
      # SKIP INVOICED PERIODS - you shouldn't change shifts that have been invoiced
      if not isinstance(period_data, dict) or period_data.get('invoice_generated', False):
        continue
      for shift in period_data.get('shifts', []):
        entries.append((key, period_data, shift))
    entries.sort(key=lambda entry: (str(entry[2].get('date', '')), entry[0]))
    return entries

  def find_editable_shift(self, all_shifts_data, shift_date):
    """Find the shift on a date in a non-invoiced period"""
    target = self.to_date(shift_date).isoformat()
    for entry in self.get_editable_shifts(all_shifts_data):
      if entry[2].get('date') == target:
        return entry
    return None

  def shift_add_problem(self, period_data, shift_date):
    """Why a shift can't be added on this date, or None if it can"""
    if period_data and period_data.get('invoice_generated', False):
      return "An invoice has already been generated for that pay period, so shifts can't be added to it."
    if period_data and any(s.get('date') == shift_date.isoformat() for s in period_data.get('shifts', [])):
      return f"A shift already exists for {self.format_shift_date(shift_date)}. Use the edit option instead."
    return None

  def add_shift_manually(self, shift_date, start_time, end_time, hours=None, rate=None):
    """Add a new shift to the pay period its date falls in (not allowed in invoiced periods)"""
    try:
      shift_date = self.to_date(shift_date)
      problem = self.shift_fields_problem(start_time, end_time, hours)
      if problem:
        print_error(f"Error: {problem}")
        return False

      pay_period = self.get_pay_period_for_date(shift_date)
      if not pay_period:
        print_error(f"Could not determine pay period for date {self.format_shift_date(shift_date)}")
        return False

      period_key = pay_period['period_key']
      all_shifts_data = self.load_shifts_data()
      period_data = all_shifts_data.get(period_key)

      problem = self.shift_add_problem(period_data, shift_date)
      if problem:
        print_error(problem)
        return False

      # Initialize period data if it doesn't exist
      if period_data is None:
        period_data = all_shifts_data[period_key] = self.new_period_record(pay_period)

      # Add the shift and keep the list in date order
      new_shift = self.build_shift(shift_date, start_time, end_time, hours, rate)
      if new_shift['date'] in period_data.get('deleted_dates', []):
        period_data['deleted_dates'].remove(new_shift['date'])  # Adding it by hand undoes the delete
      period_data['shifts'].append(new_shift)
      period_data['shifts'] = self.sort_shifts_by_date(period_data['shifts'])

      if self.save_shifts_data(all_shifts_data):
        print_success(f"Successfully added shift for {self.format_shift_date(shift_date)}")
        print(f"  {self.describe_shift_times(new_shift)}{self.describe_shift_hours(new_shift)}{self.describe_rate_override(new_shift)}")
        print(f"  Pay Period: {pay_period['start'].strftime('%B %d')} - {pay_period['end'].strftime('%B %d, %Y')}")
        return True
      else:
        print_error("Failed to save shift")
        return False

    except Exception as e:
      print_error(f"Error adding shift: {e}")
      return False

  def edit_shift_manually(self, shift_date, start_time, end_time, hours=None, rate=None):
    """Replace a shift's details (only in non-invoiced periods).
    hours=None means calculate from the times; rate=None means use the default rate."""
    try:
      shift_date = self.to_date(shift_date)
      problem = self.shift_fields_problem(start_time, end_time, hours)
      if problem:
        print_error(f"Error: {problem}")
        return False

      all_shifts_data = self.load_shifts_data()
      found = self.find_editable_shift(all_shifts_data, shift_date)
      if not found:
        print_error(f"No shift found for date {self.format_shift_date(shift_date)} in non-invoiced periods")
        return False

      shift = found[2]
      shift['start_time'] = start_time or ''
      shift['end_time'] = end_time or ''
      if hours is not None:
        shift['hours'] = float(hours)
      else:
        shift.pop('hours', None)
      if rate is not None:
        shift['rate'] = float(rate)
      else:
        shift.pop('rate', None)

      if self.save_shifts_data(all_shifts_data):
        print_success("Shift updated successfully!")
        print(f"  {self.format_shift_line(shift)}")
        return True
      else:
        print_error("Failed to save changes")
        return False

    except Exception as e:
      print_error(f"Error editing shift: {e}")
      return False

  def delete_shift_manually(self, shift_date):
    """Delete a shift (only in non-invoiced periods)"""
    try:
      shift_date = self.to_date(shift_date)
      all_shifts_data = self.load_shifts_data()
      found = self.find_editable_shift(all_shifts_data, shift_date)
      if not found:
        print_error(f"No shift found for date {self.format_shift_date(shift_date)} in non-invoiced periods")
        return False

      period_data, shift = found[1], found[2]
      period_data['shifts'].remove(shift)
      # Remember it, so re-reading the same schedule email can't add it back
      deleted_dates = period_data.setdefault('deleted_dates', [])
      if shift['date'] not in deleted_dates:
        deleted_dates.append(shift['date'])

      print(f"Deleted shift for {self.format_shift_date(shift_date)}:")
      print(f"  {self.describe_shift_times(shift)}")

      if self.save_shifts_data(all_shifts_data):
        print_success("Shift deleted successfully!")
        return True
      else:
        print_error("Failed to save changes")
        return False

    except Exception as e:
      print_error(f"Error deleting shift: {e}")
      return False

  def interactive_add_shift(self):
    """Interactive utility to add a new shift"""
    print("\n" + "="*50)
    print_header("ADD NEW SHIFT")
    print("="*50)

    try:
      shift_date = self.ask_shift_date("Enter date (MM/DD format): ")
      if not shift_date:
        print_error("Date is required")
        return False

      pay_period = self.get_pay_period_for_date(shift_date)
      if not pay_period:
        print_error(f"Could not determine pay period for date {self.format_shift_date(shift_date)}")
        return False

      # Check the period before asking for the rest of the details
      period_data = self.load_shifts_data().get(pay_period['period_key'])
      problem = self.shift_add_problem(period_data, shift_date)
      if problem:
        print_error(problem)
        return False

      fields = self.prompt_shift_details()
      if fields is None:
        return False

      # Show preview
      preview = self.build_shift(shift_date, **fields)
      print("\nShift to add:")
      print(f"  Date: {shift_date.strftime('%a %m/%d/%Y')}")
      print(f"  Time: {self.describe_shift_times(preview)}")
      if self.has_manual_hours(preview):
        print(f"  Hours: {preview['hours']} (manual)")
      else:
        print(f"  Hours: {self.shift_hours(preview)} (calculated)")
      if preview.get('rate') is not None:
        print(f"  Rate: ${preview['rate']}/hr (override)")
      else:
        print(f"  Rate: ${self.HOURLY_RATE}/hr (default)")
      print(f"  Pay Period: {self.format_period_display(pay_period['start'], pay_period['end'])}")

      # Confirm
      if self.get_user_confirmation("\nAdd this shift?", default="y"):
        return self.add_shift_manually(shift_date, **fields)
      else:
        print("Cancelled")
        return False

    except KeyboardInterrupt:
      print("\nCancelled")
      return False
    except Exception as e:
      print_error(f"Error: {e}")
      return False

  def interactive_edit_shift(self, period_key=None):
    """Pick a shift from a numbered list and edit it.
    Used by the main menu, the incomplete-period options and the review screen."""
    try:
      all_shifts_data = self.load_shifts_data()
      entries = self.get_editable_shifts(all_shifts_data, period_key)
      if not entries:
        print("No shifts found to edit in this period" if period_key else "No shifts found in non-invoiced periods")
        return False

      selected = self.choose_shift(entries, "Shifts available to edit")
      if not selected:
        return False
      shift = selected[2]

      print(f"\nEditing shift for {self.format_shift_date(shift['date'])}")
      print(f"Current: {self.describe_shift_times(shift)}{self.describe_shift_hours(shift)}{self.describe_rate_override(shift)}")
      fields = self.prompt_shift_details(current=shift)
      if fields is None:
        return False
      return self.edit_shift_manually(shift['date'], **fields)

    except KeyboardInterrupt:
      print("\nEditor cancelled")
      return False
    except Exception as e:
      print_error(f"Error: {e}")
      return False

  def interactive_delete_shift(self):
    """Pick a shift from a numbered list (non-invoiced periods only) and delete it"""
    print("\n" + "="*50)
    print_header("DELETE SHIFT")
    print("="*50)

    try:
      all_shifts_data = self.load_shifts_data()
      entries = self.get_editable_shifts(all_shifts_data)
      if not entries:
        print("No shifts found in non-invoiced periods")
        return False

      selected = self.choose_shift(entries, "Shifts available to delete (from non-invoiced periods)")
      if not selected:
        return False
      shift_date = selected[2]['date']

      # Confirm deletion
      if self.get_user_confirmation(f"\nAre you sure you want to delete the shift on {self.format_shift_date(shift_date)}?", default="n"):
        return self.delete_shift_manually(shift_date)
      else:
        print("Cancelled")
        return False

    except KeyboardInterrupt:
      print("\nCancelled")
      return False
    except Exception as e:
      print_error(f"Error: {e}")
      return False

  # ------------------------------------------------------------------
  # Review and invoice generation
  # ------------------------------------------------------------------
  def review_and_confirm_shifts(self, period_key):
    """Review all shifts for the pay period and allow edits before invoice generation"""

    def display_shifts():
      """Show the shifts table. Returns how many shifts have unreadable times."""
      period_data = self.load_shifts_data()[period_key]
      start, end = self.period_dates(period_data['period_info'])
      print("\n" + "="*50)
      print_header("REVIEW SHIFTS BEFORE INVOICE GENERATION")
      print("="*50)
      print(f"Pay Period: {self.format_period_display(start, end)}")
      print("-"*50)

      # Show all shifts with calculated hours and rates
      total_hours = 0
      total_pay = Decimal('0')
      invalid = 0
      print("SHIFTS FOUND:")
      for i, shift in enumerate(period_data.get('shifts', []), 1):
        try:
          hours = self.shift_hours(shift)
          hours_source = "(manual)" if self.has_manual_hours(shift) else "(calculated)"
        except ValueError:
          hours, hours_source = 0, f"{RED}(INVALID TIME - edit this shift){RESET}"
          invalid += 1

        total_hours += hours
        total_pay += self.line_amount(hours, self.shift_rate(shift, period_data))
        print(f"{i:2d}. {self.format_shift_date(shift['date'])}: {self.describe_shift_times(shift)} = {hours}h {hours_source}{self.describe_rate_override(shift)}")

      print("-"*50)
      print(f"TOTAL HOURS: {total_hours:.2f}")
      print(f"TOTAL PAY: ${total_pay:.2f}")
      print("="*50)
      return invalid

    # Initial display
    invalid_count = display_shifts()

    while True:
      print("\nOptions:")
      print("1. Looks good - Generate invoice")
      print("2. Edit a shift")
      print("3. Show shifts again")
      print("4. Cancel invoice generation")

      try:
        choice = input("\nSelect option (1-4): ").strip()

        if choice == "1":
          if invalid_count:
            print_error("Fix the shifts marked INVALID TIME before generating the invoice.")
            continue
          return True

        elif choice == "2":
          # Same editor as the main menu, limited to this period
          self.interactive_edit_shift(period_key)
          invalid_count = display_shifts()

        elif choice == "3":
          invalid_count = display_shifts()

        elif choice == "4":
          return False

        else:
          print_error("Invalid choice. Please select 1-4.")

      except KeyboardInterrupt:
        print("\nOperation cancelled")
        return False

  def generate_invoice_for_period(self, period_key, spreadsheet_id, gmail_user, gmail_password,
                                  recipient_email, send_email):
    """Review, generate and (optionally) email the invoice for a completed period"""
    try:
      period_data = self.load_shifts_data().get(period_key)
      if not period_data:
        print_error(f"Pay period {period_key} not found")
        return False

      pay_period = self.convert_period_dates_to_datetime(period_data['period_info'])

      print(f"\nGenerating invoice for period: {period_key}")
      print(f"Date range: {pay_period['start'].strftime('%B %d')} - {pay_period['end'].strftime('%B %d, %Y')}")
      print(f"Shifts: {len(period_data['shifts'])}")

      # CRITICAL: Review shifts before generating invoice
      if not self.review_and_confirm_shifts(period_key):
        print_warning("Invoice generation cancelled. You can edit shifts and run the script again.")
        return False

      print("Shifts confirmed! Generating invoice...")

      # Reload so any edits made during the review are included
      period_data = self.load_shifts_data()[period_key]

      # Create new invoice sheet
      new_sheet_id = self.create_new_invoice_sheet(spreadsheet_id, pay_period)
      if not new_sheet_id:
        print_error("Failed to create new invoice sheet")
        return False

      # Create invoice data and update the sheet
      invoice_data = self.create_invoice_data(period_data['shifts'], pay_period, period_data)
      invoice_number = self.update_google_sheet(new_sheet_id, invoice_data, pay_period)
      if invoice_number is None:
        return False

      # IMPORTANT: Mark invoice as generated to prevent duplicate processing. If that can't be saved,
      # stop before emailing: the period would come up again and be invoiced a second time.
      if not self.mark_invoice_generated(period_key):
        print_error(f"Invoice #{invoice_number:04d} was created, but the pay period couldn't be marked as invoiced.")
        # Give the number back so the retry reuses it instead of leaving a gap
        if self.save_invoice_counter(invoice_number - 1):
          print(f"Nothing was emailed. Fix the problem above and generate it again; it will reuse #{invoice_number:04d}.")
        else:
          print(f"Nothing was emailed. Fix the problem above and generate it again; #{invoice_number:04d} will be skipped.")
        print(f"The unsent sheet (ID {new_sheet_id}) can be deleted from Google Drive.")
        return False
      print_success("Invoice updated successfully!")

      if send_email and recipient_email:
        return self.export_and_send_invoice(new_sheet_id, pay_period, invoice_number,
                                            recipient_email, gmail_user, gmail_password)
      return True

    except Exception as e:
      print_error(f"Error generating invoice for period {period_key}: {e}")
      return False

  def resolve_incomplete_invoices(self, spreadsheet_id, gmail_user, gmail_password, recipient_email, send_email):
    """Before reading new emails, make sure every pay period that's ready to invoice gets its invoice.
    Returns True to carry on with the emails, False to stop."""
    incomplete_periods = self.get_ready_periods()
    if not incomplete_periods:
      return True

    print("\n" + "="*50)
    print_warning("WARNING: Found pay periods ready to invoice!")
    print("="*50)

    for period_key, period_data in incomplete_periods.items():
      start_str, end_str = self.format_period_dates(period_data['period_info'])
      print(f"\nPay Period: {start_str} to {end_str}")
      print(f"   Status: {self.invoice_readiness(period_data)[1]}, no invoice generated yet")
      print(f"   Shifts: {len(period_data['shifts'])}")

    print("\n" + "="*50)
    print_warning("You must generate invoices for these periods before processing new emails.")
    print("="*50)

    while True:
      print("\nOptions:")
      print("1. Generate invoice for incomplete period")
      print("2. Edit shifts for incomplete period")
      print("3. Continue anyway (not recommended)")
      print("4. Cancel and exit")

      try:
        choice = input("\nSelect option (1-4): ").strip()

        if choice == "1":
          period_key, _ = self.select_period_from_list(incomplete_periods, "Available periods")
          if period_key is None:
            continue

          success = self.generate_invoice_for_period(
            period_key, spreadsheet_id, gmail_user, gmail_password, recipient_email, send_email
          )

          if success:
            print_success("Invoice generated successfully!")
            incomplete_periods = self.get_ready_periods()
            if not incomplete_periods:
              print_success("All invoices are now up to date!")
              return True

        elif choice == "2":
          period_key, _ = self.select_period_from_list(incomplete_periods, "Available periods")
          if period_key is None:
            continue
          self.interactive_edit_shift(period_key)

        elif choice == "3":
          print_warning("Continuing with incomplete invoices...")
          return True

        elif choice == "4":
          print("Operation cancelled")
          return False

        else:
          print_error("Invalid choice. Please select 1-4.")

      except KeyboardInterrupt:
        print("\nOperation cancelled")
        return False

  # ------------------------------------------------------------------
  # Reading schedule emails
  # ------------------------------------------------------------------
  def find_schedule_emails(self, mail):
    """Return the IMAP UIDs to process: every unread Homebase schedule email (oldest first),
    or just the most recent one if none are unread"""
    def search(criteria):
      uids = set()
      for sender in HOMEBASE_SENDERS:
        result, data = mail.uid('search', None, f'{criteria}FROM "{sender}" SUBJECT "schedule"')
        if result == 'OK' and data and data[0]:
          uids.update(int(uid) for uid in data[0].split())
      return sorted(uids)

    unread = search('UNSEEN ')
    if unread:
      print(f"Found {len(unread)} unread Homebase email(s)")
      return unread

    print("No unread Homebase emails found, checking most recent...")
    all_emails = search('')
    if all_emails:
      return all_emails[-1:]

    print_warning("No Homebase emails found")
    return []

  def extract_email_text(self, email_body):
    """Pull the text out of an email, preferring HTML (the new Homebase format)"""
    def decode(part):
      payload = part.get_payload(decode=True) or b''
      try:
        return payload.decode(part.get_content_charset() or 'utf-8', errors='replace')
      except LookupError:
        return payload.decode('utf-8', errors='replace')

    if email_body.is_multipart():
      parts = list(email_body.walk())
      for content_type in ('text/html', 'text/plain'):
        for part in parts:
          if part.get_content_type() == content_type:
            return decode(part)
      return ""
    return decode(email_body)

  def fetch_email_content(self, mail, uid):
    """Download one email without marking it read. Returns its text, or None if it couldn't be fetched."""
    result, msg_data = mail.uid('fetch', str(uid), '(BODY.PEEK[])')
    if result != 'OK' or not msg_data or not isinstance(msg_data[0], tuple):
      return None
    return self.extract_email_text(email.message_from_bytes(msg_data[0][1]))

  def save_unparsed_email(self, email_content):
    """Keep a copy of an email the parser couldn't read, so you can see what Homebase changed"""
    try:
      with open(self.UNPARSED_EMAIL_FILE, 'w', encoding='utf-8') as f:
        f.write(email_content)
      print(f"Saved a copy as {self.UNPARSED_EMAIL_FILE} - open it in a browser to see what the email looks like now")
    except OSError as e:
      print_warning(f"Note: Could not save a copy of the email: {e}")

  def mark_email_read(self, mail, uid):
    """Mark an email read once it has been handled"""
    try:
      mail.uid('store', str(uid), '+FLAGS', '(\\Seen)')
    except Exception as e:
      print_warning(f"Note: Could not mark email as read: {e}")

  def process_schedule_email(self, gmail_user, gmail_password, spreadsheet_id,
                            recipient_email=None, send_email=True):
    """Main method: process unread Homebase schedule emails (oldest first) and generate invoices"""

    # Check for incomplete invoices before processing new emails
    if not self.resolve_incomplete_invoices(spreadsheet_id, gmail_user, gmail_password,
                                            recipient_email, send_email):
      return False

    # Connect to Gmail
    mail = self.authenticate_gmail(gmail_user, gmail_password)
    if not mail:
      return False

    try:
      mail.select('inbox')
      email_uids = self.find_schedule_emails(mail)
      if not email_uids:
        return False

      all_succeeded = True
      for uid in email_uids:
        email_content = self.fetch_email_content(mail, uid)
        if email_content is None:
          print_error("Failed to fetch email")
          return False

        # Parse shifts from email
        shifts = self.parse_homebase_email(email_content)
        if not shifts:
          print_warning("No shifts found in email")
          self.save_unparsed_email(email_content)
          self.mark_email_read(mail, uid)
          all_succeeded = False
          continue

        print(f"Found {len(shifts)} shifts in email")

        # Store shifts, then mark the email read only once they're safely saved
        complete_period_key = self.store_weekly_shifts(shifts)
        self.mark_email_read(mail, uid)

        # Both weeks are in: invoice now if the last shift is over (otherwise it's reported below)
        if complete_period_key and self.invoice_readiness(self.load_shifts_data()[complete_period_key])[0]:
          print("Bi-weekly period complete!")
          # If this stops (cancelled or failed), any later emails stay unread for next time
          if not self.generate_invoice_for_period(complete_period_key, spreadsheet_id, gmail_user,
                                                  gmail_password, recipient_email, send_email):
            return False

      self.print_waiting_periods()
      return all_succeeded

    except Exception as e:
      print_error(f"Error processing schedule email: {e}")
      return False
    finally:
      try:
        mail.close()
        mail.logout()
      except Exception:
        pass

def main_menu():
  """Main menu with options"""

  # Configuration from environment variables
  GMAIL_USER = os.getenv('GMAIL_USER')
  GMAIL_PASSWORD = os.getenv('GMAIL_PASSWORD')
  SPREADSHEET_ID = os.getenv('SPREADSHEET_ID')
  RECIPIENT = os.getenv('RECIPIENT_EMAIL')
  YOUR_NAME = os.getenv('YOUR_NAME')
  RECIPIENT_NAME = os.getenv('RECIPIENT_NAME')
  FIRST_PAY_PERIOD_START = os.getenv('FIRST_PAY_PERIOD_START')

  # Validate required environment variables
  required_vars = {
    'GMAIL_USER': GMAIL_USER,
    'GMAIL_PASSWORD': GMAIL_PASSWORD,
    'SPREADSHEET_ID': SPREADSHEET_ID,
    'RECIPIENT_EMAIL': RECIPIENT,
    'YOUR_NAME': YOUR_NAME,
    'RECIPIENT_NAME': RECIPIENT_NAME,
    'FIRST_PAY_PERIOD_START': FIRST_PAY_PERIOD_START
  }

  missing_vars = [var for var, value in required_vars.items() if not value]

  if missing_vars:
    print_error("Missing required environment variables:")
    for var in missing_vars:
      print(f"   - {var}")
    print("\nPlease check your .env file and ensure all required variables are set.")
    print("See .env.example for reference.")
    sys.exit(1)

  automator = BiWeeklyInvoiceAutomator()

  # Upgrade data saved by older versions (one time) and make sure the data files are readable
  try:
    automator.migrate_shifts_file()
    automator.load_shifts_data()
    automator.load_invoice_counter()
  except DataFileError as e:
    print_error(e)
    sys.exit(1)

  while True:
    print("\n" + "="*50)
    print_header("INVOICE AUTOMATION MENU")
    print("="*50)
    automator.print_ready_reminder()
    print("1. Process new schedule email")
    print("2. Edit shift manually")
    print("3. Add shift manually")
    print("4. Delete shift manually")
    print("5. View all pay periods")
    print("6. View tax summary")
    print("7. Force complete period (for holidays/closures)")
    print("8. Exit")
    print("-"*50)

    try:
      choice = input("Select option (1-8): ").strip()

      if choice == "1":
        # Process schedule email and generate invoice
        success = automator.process_schedule_email(
          GMAIL_USER, GMAIL_PASSWORD, SPREADSHEET_ID,
          recipient_email=RECIPIENT, send_email=True
        )

        if success:
          print_success("Automation completed successfully!")
        else:
          print("Automation failed. Check the logs above.")

      elif choice == "2":
        automator.interactive_edit_shift()

      elif choice == "3":
        automator.interactive_add_shift()

      elif choice == "4":
        automator.interactive_delete_shift()

      elif choice == "5":
        automator.list_pay_periods()

      elif choice == "6":
        automator.view_tax_summary()

      elif choice == "7":
        automator.force_complete_period()

      elif choice == "8":
        print("Goodbye!")
        break

      else:
        print_error("Invalid choice. Please select 1-8.")

    except KeyboardInterrupt:
      print("\nGoodbye!")
      break
    except Exception as e:
      print_error(f"Error: {e}")

if __name__ == "__main__":
  print("Invoice Automation Script Starting...")

  # Environment checks
  check_environment()
  if not check_required_files():
    sys.exit(1)

  # Run the menu
  main_menu()