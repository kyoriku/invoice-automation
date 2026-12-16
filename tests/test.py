"""
Test script to verify core functionality of the invoice automation system

Run from the project folder:   python tests/test.py
(also works with:              python -m pytest tests/test.py)

These tests never touch your real shifts_data.json or invoice_counter.json:
anything that reads or writes data uses a temporary folder.
"""

import builtins
import contextlib
import io
import json
import os
import re
import sys
import tempfile
from datetime import date, datetime, timedelta
from decimal import Decimal
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path
from dotenv import load_dotenv

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

dotenv_path = Path(__file__).resolve().parent.parent / ".env"
load_dotenv(dotenv_path)

from src.colours import GREEN, RED, RESET

# Import the main class
try:
    from invoice import BiWeeklyInvoiceAutomator, DataFileError
    print(f"{GREEN}Successfully imported BiWeeklyInvoiceAutomator{RESET}")
except ImportError as e:
    print(f"{RED}Could not import main class: {e}{RESET}")
    sys.exit(1)


# ----------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------
@contextlib.contextmanager
def temporary_env(**values):
    """Set environment variables for the duration of the block"""
    saved = {key: os.environ.get(key) for key in values}
    os.environ.update(values)
    try:
        yield
    finally:
        for key, value in saved.items():
            if value is None:
                os.environ.pop(key, None)
            else:
                os.environ[key] = value


def make_automator(tmp_dir, now=datetime(2026, 11, 13, 22, 0)):
    """Automator with fixed settings, data files in tmp_dir, and a fixed clock (default: Fri Nov 13, 2026, 10pm)"""
    with temporary_env(HOURLY_RATE="22", FIRST_PAY_PERIOD_START="2025-02-01"):
        automator = BiWeeklyInvoiceAutomator()
    automator.HOURLY_RATE = 22.0
    automator.FIRST_PAY_PERIOD_START = datetime(2025, 5, 24)
    automator.YOUR_NAME = "Test Name"
    automator.SHIFTS_DATA_FILE = os.path.join(tmp_dir, "shifts_data.json")
    automator.INVOICE_COUNTER_FILE = os.path.join(tmp_dir, "invoice_counter.json")
    automator.UNPARSED_EMAIL_FILE = os.path.join(tmp_dir, "last_unparsed_email.html")
    automator.now = lambda: now
    return automator


@contextlib.contextmanager
def quiet():
    """Capture the script's printed output"""
    output = io.StringIO()
    with contextlib.redirect_stdout(output):
        yield output


@contextlib.contextmanager
def scripted(*answers):
    """Answer input() prompts in order and capture printed output"""
    queue = list(answers)

    def fake_input(prompt=""):
        if not queue:
            raise AssertionError(f"Ran out of scripted answers at prompt: {prompt!r}")
        return queue.pop(0)

    original_input = builtins.input
    builtins.input = fake_input
    try:
        with quiet() as output:
            yield output
    finally:
        builtins.input = original_input
    assert not queue, f"Unused scripted answers: {queue}"


def shift(day, start="8:00am", end="3:00pm"):
    """A shift the way the email parser returns it"""
    return {"date": day, "start_time": start, "end_time": end}


# Trimmed copies of real Homebase emails (links, names and the company swapped for placeholders).
# Older layout, used until Nov 2026: day in <b>, time after a <br />. It also carries a commented-out
# copy of the shifts (given a different time here, so a parser that reads comments would get caught).
OLD_HTML_EMAIL = """<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Strict//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-strict.dtd">
<html class="background">
  <head>
    <meta charset="utf-8" />
    <title>New schedule for Example Co \U0001F4C5</title>
    <style>
    b {
      font-weight: 700;
    }
    </style>
  </head>
  <body marginwidth="0" marginheight="0" class="background">
    <!-- preview text -->
    <div style="display: none; max-height: 0px; overflow: hidden;">
      Alex, check out your upcoming shifts at Example Co.
    </div>
    <!--/ preview text -->
    <!--<div>-->
    <!--    <div>-->
    <!--      <div>Mon Nov 2</div>-->
    <!--      <div>09:00AM-05:00PM</div>-->
    <!--    </div>-->
    <!--</div>-->
    <table width="100%" cellpadding="0" cellspacing="0"><tr><td>
                       <span><br>
                           Hi Alex \U0001F44B
                      </span>
                  <span class="h2">Check out your upcoming shifts at Example Co.</span>
                  <table width="100%" cellspacing="0" cellpadding="0"><tr><td height="16" style="font-size: 1px; line-height: 1px;">&nbsp;</td></tr></table>
                  Monday, November 2–Sunday, November 8
                  <!-- item table // schedule -->
                  <table width="100%" cellspacing="0" cellpadding="0" class="rounded  background--dusty-springfield">
                    <tr>
                      <td width="20"></td>
                      <td class="content" valign="top">
                        <b>Mon Nov 2</b>
                        <br />
                        08:00AM-03:00PM
                      </td>
                     <td width="20"></td>
                    </tr>
                    <tr>
                      <td width="20"></td>
                      <td class="content" valign="top">
                        <b>Tue Nov 3</b>
                        <br />
                        08:00AM-03:00PM
                      </td>
                     <td width="20"></td>
                    </tr>
                    <tr>
                      <td width="20"></td>
                      <td class="content" valign="top">
                        <b>Wed Nov 4</b>
                        <br />
                        08:00AM-03:00PM
                      </td>
                     <td width="20"></td>
                    </tr>
                  </table>
                  <a href="#" class="button">View my schedule</a>
                  <br><br>Stay unstoppable,<br><br>Your Homebase Team
    </td></tr></table>
  </body>
</html>""".replace("\n", "\r\n")

# Redesign from Nov 2026: day and time in styled spans. "Need extra hours?" appears in a CSS comment and an
# HTML comment above the shifts, which must not be mistaken for the start of the open shifts section.
_SHIFT_ROW = ('<tr><td><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>'
              '<td valign="top" class="hb-font hb-shift-main" style="font-family:\'Plus Jakarta Sans\', Arial, Helvetica, sans-serif; '
              'font-size:16px; line-height:24px; font-weight:500; color:#2c2935;">'
              '<span style="display:block; font-weight:700;">{day}</span><span style="display:block;">{time}</span></td>\n'
              '</tr></table></td></tr>\n'
              '<tr><td height="24" style="height:24px; font-size:0; line-height:0;">&nbsp;</td></tr>\n')
NEW_HTML_EMAIL_TEMPLATE = """<!DOCTYPE html>
<html lang="en" xmlns="http://www.w3.org/1999/xhtml">
<head>
  <meta charset="utf-8">
  <title>New schedule for Example Co &#128197;</title>
  <style>
    @media only screen and (max-width:620px) {{
      /* Open shifts header: "Need extra hours?" and the Claim button don't fit side by side, so the button drops below the title */
      .hb-stack {{ display:block !important; width:100% !important; }}
      .hb-shift-main {{ display:block !important; width:auto !important; }}
    }}
  </style>
</head>
<body class="body hb-page" style="margin:0; padding:0; background-color:#ebe9ef;">
  <!-- Preheader (hidden) -->
  <div style="display:none; max-height:0; overflow:hidden; mso-hide:all; font-size:1px; line-height:1px; color:#ebe9ef; opacity:0;">
    Alex, check out your upcoming shifts at Example Co.
  </div>
  <table role="presentation" class="hb-page" width="100%" cellpadding="0" cellspacing="0" border="0">
    <tr>
      <td align="center" class="hb-font" style="padding-top:16px; font-size:28px; line-height:38px; font-weight:500;">
        Upcoming shifts at Example Co.
      </td>
    </tr>
    <!-- Date range: Medium 16/24 #2c2935, centred, 4px below the title -->
    <tr>
      <td align="center" class="hb-font" style="padding-top:4px; font-size:16px; line-height:24px; font-weight:500;">
        Monday, November 23 - Sunday, November 29
      </td>
    </tr>
    <!-- Primary button. No shifts this week: "Update availability" instead (same style). -->
    <tr><td align="center"><a href="#" class="hb-font"><span class="gmail-screen"><span class="gmail-difference">View schedule</span></span></a></td></tr>
    <!-- ============ MY SHIFTS ============ -->
    <tr><td style="padding-top:32px;"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
{rows}
    </table></td></tr>
    <!-- ============ OPEN SHIFTS ============ -->
    <!-- Figma 917:37498: same #f3f2f6 box, 32px below. Header: "Need extra hours?" Bold 20/30 1% on the left, vertically centred with the
         "Claim open shifts" button on the right; 24px gap, then the open shift rows (same layout as above). -->
{open_shifts}
  </table>
  <table role="presentation" width="100%"><tr><td align="center"><a href="#" class="hb-font">Manage notifications</a></td></tr>
  <tr><td align="center" class="hb-font">&copy; Pioneer Works, Inc.<br>835 Howard St 2nd Floor<br>San Francisco, CA 94103</td></tr></table>
</body>
</html>"""
_NEW_ROWS = "".join(_SHIFT_ROW.format(day=day, time=time) for day, time in
                    [("Mon Nov 23", "08:00AM-03:00PM"), ("Tue Nov 24", "08:00AM-03:00PM"), ("Wed Nov 25", "08:00AM-03:30PM")])
NEW_HTML_EMAIL = NEW_HTML_EMAIL_TEMPLATE.format(rows=_NEW_ROWS, open_shifts="").replace("\n", "\r\n")
NEW_HTML_EMAIL_WITH_OPEN_SHIFTS = NEW_HTML_EMAIL_TEMPLATE.format(
    rows=_NEW_ROWS,
    open_shifts=('    <tr><td><table role="presentation" width="100%"><tr>'
                 '<td class="hb-font hb-stack" style="font-size:20px; font-weight:700;">Need extra hours?</td>'
                 '<td class="hb-claim-cell"><a href="#">Claim open shifts</a></td></tr></table>\n'
                 '    <table role="presentation" width="100%">' + _SHIFT_ROW.format(day="Thu Nov 26", time="09:00AM-05:00PM") +
                 '</table></td></tr>'),
).replace("\n", "\r\n")


def homebase_html_email(sender, html_body):
    """A multipart Homebase email like the real ones: the plain-text part has no shift list, the HTML part does"""
    message = MIMEMultipart('alternative')
    message['From'] = sender
    message['Subject'] = 'New schedule for Example Co'
    message.attach(MIMEText("Alex, check out your upcoming shifts at Example Co.\n\nView schedule\n\nNeed extra hours?\n\nClaim open shifts", 'plain', 'utf-8'))
    message.attach(MIMEText(html_body, 'html', 'utf-8'))
    return message.as_bytes()


def stored_dates(automator, period_key):
    return [s["date"] for s in automator.load_shifts_data()[period_key]["shifts"]]


# ----------------------------------------------------------------------
# Original tests (now using asserts, so they also work under pytest)
# ----------------------------------------------------------------------
def test_environment_variables():
    """Test that all required environment variables are present"""
    print("\nTesting environment variables...")

    required_vars = ['GMAIL_USER', 'GMAIL_PASSWORD', 'SPREADSHEET_ID', 'RECIPIENT_EMAIL', 'HOURLY_RATE', 'FIRST_PAY_PERIOD_START']
    missing_vars = []

    for var in required_vars:
        value = os.getenv(var)
        if value:
            print(f"{GREEN}{var}: {'*' * len(value)} (hidden){RESET}")
        else:
            print(f"{RED}{var}: Not set{RESET}")
            missing_vars.append(var)

    assert not missing_vars, f"Missing variables: {missing_vars}"
    print(f"{GREEN}All environment variables are set{RESET}")


def test_automator_initialization():
    """Test that the automator class initializes correctly with your .env"""
    print("\nTesting automator initialization...")

    try:
        automator = BiWeeklyInvoiceAutomator()
    except SystemExit:
        raise AssertionError("Automator exited during setup - check HOURLY_RATE and FIRST_PAY_PERIOD_START in .env")
    print(f"{GREEN}Automator initialized successfully{RESET}")
    print(f"   Hourly rate: ${automator.HOURLY_RATE}")
    print(f"   HST rate: {automator.HST_RATE * 100}%")
    print(f"   Pay period start: {automator.FIRST_PAY_PERIOD_START}")


def test_time_calculations():
    """Test time conversion, hour calculation and checking of typed times"""
    print("\nTesting time calculations...")
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)

    # Test time conversion
    for input_time, expected in [("8:00am", "8:00"), ("12:00pm", "12:00"), ("3:00pm", "15:00"), ("11:59pm", "23:59")]:
        result = automator.convert_time_to_24h_simple(input_time)
        assert result == expected, f"{input_time} → {result} (expected {expected})"
        print(f"{GREEN}{input_time} → {result}{RESET}")

    # Test hour calculation
    for start, end, expected_hours in [("8:00am", "3:00pm", 7.0), ("9:00am", "5:00pm", 8.0),
                                       ("10:00am", "2:00pm", 4.0), ("7:40am", "3:00pm", 7.33)]:
        calculated = automator.calculate_shift_hours(start, end)
        assert calculated == expected_hours, f"{start} to {end} = {calculated} hours (expected {expected_hours})"
        print(f"{GREEN}{start} to {end} = {calculated} hours{RESET}")

    # Typed times are tidied up, and anything that isn't a 12-hour time is rejected
    for typed, expected in [("8:00 AM", "8:00am"), ("8am", "8:00am"), ("08:30pm", "8:30pm"), ("12:00 p.m.", "12:00pm")]:
        assert automator.normalize_time_input(typed) == expected, typed
    for bad in ["8:00", "13:00pm", "8:60am", "8:00 a", "abc", ""]:
        assert automator.normalize_time_input(bad) is None, bad
    print(f"{GREEN}Typed times are checked and tidied{RESET}")

    # A time it can't read is an error now, not a silent 7-hour shift
    try:
        automator.calculate_shift_hours("8:00 a", "3:00pm")
    except ValueError:
        print(f"{GREEN}Unreadable time raises an error instead of billing 7 hours{RESET}")
    else:
        raise AssertionError("Unreadable time should raise ValueError")


def test_pay_period_calculation():
    """Test pay period calculation logic"""
    print("\nTesting pay period calculations...")
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)

    # Test with a known date
    pay_period = automator.get_pay_period_for_date(datetime(2025, 7, 21))  # Monday July 21, 2025
    assert pay_period, "Could not calculate pay period for 2025-07-21"
    assert pay_period['start'] == datetime(2025, 7, 19) and pay_period['end'] == datetime(2025, 8, 1), pay_period
    assert pay_period['period_key'] == "2025_07_19"
    print(f"{GREEN}2025-07-21 is in {pay_period['start']:%Y-%m-%d} to {pay_period['end']:%Y-%m-%d}{RESET}")

    # Plain dates work too, and a period can cross into the new year
    pay_period = automator.get_pay_period_for_date(date(2026, 12, 28))
    assert pay_period['period_key'] == "2026_12_19" and pay_period['end'] == datetime(2027, 1, 1), pay_period
    print(f"{GREEN}2026-12-28 is in the Dec 19 - Jan 1 period{RESET}")


def test_email_parsing():
    """Test email parsing with sample data"""
    print("\nTesting email parsing...")
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)

    # Sample email content
    sample_email = """
    Here's what the week looks like:
    07/21 - 07/27 | Published by Company Name

    Monday 07/21
    8:00am - 3:00pm

    Tuesday 07/22
    8:00am - 3:00pm

    Wednesday 07/23
    8:00am - 3:00pm

    Want some extra hours?
    Here is an available open shift:

    Wednesday 07/23
    8:00am - 3:00pm
    """

    with quiet():
        shifts = automator.parse_homebase_email(sample_email)

    assert len(shifts) == 3, f"Expected 3 shifts, got {len(shifts)}"  # Should exclude the optional shift
    assert [s['date'] for s in shifts] == ['07/21', '07/22', '07/23']
    print(f"{GREEN}Parsed {len(shifts)} shifts correctly{RESET}")
    for s in shifts:
        print(f"   {s['date']}: {s['start_time']} - {s['end_time']}")

    # Both HTML layouts Homebase has used, plus the redesign with open shifts on offer (not counted)
    nov_2 = [("11/02", "8:00am", "3:00pm"), ("11/03", "8:00am", "3:00pm"), ("11/04", "8:00am", "3:00pm")]
    nov_23 = [("11/23", "8:00am", "3:00pm"), ("11/24", "8:00am", "3:00pm"), ("11/25", "8:00am", "3:30pm")]
    for name, html_email, expected in [("older HTML layout", OLD_HTML_EMAIL, nov_2),
                                       ("Nov 2026 redesign", NEW_HTML_EMAIL, nov_23),
                                       ("redesign with open shifts", NEW_HTML_EMAIL_WITH_OPEN_SHIFTS, nov_23)]:
        with quiet():
            parsed = automator.parse_homebase_email(html_email)
        got = [(s['date'], s['start_time'], s['end_time']) for s in parsed]
        assert got == expected, f"{name}: {got}"
        print(f"{GREEN}{name}: parsed {len(parsed)} shifts correctly{RESET}")


def test_file_operations():
    """Test file read/write operations (in a temp folder)"""
    print("\nTesting file operations...")
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)
        period = automator.new_period_record(automator.get_pay_period_for_date(date(2026, 11, 9)))
        period["shifts"].append(automator.build_shift(date(2026, 11, 9), "8:00am", "3:00pm"))

        with quiet():
            assert automator.save_shifts_data({"2026_11_07": period}), "Failed to save test data"
        loaded = automator.load_shifts_data()
        assert loaded["2026_11_07"]["shifts"][0]["date"] == "2026-11-09"
        assert loaded["2026_11_07"]["period_info"]["start"] == "2026-11-07T00:00:00"
        assert os.listdir(tmp) == ["shifts_data.json"], f"Unexpected files left behind: {os.listdir(tmp)}"
    print(f"{GREEN}Saved and loaded shifts data (no temp files left behind){RESET}")


# ----------------------------------------------------------------------
# Tests for the fixes
# ----------------------------------------------------------------------
def test_year_rollover():
    """Dates without a year land in the right year around New Year's"""
    print("\nTesting year rollover...")
    with tempfile.TemporaryDirectory() as tmp:
        january = make_automator(tmp, now=datetime(2027, 1, 2, 12, 0))
        assert january.resolve_date("12/28") == date(2026, 12, 28)
        assert january.resolve_date("01/02") == date(2027, 1, 2)
        assert make_automator(tmp, now=datetime(2026, 12, 28, 12, 0)).resolve_date("01/02") == date(2027, 1, 2)
        assert january.resolve_date("03/15/2026") == date(2026, 3, 15)  # MM/DD/YYYY works (used to crash)

        # The second week of the Dec 19 - Jan 1 period, processed on Jan 2
        with quiet():
            january.store_weekly_shifts([shift("12/28"), shift("12/29"), shift("12/31"), shift("01/01")])
        assert stored_dates(january, "2026_12_19") == ["2026-12-28", "2026-12-29", "2026-12-31", "2027-01-01"]

        with quiet():
            rows = january.create_invoice_data(january.load_shifts_data()["2026_12_19"]["shifts"],
                                               january.get_pay_period_for_date(date(2026, 12, 19)))
        worked = [row['date'] for row in rows if row['hours']]
        assert worked == ["28-Dec", "29-Dec", "31-Dec", "01-Jan"], worked
    print(f"{GREEN}December/January shifts go to the right period and invoice rows{RESET}")


def test_legacy_data_upgrade():
    """Data saved by the old version (MM/DD dates) is upgraded once, with a backup"""
    print("\nTesting upgrade of old data...")
    legacy = {
        "2025_12_20": {
            "period_info": {"start": "2025-12-20T00:00:00", "end": "2026-01-02T00:00:00", "period_number": 24, "period_key": "2025_12_20"},
            "shifts": [
                {"date": "12/22", "start_time": "7:30am", "end_time": "3:00pm"},
                {"date": "01/02", "start_time": "7:30am", "end_time": "3:00pm", "hours": 7.5},
            ],
            "weeks_received": 2, "complete": True, "invoice_generated": True, "hourly_rate": 25.0,
        },
        "2026_11_07": {
            "period_info": {"start": "2026-11-07T00:00:00", "end": "2026-11-20T00:00:00", "period_number": 47, "period_key": "2026_11_07"},
            "shifts": [{"date": "11/09", "start_time": "8:00am", "end_time": "3:00pm"}],
            "weeks_received": 1, "complete": False, "invoice_generated": False,
        },
    }
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)
        with open(automator.SHIFTS_DATA_FILE, "w") as f:
            json.dump(legacy, f, indent=2)

        with quiet():
            assert automator.migrate_shifts_file() is True
            assert automator.migrate_shifts_file() is False  # already up to date
        with open(automator.SHIFTS_DATA_FILE) as f:
            upgraded = json.load(f)
        with open(os.path.join(tmp, "shifts_data.pre-upgrade.json")) as f:
            assert json.load(f) == legacy, "Backup should be the untouched original"

        assert [s["date"] for s in upgraded["2025_12_20"]["shifts"]] == ["2025-12-22", "2026-01-02"]
        assert upgraded["2026_11_07"]["received_weeks"] == ["2026-11-09"]

        # The invoiced period still totals the same, at the $25 rate saved with it
        totals = automator.period_totals(upgraded["2025_12_20"])
        assert totals["subtotal"] == Decimal("375.00") and totals["hst"] == Decimal("48.75"), totals
    print(f"{GREEN}Old MM/DD dates upgraded to full dates, original backed up{RESET}")


def test_data_file_protection():
    """A broken data file stops the script instead of being overwritten"""
    print("\nTesting data file protection...")
    broken = '{"2026_11_07": {"shifts": ['  # what a file cut off mid-save looks like
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)
        with open(automator.SHIFTS_DATA_FILE, "w") as f:
            f.write(broken)

        try:
            automator.load_shifts_data()
        except DataFileError:
            pass
        else:
            raise AssertionError("Loading a broken file should raise DataFileError")

        # Adding a shift has to refuse, not replace the file with just the new shift
        with quiet():
            assert not automator.add_shift_manually(date(2026, 11, 9), "8:00am", "3:00pm")
        with open(automator.SHIFTS_DATA_FILE) as f:
            assert f.read() == broken, "Broken file was overwritten"

        # If a save fails part-way, the previous file is left as it was
        good = {"2026_11_07": automator.new_period_record(automator.get_pay_period_for_date(date(2026, 11, 9)))}
        with quiet():
            assert automator.save_shifts_data(good)
            assert not automator.save_shifts_data({"bad": object()})  # can't be written as JSON
        assert automator.load_shifts_data()["2026_11_07"]["shifts"] == []
        assert os.listdir(tmp) == ["shifts_data.json"], f"Unexpected files left behind: {os.listdir(tmp)}"

        # An unreadable invoice counter is an error, not a silent restart at #0003
        with open(automator.INVOICE_COUNTER_FILE, "w") as f:
            f.write("not json")
        try:
            automator.load_invoice_counter()
        except DataFileError:
            pass
        else:
            raise AssertionError("A broken invoice counter should raise DataFileError")
    print(f"{GREEN}Broken files are left alone and saves can't half-write{RESET}")


def test_week_counting():
    """Each week counts once, and every shift goes into its own pay period"""
    print("\nTesting week counting...")
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)
        with quiet():
            assert automator.store_weekly_shifts([shift("11/09"), shift("11/10")]) is None
            # Same week sent again with an extra shift: the shift is added, the week isn't counted twice
            assert automator.store_weekly_shifts([shift("11/09"), shift("11/10"), shift("11/11")]) is None
        period = automator.load_shifts_data()["2026_11_07"]
        assert period["weeks_received"] == 1 and len(period["shifts"]) == 3, period

        # Week 2 includes Saturday 11/21, which belongs to the next pay period
        with quiet():
            assert automator.store_weekly_shifts([shift("11/16"), shift("11/21", "9:00am", "1:00pm")]) == "2026_11_07"
        data = automator.load_shifts_data()
        assert data["2026_11_07"]["complete"] and data["2026_11_07"]["weeks_received"] == 2
        assert stored_dates(automator, "2026_11_21") == ["2026-11-21"]
        assert data["2026_11_21"]["weeks_received"] == 0

    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)
        # Shifts added by hand first: the email for that week still counts as a week
        with quiet():
            automator.add_shift_manually(date(2026, 11, 9), "8:00am", "3:00pm")
            automator.store_weekly_shifts([shift("11/09")])
        assert automator.load_shifts_data()["2026_11_07"]["weeks_received"] == 1
    print(f"{GREEN}Re-sent schedules don't double count, and weekend shifts go to their own period{RESET}")


def test_invoice_rows_and_totals():
    """Invoice rows, manual-hours shifts, rate overrides and rounding"""
    print("\nTesting invoice rows and totals...")
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)

    pay_period = automator.get_pay_period_for_date(date(2026, 11, 9))
    shifts = [
        automator.build_shift(date(2026, 11, 9), "7:40am", "3:00pm"),            # 7.33h calculated
        automator.build_shift(date(2026, 11, 10), "", "", hours=6),               # manual hours, no times
        automator.build_shift(date(2026, 11, 11), "8:00am", "3:00pm", rate=50),  # rate override
    ]
    with quiet():
        rows = automator.create_invoice_data(shifts, pay_period)

    assert len(rows) == 14
    assert rows[2] == {'date': '09-Nov', 'start': '7:40', 'end': '15:00', 'hours': 7.33, 'rate': 22.0, 'amount': 161.26}, rows[2]
    assert rows[3]['start'] == '' and rows[3]['end'] == '' and rows[3]['amount'] == 132.0, rows[3]
    assert rows[4]['rate'] == 50.0 and rows[4]['amount'] == 350.0, rows[4]

    totals = automator.invoice_totals(rows)
    assert totals['hours'] == 20.33, totals
    assert (totals['subtotal'], totals['hst'], totals['total']) == (Decimal('643.26'), Decimal('83.62'), Decimal('726.88')), totals

    # HST that lands on half a cent rounds up: 262.50 x 13% = 34.125 -> 34.13
    half_cent = {'shifts': [automator.build_shift(date(2025, 12, 22), "7:30am", "6:00pm")], 'hourly_rate': 25.0}
    assert automator.period_totals(half_cent)['hst'] == Decimal('34.13')
    print(f"{GREEN}Rows, blank times for manual-hours shifts, rate overrides and cent rounding all correct{RESET}")


def test_add_edit_delete():
    """Adding, editing and deleting all use the same prompts and numbered list"""
    print("\nTesting add/edit/delete...")
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)

        # Add: a bad time is asked again, the year is worked out, one confirmation
        with scripted("11/09", "8:00", "8:00am", "3:00pm", "", "", "y"):
            assert automator.interactive_add_shift()
        # Manual hours only: the times stay blank instead of a made-up 7:00am-3:00pm
        with scripted("11/10", "", "", "6", "", "y"):
            assert automator.interactive_add_shift()
        # Manual hours with just one time: no half-filled time on the invoice
        with scripted("11/12", "9:00am", "", "4", "", "y"):
            assert automator.interactive_add_shift()
        # A date that already has a shift is caught before asking for the details
        with scripted("11/09") as output:
            assert not automator.interactive_add_shift()
        assert "already exists" in output.getvalue()

        shifts = automator.load_shifts_data()["2026_11_07"]["shifts"]
        assert shifts == [
            {"date": "2026-11-09", "start_time": "8:00am", "end_time": "3:00pm"},
            {"date": "2026-11-10", "start_time": "", "end_time": "", "hours": 6.0},
            {"date": "2026-11-12", "start_time": "", "end_time": "", "hours": 4.0},
        ], shifts

        # Edit #1: new end time, so the hours are recalculated
        with scripted("1", "", "4:00pm", "", ""):
            assert automator.interactive_edit_shift()
        # Edit #2: add a rate, keep everything else
        with scripted("2", "", "", "", "50"):
            assert automator.interactive_edit_shift()
        shifts = automator.load_shifts_data()["2026_11_07"]["shifts"]
        assert shifts[0] == {"date": "2026-11-09", "start_time": "8:00am", "end_time": "4:00pm"}, shifts[0]
        assert shifts[1] == {"date": "2026-11-10", "start_time": "", "end_time": "", "hours": 6.0, "rate": 50.0}, shifts[1]

        # Delete #2 from the same numbered list
        with scripted("2", "y"):
            assert automator.interactive_delete_shift()
        assert stored_dates(automator, "2026_11_07") == ["2026-11-09", "2026-11-12"]

        # Invoiced periods can't be changed any more
        data = automator.load_shifts_data()
        data["2026_11_07"]["invoice_generated"] = True
        with quiet():
            automator.save_shifts_data(data)
        with scripted("11/13") as output:
            assert not automator.interactive_add_shift()
        assert "already been generated" in output.getvalue()
        with scripted() as output:
            assert not automator.interactive_edit_shift()
        assert "No shifts found" in output.getvalue()
    print(f"{GREEN}Add, edit and delete share one set of prompts{RESET}")


def test_force_complete():
    """Force complete finds periods with only hand-entered shifts and uses the shared shift prompts"""
    print("\nTesting force complete...")
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)
        with quiet():
            automator.add_shift_manually(date(2026, 11, 9), "8:00am", "3:00pm")

        # Option 1: this used to say "No incomplete periods found"
        with scripted("1", "y"):
            assert automator.force_complete_period()
        period = automator.load_shifts_data()["2026_11_07"]
        assert period["complete"] and period["weeks_received"] == 2 and period["forced"]
        assert automator.invoice_readiness(period) == (True, "Ready to invoice (force completed)")

        # The main menu shows it's waiting, and running 7 again points back to option 1
        with quiet() as output:
            automator.print_ready_reminder()
        assert "Ready to invoice: November 7 to November 20, 2026 (option 1)" in output.getvalue(), output.getvalue()
        with scripted("1") as output:
            assert not automator.force_complete_period()
        assert "November 7 to November 20, 2026 is already ready to invoice" in output.getvalue(), output.getvalue()

        # Option 2: create the next period; a date outside it is refused and asked again
        with scripted("2", "11/23", "y", "11/09", "11/24", "9:00am", "1:00pm", "", "", "", "y") as output:
            assert automator.force_complete_period()
        assert "isn't in this pay period" in output.getvalue()
        period = automator.load_shifts_data()["2026_11_21"]
        assert period["complete"] and stored_dates(automator, "2026_11_21") == ["2026-11-24"]
    print(f"{GREEN}Force complete works for hand-entered periods and new periods{RESET}")


class FakeIMAP:
    """Just enough of an IMAP connection to test email processing"""
    def __init__(self, messages):
        self.messages = messages  # uid -> {'from', 'raw', 'seen'}
        self.fetched = []

    def select(self, mailbox):
        return 'OK', [str(len(self.messages)).encode()]

    def uid(self, command, *args):
        command = command.lower()
        if command == 'search':
            criteria = args[-1]
            sender = re.search(r'FROM "([^"]+)"', criteria).group(1)
            unread_only = criteria.startswith('UNSEEN')
            uids = [uid for uid, message in self.messages.items()
                    if message['from'] == sender and not (unread_only and message['seen'])]
            return 'OK', [' '.join(str(uid) for uid in sorted(uids)).encode()]
        if command == 'fetch':
            uid = int(args[0])
            self.fetched.append(uid)
            raw = self.messages[uid]['raw']
            return 'OK', [(f'{uid} (UID {uid} BODY[] {{{len(raw)}}}'.encode(), raw), b')']
        if command == 'store':
            self.messages[int(args[0])]['seen'] = True
            return 'OK', [b'']
        raise AssertionError(f"Unexpected IMAP command: {command}")

    def close(self):
        pass

    def logout(self):
        pass


def schedule_email(sender, monday):
    """Old-format Homebase schedule email: Mon-Fri 8am-3pm for the week starting `monday`"""
    sunday = monday + timedelta(days=6)
    lines = ["Here's what the week looks like:", f"{monday:%m/%d} - {sunday:%m/%d} | Published by Company Name", ""]
    for offset in range(5):
        day = monday + timedelta(days=offset)
        lines += [f"{day:%A} {day:%m/%d}", "8:00am - 3:00pm", ""]
    message = MIMEText("\n".join(lines))
    message['From'] = sender
    message['Subject'] = 'Your schedule'
    return message.as_bytes()


def test_email_processing():
    """Unread schedule emails are processed oldest first; the invoice waits for the last shift to end"""
    print("\nTesting email processing...")
    new_sender, old_sender = 'noreply@joinhomebase.com', 'no-reply@joinhomebase.com'
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)  # Friday of week 1, 10pm
        imap = FakeIMAP({
            1: {'from': new_sender, 'raw': schedule_email(new_sender, date(2026, 10, 26)), 'seen': True},
            3: {'from': old_sender, 'raw': schedule_email(old_sender, date(2026, 11, 9)), 'seen': False},
            7: {'from': new_sender, 'raw': schedule_email(new_sender, date(2026, 11, 16)), 'seen': False},
        })
        automator.authenticate_gmail = lambda user, password: imap

        generated = []
        def fake_generate(period_key, *args):
            generated.append(period_key)
            return automator.mark_invoice_generated(period_key)
        automator.generate_invoice_for_period = fake_generate

        # Both weeks' schedules come in, but week 2 hasn't been worked yet
        with quiet() as output:
            assert automator.process_schedule_email("user", "pw", "sheet", recipient_email="r@example.com")
        assert imap.fetched == [3, 7], imap.fetched          # unread only, oldest first
        assert imap.messages[3]['seen'] and imap.messages[7]['seen']
        assert len(stored_dates(automator, "2026_11_07")) == 10
        assert generated == [], generated
        assert "Ready to invoice after Fri Nov 20 at 3:00pm" in output.getvalue()

        # Friday of week 2 after the last shift: nothing unread, and the period is ready
        automator.now = lambda: datetime(2026, 11, 20, 15, 30)
        with scripted("1") as output:  # 1. Generate invoice for the period
            assert automator.process_schedule_email("user", "pw", "sheet", recipient_email="r@example.com")
        assert generated == ["2026_11_07"], generated
        assert "Found pay periods ready to invoice" in output.getvalue()
        assert "No unread Homebase emails found, checking most recent" in output.getvalue()
        assert imap.fetched[-1] == 7
    print(f"{GREEN}Emails processed oldest first; invoice offered once the last shift was over{RESET}")


def test_new_email_format_end_to_end():
    """A redesigned Homebase email is read from Gmail and stored; an unreadable one is saved for checking"""
    print("\nTesting the new email format end to end...")
    sender = 'noreply@joinhomebase.com'
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)
        imap = FakeIMAP({
            4: {'from': sender, 'raw': homebase_html_email(sender, NEW_HTML_EMAIL), 'seen': False},
        })
        automator.authenticate_gmail = lambda user, password: imap
        with quiet():
            assert automator.process_schedule_email("user", "pw", "sheet", recipient_email="r@example.com")
        period = automator.load_shifts_data()["2026_11_21"]
        assert [(s["date"], s["start_time"], s["end_time"]) for s in period["shifts"]] == [
            ("2026-11-23", "8:00am", "3:00pm"), ("2026-11-24", "8:00am", "3:00pm"), ("2026-11-25", "8:00am", "3:30pm")]
        assert period["weeks_received"] == 1
        assert not os.path.exists(automator.UNPARSED_EMAIL_FILE)

        # An email the parser can't read: nothing stored, and a copy is kept to see what changed
        unreadable = homebase_html_email(sender, "<html><body><p>Your schedule changed. Open the app to see it.</p></body></html>")
        imap.messages[5] = {'from': sender, 'raw': unreadable, 'seen': False}
        with quiet() as output:
            assert not automator.process_schedule_email("user", "pw", "sheet", recipient_email="r@example.com")
        assert "No shifts found in email" in output.getvalue()
        with open(automator.UNPARSED_EMAIL_FILE, encoding="utf-8") as f:
            assert "Your schedule changed" in f.read()
    print(f"{GREEN}New layout stored correctly; unreadable emails are saved as last_unparsed_email.html{RESET}")


def test_ready_to_invoice():
    """Ready once both weeks are in and the last shift has ended, or right away if force completed"""
    print("\nTesting when a period is ready to invoice...")
    week1 = [shift(f"11/{day:02d}") for day in range(9, 14)]
    week2 = [shift(f"11/{day}") for day in range(16, 21)]
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp, now=datetime(2026, 11, 13, 16, 0))  # Friday of week 1, after work
        with quiet():
            automator.store_weekly_shifts(week1)
        period = automator.load_shifts_data()["2026_11_07"]
        # Week 1's last shift is over, but week 2 isn't in yet, so that can't be the period's last shift
        assert automator.invoice_readiness(period) == (False, "Incomplete (1/2 weeks)")

        with quiet():
            automator.store_weekly_shifts(week2)
        period = automator.load_shifts_data()["2026_11_07"]
        assert automator.invoice_readiness(period, now=datetime(2026, 11, 20, 14, 59)) == (False, "Ready to invoice after Fri Nov 20 at 3:00pm")
        assert automator.invoice_readiness(period, now=datetime(2026, 11, 20, 15, 0)) == (True, "Ready to invoice")
        assert automator.get_ready_periods() == {}  # the clock says Nov 13

        # A late finish on the last shift moves the time; manual hours with no times count from midnight
        period["shifts"][-1]["end_time"] = "5:30pm"
        assert automator.invoice_readiness(period, now=datetime(2026, 11, 20, 16, 0))[0] is False
        period["shifts"][-1].update(start_time="", end_time="", hours=7.0)
        assert automator.invoice_readiness(period, now=datetime(2026, 11, 20, 23, 0))[1] == "Ready to invoice after Sat Nov 21 at 12:00am"

        # Force complete: ready right away, even before the last shift
        with scripted("1", "y"):
            assert automator.force_complete_period()
        assert list(automator.get_ready_periods()) == ["2026_11_07"]
    print(f"{GREEN}Ready after the last shift once both weeks are in; force complete is immediate{RESET}")


def test_deleted_shift_stays_deleted():
    """A shift you delete isn't added back when the same schedule email is read again"""
    print("\nTesting deleted shifts...")
    week = [shift("11/09"), shift("11/10"), shift("11/11")]
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)
        with quiet():
            automator.store_weekly_shifts(week)
            assert automator.delete_shift_manually(date(2026, 11, 10))
            automator.store_weekly_shifts(week)  # e.g. re-read as the "most recent" email
        assert stored_dates(automator, "2026_11_07") == ["2026-11-09", "2026-11-11"]

        # Adding it back by hand works
        with quiet():
            assert automator.add_shift_manually(date(2026, 11, 10), "8:00am", "3:00pm")
        assert stored_dates(automator, "2026_11_07") == ["2026-11-09", "2026-11-10", "2026-11-11"]
    print(f"{GREEN}Deleted shifts stay deleted{RESET}")


class _Request:
    def __init__(self, result):
        self.result = result

    def execute(self):
        return self.result


class FakeDrive:
    """Stands in for the Drive API: records template copies"""
    def __init__(self):
        self.copies = []

    def files(self):
        return self

    def copy(self, fileId, body):
        self.copies.append((fileId, body))
        return _Request({'id': 'new-sheet-id'})


class FakeSheets:
    """Stands in for the Sheets API: records every batch update"""
    def __init__(self):
        self.updates = []

    def spreadsheets(self):
        return self

    def values(self):
        return self

    def batchUpdate(self, spreadsheetId, body):
        self.updates.append((spreadsheetId, body))
        return _Request({})


def test_invoice_sheet_layout():
    """The invoice goes into the template's cells (the template layout can't change)"""
    print("\nTesting invoice sheet layout...")
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)
        sheets, drive = FakeSheets(), FakeDrive()
        automator.authenticate_google_sheets = lambda: (sheets, drive)
        with open(automator.INVOICE_COUNTER_FILE, "w") as f:
            json.dump({"next_invoice_number": 39}, f)
        with quiet():
            for day in (9, 10, 11, 12, 13):
                automator.add_shift_manually(date(2026, 11, day), "8:00am", "3:00pm")

        with scripted("1"):  # review screen: looks good
            assert automator.generate_invoice_for_period("2026_11_07", "template-id", "user", "pw", "r@example.com", False)

        assert drive.copies == [("template-id", {"name": "Test Name Invoice 2026_11_20"})], drive.copies
        sheet_id, body = sheets.updates[0]
        assert sheet_id == "new-sheet-id" and body["valueInputOption"] == "USER_ENTERED"
        cells = {update["range"]: update["values"][0][0] for update in body["data"]}

        expected_ranges = {"G3", "G4", "G27", "G28", "G30"} | {f"{col}{row}" for col in "BCDEFG" for row in range(13, 27)}
        assert set(cells) == expected_ranges, sorted(set(cells) ^ expected_ranges)  # nothing else (C27 keeps its SUM)
        assert cells["G3"] == "INVOICE #0039" and cells["G4"] == "DATE: 11/20/2026"
        assert [cells[f"B{row}"] for row in (13, 15, 26)] == ["07-Nov", "09-Nov", "20-Nov"]
        assert [cells[f"{col}15"] for col in "CDEFG"] == ["8:00", "15:00", 7.0, 22.0, 154.0]   # Mon Nov 9
        assert [cells[f"{col}13"] for col in "CDEFG"] == ["", "", "", "", 0.0]                 # Sat Nov 7, day off
        assert (cells["G27"], cells["G28"], cells["G30"]) == (770.0, 100.1, 870.1)

        period = automator.load_shifts_data()["2026_11_07"]
        assert period["invoice_generated"] and period["hourly_rate"] == 22.0
        assert automator.load_invoice_counter() == 40
    print(f"{GREEN}Invoice #, date, 14 rows and totals land in the template's cells{RESET}")


def test_invoice_save_failures():
    """If the invoice counter or the period can't be saved, nothing is emailed and the retry reuses the number"""
    print("\nTesting invoice save failures...")
    with tempfile.TemporaryDirectory() as tmp:
        automator = make_automator(tmp)
        sheets, drive = FakeSheets(), FakeDrive()
        automator.authenticate_google_sheets = lambda: (sheets, drive)
        sent = []
        automator.export_and_send_invoice = lambda sheet_id, period, number, *rest: sent.append(number) or True
        with open(automator.INVOICE_COUNTER_FILE, "w") as f:
            json.dump({"next_invoice_number": 39}, f)
        with quiet():
            for day in (9, 10, 11):
                automator.add_shift_manually(date(2026, 11, day), "8:00am", "3:00pm")

        def generate():
            with scripted("1") as output:  # review screen: looks good
                ok = automator.generate_invoice_for_period("2026_11_07", "template-id", "user", "pw", "r@example.com", True)
            return ok, output.getvalue()

        # The counter can't be saved: stop before marking or emailing, so #0039 isn't used twice
        real_save_counter = automator.save_invoice_counter
        automator.save_invoice_counter = lambda number: False
        ok, output = generate()
        assert not ok and "the invoice counter couldn't be saved" in output, output
        automator.save_invoice_counter = real_save_counter
        assert sent == [] and automator.load_invoice_counter() == 39
        assert not automator.load_shifts_data()["2026_11_07"]["invoice_generated"]

        # The period can't be marked: stop before emailing, and give the number back
        real_save_shifts = automator.save_shifts_data
        automator.save_shifts_data = lambda data: False
        ok, output = generate()
        assert not ok and "it will reuse #0039" in output, output
        automator.save_shifts_data = real_save_shifts
        assert sent == [] and automator.load_invoice_counter() == 39
        assert not automator.load_shifts_data()["2026_11_07"]["invoice_generated"]

        # Once saving works again, the retry goes out once, as #0039
        ok, output = generate()
        assert ok, output
        assert sent == [39] and automator.load_invoice_counter() == 40
        assert automator.load_shifts_data()["2026_11_07"]["invoice_generated"]
        assert sheets.updates[-1][1]["data"][0] == {"range": "G3", "values": [["INVOICE #0039"]]}
    print(f"{GREEN}Failed saves stop the invoice before it's emailed, and the retry keeps the number{RESET}")


def test_demo_mode():
    """demo.py runs the real menu on the sample emails: invoices the complete period, skips the re-sent week, emails nothing"""
    print("\nTesting demo mode...")
    import invoice
    from src.demo import main as run_demo
    with tempfile.TemporaryDirectory() as tmp:
        output_dir = os.path.join(tmp, "output")
        # Menu 1 (process emails), 1 (looks good), y (send), then 8 (exit)
        with scripted("1", "1", "y", "8") as output:
            automator = run_demo(data_dir=tmp, output_dir=output_dir)
        assert invoice.BiWeeklyInvoiceAutomator is BiWeeklyInvoiceAutomator  # the real class is put back
        data = automator.load_shifts_data()
        assert data["2026_11_07"]["invoice_generated"]
        assert len(data["2026_11_07"]["shifts"]) == 10  # the open shift on offer isn't counted
        assert data["2026_11_21"]["weeks_received"] == 1  # the next period has started, not ready yet
        text = output.getvalue()
        assert "INVOICE #0003" in text and "$1,935.13" in text, text
        assert "already stored and invoice has been generated" in text  # the re-sent week changes nothing
        assert "no email sent" in text
        assert os.listdir(output_dir) == ["Alex Sample Invoice 2026_11_20.csv"]
    print(f"{GREEN}Demo mode invoiced the sample period in a temporary folder and sent nothing{RESET}")


TESTS = [
    ("Environment Variables", test_environment_variables),
    ("Automator Initialization", test_automator_initialization),
    ("Time Calculations", test_time_calculations),
    ("Pay Period Calculation", test_pay_period_calculation),
    ("Email Parsing", test_email_parsing),
    ("File Operations", test_file_operations),
    ("Year Rollover", test_year_rollover),
    ("Old Data Upgrade", test_legacy_data_upgrade),
    ("Data File Protection", test_data_file_protection),
    ("Week Counting", test_week_counting),
    ("Invoice Rows and Totals", test_invoice_rows_and_totals),
    ("Add/Edit/Delete Shifts", test_add_edit_delete),
    ("Force Complete", test_force_complete),
    ("Email Processing", test_email_processing),
    ("New Email Format", test_new_email_format_end_to_end),
    ("Ready to Invoice", test_ready_to_invoice),
    ("Deleted Shifts", test_deleted_shift_stays_deleted),
    ("Invoice Sheet Layout", test_invoice_sheet_layout),
    ("Invoice Save Failures", test_invoice_save_failures),
    ("Demo Mode", test_demo_mode),
]


def run_all_tests():
    """Run all tests and report results"""
    print("Starting functionality tests...\n")

    results = []

    for test_name, test_func in TESTS:
        try:
            test_func()
            results.append((test_name, True))
        except Exception as e:
            print(f"{RED}{test_name} failed: {e or type(e).__name__}{RESET}")
            results.append((test_name, False))

    # Summary
    print("\n" + "="*50)
    print("TEST RESULTS SUMMARY")
    print("="*50)

    passed = 0
    total = len(results)

    for test_name, success in results:
        status = f"{GREEN}PASS{RESET}" if success else f"{RED}FAIL{RESET}"
        print(f"{status} {test_name}")
        if success:
            passed += 1

    print(f"\nTests passed: {passed}/{total}")

    if passed == total:
        print(f"{GREEN}All tests passed! Your system is ready to use.{RESET}")
    else:
        print(f"{RED}Some tests failed. Please check the issues above.{RESET}")

    return passed == total


if __name__ == "__main__":
    sys.exit(0 if run_all_tests() else 1)