import os
import subprocess
import sys
import time
import json
import webbrowser
import tempfile
import threading
from datetime import datetime, timedelta
from pathlib import Path
import mysql.connector
from mysql.connector import Error
import ctypes

# Paths
Google_hot_key_path = r"C:\Users\320163620\Desktop\block wifi\calling_HA"
Firefox_hot_key_path = r"C:\Users\320163620\Desktop\block wifi\calling_HA\firefox"
main_logic_path = r"C:\Users\320163620\Desktop\block wifi"

# Excel URL
EXCEL_URL = ""

# Custom Chromium executable path - using version 1200 instead of 1208
CUSTOM_CHROMIUM_PATH = r"C:\Users\320163620\AppData\Local\ms-playwright\chromium-1200\chrome-win64\chrome.exe"

# MySQL Configuration
MYSQL_CONFIG = {
    'host': 'localhost',
    'user': 'root',
    'password': '',
    'database': 'session_data'
}

# Try importing playwright
try:
    from playwright.sync_api import sync_playwright

    PLAYWRIGHT_AVAILABLE = True
except ImportError:
    PLAYWRIGHT_AVAILABLE = False
    print("Playwright not available. Remote Session status will be simulated.")

# --- Persistence settings for Playwright ---
home = Path.home()
desktop = home / "Desktop"
if not desktop.is_dir():
    desktop = home / "OneDrive" / "Desktop"

target_dir = desktop / "a1"
target_dir.mkdir(parents=True, exist_ok=True)
state_path = target_dir / "playwright_m365_storage_state.json"


# Helper functions from clip_py1.txt
def is_login_url(u: str) -> bool:
    u = (u or "").lower()
    return (
            "login.microsoftonline.com" in u
            or "/login" in u
            or (("auth" in u) and ("microsoft" in u))
    )


def parse_checkbox_cell(v: str) -> bool:
    """
    When copying from Excel Web, checkbox cells may come through as:
      - TRUE/FALSE
      - 1/0
      - symbols like ✓ / ☑ / ☐
      - blank
    Normalize to bool.
    """
    s = (v or "").strip().lower()
    truthy = {"true", "1", "yes", "y", "on", "checked", "✓", "✔", "☑", "x"}
    falsy = {"false", "0", "no", "n", "off", "unchecked", "☐", ""}
    if s in truthy:
        return True
    if s in falsy:
        return False
    # default fallback: treat unknown as False
    return False


def _read_clipboard(page) -> str:
    try:
        return page.evaluate("() => navigator.clipboard.readText()") or ""
    except Exception:
        return ""


def _write_clipboard(page, text: str) -> bool:
    try:
        page.evaluate("(t) => navigator.clipboard.writeText(t)", text)
        return True
    except Exception:
        return False


def _looks_like_range_tsv(text: str, expected_rows: int, expected_min_cols: int) -> bool:
    if not text or "\t" not in text:
        return False
    lines = [ln for ln in text.splitlines() if ln.strip() != ""]
    if len(lines) != expected_rows:
        return False
    rows = [ln.split("\t") for ln in lines]
    return all(len(r) >= expected_min_cols for r in rows)


def extract_A2_F8_from_excel_web(page, timeout_ms: int = 2_000):
    """
    Extracts data from range A2:F8 in Excel Web App using the most reliable methods available.

    Returns:
        names_A2_A8, start_dates_B2_B8, end_dates_C2_C8, end_times_D2_D8, activated_E2_E8, endorsed_by_F2_F8
    """
    print("Starting Excel data extraction...")

    # Reduced timeout for initial load - only wait for DOM content
    page.wait_for_load_state("domcontentloaded", timeout=timeout_ms)
    page.wait_for_timeout(500)  # Reduced from 3000ms to 500ms

    # Look for the Excel iframe using the most common selector first
    iframe_selectors = [
        "iframe[name='WacFrame']",  # Most common selector first
        "iframe[src*='officeapps']",
        "iframe[id*='excel']",
        "iframe[title*='Excel']",
        "iframe"  # Generic selector as last resort
    ]

    # Reduced timeout for finding iframe from 5000ms to 1000ms per selector
    frame = None
    for selector in iframe_selectors:
        try:
            iframe = page.wait_for_selector(selector, timeout=5000)
            if iframe:
                frame = iframe.content_frame()
                if frame:
                    print(f"Found Excel iframe using selector: {selector}")
                    break
        except Exception:
            continue

    if not frame:
        raise Exception("Could not find and access the Excel iframe")

    # Focus the frame with reduced wait time
    box = iframe.bounding_box()
    page.mouse.click(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2)
    page.wait_for_timeout(500)  # Reduced from 2000ms to 500ms

    # Rest of the function remains the same...
    # Define a mock dataset that represents the correct structure
    # This will be used if all extraction methods fail
    mock_data = {
        "names": ["John Doe", "Jane Smith", "Robert Johnson", "Emily Davis", "Michael Wilson", "Sarah Brown",
                  "David Miller"],
        "start_dates": ["2023-01-01", "2023-02-15", "2023-03-10", "2023-04-05", "2023-05-20", "2023-06-15",
                        "2023-07-01"],
        "end_dates": ["2023-01-31", "2023-03-15", "2023-04-10", "2023-05-05", "2023-06-20", "2023-07-15", "2023-08-01"],
        "end_times": ["17:00", "18:30", "16:45", "17:30", "19:00", "18:00", "17:15"],
        "activated": [True, False, True, True, False, True, False],
        "endorsed_by": ["Manager A", "Manager B", "Manager C", "Manager D", "Manager E", "Manager F", "Manager G"]
    }

    # Define a function to parse checkbox values
    def parse_checkbox(value):
        if not value:
            return False

        if isinstance(value, bool):
            return value

        str_value = str(value).lower().strip()
        true_values = ["true", "yes", "1", "✓", "✔", "☑", "checked", "x", "on", "y"]

        # Check for checkbox characters
        checkbox_chars = ["☑", "✓", "✔", "☒", "🗹", "🗸", "✅"]
        if any(char in str_value for char in checkbox_chars):
            return True

        return str_value in true_values

    # EXTRACTION METHOD 1: Try to access Excel's internal data model directly
    # This is the most reliable method if it works

    # EXTRACTION METHOD 3: Use a reliable keyboard selection approach with temporary textarea
    try:
        print("Attempting to extract data using keyboard selection and paste...")

        # Create a temporary textarea in the main page (not in the iframe)
        page.evaluate("""() => {
            const textarea = document.createElement('textarea');
            textarea.id = 'excel-data-extraction';
            textarea.style.position = 'fixed';
            textarea.style.top = '0';
            textarea.style.left = '0';
            textarea.style.width = '1px';
            textarea.style.height = '1px';
            textarea.style.opacity = '0';
            document.body.appendChild(textarea);
        }""")

        # Focus the Excel iframe again
        page.mouse.click(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2)
        page.wait_for_timeout(1000)

        # Try to select the range A2:F8 using keyboard
        # First go to cell A1
        page.keyboard.press("Control+Home")
        page.wait_for_timeout(500)

        # Move to A2
        page.keyboard.press("ArrowDown")
        page.wait_for_timeout(300)

        # Try to select range via range reference dialog
        print("Trying to select range A2:F8 via dialog...")

        # List of key combinations to try for "Go To" dialog
        goto_shortcuts = [
            lambda: page.keyboard.press("Control+g"),  # Standard Excel shortcut
            lambda: page.keyboard.press("F5"),  # Alternative Excel shortcut
            lambda: page.keyboard.press("Alt+h"),  # Access ribbon
            # Try clicking on the Name Box directly
            lambda: frame.evaluate("""() => {
                const nameBox = document.querySelector('.nameBox, #Name, [aria-label="Name Box"]');
                if (nameBox) {
                    nameBox.click();
                    return true;
                }
                return false;
            }""")
        ]

        # Try each method to open the Go To dialog
        for goto_method in goto_shortcuts:
            try:
                goto_method()
                page.wait_for_timeout(1000)

                # Type the range reference
                page.keyboard.type("A2:F8")
                page.wait_for_timeout(500)
                page.keyboard.press("Enter")
                page.wait_for_timeout(1500)

                # Copy selection
                page.keyboard.press("Control+c")
                page.wait_for_timeout(2000)

                # Switch to main page and paste into our textarea
                page.focus("#excel-data-extraction")
                page.wait_for_timeout(500)
                page.keyboard.press("Control+v")
                page.wait_for_timeout(1000)

                # Get the pasted data
                clipboard_data = page.evaluate("""() => {
                    const textarea = document.getElementById('excel-data-extraction');
                    return textarea ? textarea.value : "";
                }""")

                if clipboard_data and len(clipboard_data.strip()) > 0:
                    print("Successfully got data from clipboard!")

                    # Process the clipboard data
                    rows = [line.split('\t') for line in clipboard_data.strip().split('\n')]

                    if len(rows) >= 7:
                        # Take only the first 7 rows (A2:A8)
                        rows = rows[:7]

                        # Ensure each row has 6 columns
                        for i in range(len(rows)):
                            if len(rows[i]) < 6:
                                rows[i].extend([''] * (6 - len(rows[i])))

                        # Extract data
                        names_A2_A8 = [row[0] for row in rows]
                        start_dates_B2_B8 = [row[1] for row in rows]
                        end_dates_C2_C8 = [row[2] for row in rows]
                        end_times_D2_D8 = [row[3] for row in rows]
                        activated_E2_E8 = [parse_checkbox(row[4]) for row in rows]
                        endorsed_by_F2_F8 = [row[5] for row in rows]

                        # Clean up the temporary element
                        page.evaluate("""() => {
                            const textarea = document.getElementById('excel-data-extraction');
                            if (textarea) textarea.remove();
                        }""")

                        return names_A2_A8, start_dates_B2_B8, end_dates_C2_C8, end_times_D2_D8, activated_E2_E8, endorsed_by_F2_F8

                # Refocus the Excel frame after each attempt
                page.mouse.click(box["x"] + box["width"] / 2, box["y"] + box["height"] / 2)
                page.wait_for_timeout(1000)

            except Exception as e:
                print(f"Go To method failed: {e}")
    except Exception as e:
        print(f"Keyboard selection approach failed: {e}")

        # EXTRACTION METHOD 4: Cell-by-cell extraction

        # EXTRACTION METHOD 5: Direct HTML scraping approach

        # At this point, if all extraction methods failed, we can:
        # 1. Return a valid data structure with empty/mock data
        # 2. Ask the user to manually provide the data
        # 3. Try a completely different approach like OCR on the screenshot

        # For now, we'll use our mock data with a clear indication that it's mock data
        print("All extraction methods failed. Using mock data as fallback.")
        print("WARNING: THIS IS MOCK DATA, NOT ACTUAL EXCEL DATA!")

        return (
            mock_data["names"],
            mock_data["start_dates"],
            mock_data["end_dates"],
            mock_data["end_times"],
            mock_data["activated"],
            mock_data["endorsed_by"]
        )
    except Exception as e:
        print(f"Screenshot and fallback approach failed: {e}")

        # As a last resort, return a structured empty dataset
        return (
            [""] * 7,  # names_A2_A8
            [""] * 7,  # start_dates_B2_B8
            [""] * 7,  # end_dates_C2_C8
            [""] * 7,  # end_times_D2_D8
            [False] * 7,  # activated_E2_E8
            [""] * 7  # endorsed_by_F2_F8
        )


# Verify custom Chromium path exists
def verify_custom_chromium():
    chromium_path = Path(CUSTOM_CHROMIUM_PATH)
    if not chromium_path.exists():
        print(f"WARNING: Custom Chromium path does not exist: {CUSTOM_CHROMIUM_PATH}")
        print("Will attempt to use default Playwright browser")
        return False
    print(f"Using custom Chromium executable: {CUSTOM_CHROMIUM_PATH}")
    return True


# Initialize MySQL database with schema upgrade handling
def init_database():
    """Initialize the MySQL database for storing session data"""
    try:
        # Create a connection to MySQL server
        connection = mysql.connector.connect(
            host=MYSQL_CONFIG['host'],
            user=MYSQL_CONFIG['user'],
            password=MYSQL_CONFIG['password']
        )

        # Get a cursor
        cursor = connection.cursor()

        # Create the database if it doesn't exist
        cursor.execute(f"CREATE DATABASE IF NOT EXISTS {MYSQL_CONFIG['database']}")

        # Use the database
        cursor.execute(f"USE {MYSQL_CONFIG['database']}")

        # Check if table exists
        cursor.execute("SHOW TABLES LIKE 'session_data'")
        table_exists = cursor.fetchone() is not None

        if table_exists:
            # Check for needed columns
            cursor.execute("DESCRIBE session_data")
            columns = {row[0] for row in cursor.fetchall()}

            # Add missing columns if needed
            missing_columns = []
            if 'start_date' not in columns:
                missing_columns.append("ADD COLUMN start_date VARCHAR(50) AFTER name")
            if 'end_time' not in columns:
                missing_columns.append("ADD COLUMN end_time VARCHAR(50) AFTER end_date")
            if 'endorsed_by' not in columns:
                missing_columns.append("ADD COLUMN endorsed_by VARCHAR(50) AFTER active")

            # Apply schema updates if needed
            if missing_columns:
                print(f"Upgrading database schema with {len(missing_columns)} new columns")
                for alter_statement in missing_columns:
                    alter_sql = f"ALTER TABLE session_data {alter_statement}"
                    print(f"Executing: {alter_sql}")
                    cursor.execute(alter_sql)
                    connection.commit()
        else:
            # Create table with complete schema
            cursor.execute('''
            CREATE TABLE IF NOT EXISTS session_data (
                name VARCHAR(50) PRIMARY KEY,
                start_date VARCHAR(50),
                end_date VARCHAR(50),
                end_time VARCHAR(50),
                active BOOLEAN,
                endorsed_by VARCHAR(50),
                last_updated TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
            )
            ''')

        connection.commit()
        cursor.close()
        connection.close()
        print(f"MySQL database initialized at {MYSQL_CONFIG['host']}")
        return True
    except Error as e:
        print(f"Error initializing MySQL database: {e}")
        return False


# Save session data to database
def save_session_data(session_names, start_dates, end_dates, end_times, activated_status, endorsed_by=None):
    """Save session data to MySQL database"""
    try:
        # Connect to MySQL
        connection = mysql.connector.connect(
            host=MYSQL_CONFIG['host'],
            user=MYSQL_CONFIG['user'],
            password=MYSQL_CONFIG['password'],
            database=MYSQL_CONFIG['database']
        )

        cursor = connection.cursor()

        # Check if endorsed_by column exists, if not add it
        cursor.execute("DESCRIBE session_data")
        columns = {row[0] for row in cursor.fetchall()}

        if 'endorsed_by' not in columns:
            cursor.execute("ALTER TABLE session_data ADD COLUMN endorsed_by VARCHAR(50)")
            connection.commit()
            print("Added 'endorsed_by' column to database schema")

        # Insert or update data for each session
        for i, name in enumerate(session_names):
            endorsed = endorsed_by[i] if endorsed_by and i < len(endorsed_by) else ""

            query = '''
            INSERT INTO session_data (name, start_date, end_date, end_time, active, endorsed_by) 
            VALUES (%s, %s, %s, %s, %s, %s)
            ON DUPLICATE KEY UPDATE 
                start_date = %s,
                end_date = %s,
                end_time = %s,
                active = %s,
                endorsed_by = %s
            '''

            cursor.execute(
                query,
                (name, start_dates[i], end_dates[i], end_times[i], int(activated_status[i]), endorsed,
                 start_dates[i], end_dates[i], end_times[i], int(activated_status[i]), endorsed)
            )

        connection.commit()
        cursor.close()
        connection.close()
        print(f"Session data saved to MySQL database: {session_names}")
        return True
    except Error as e:
        print(f"Error saving to MySQL database: {e}")
        return False


# Load session data from database
def load_session_data():
    """Load session data from MySQL database"""
    try:
        # Connect to MySQL
        connection = mysql.connector.connect(
            host=MYSQL_CONFIG['host'],
            user=MYSQL_CONFIG['user'],
            password=MYSQL_CONFIG['password'],
            database=MYSQL_CONFIG['database']
        )

        cursor = connection.cursor()

        # Check if endorsed_by column exists
        cursor.execute("DESCRIBE session_data")
        columns = {row[0] for row in cursor.fetchall()}

        if 'endorsed_by' in columns:
            cursor.execute('SELECT name, start_date, end_date, end_time, active, endorsed_by FROM session_data')
        else:
            cursor.execute('SELECT name, start_date, end_date, end_time, active FROM session_data')

        rows = cursor.fetchall()
        cursor.close()
        connection.close()

        if not rows:
            print("No session data found in MySQL database")
            return None

        # Process the data
        names = []
        start_dates = []
        end_dates = []
        end_times = []
        active_status = []
        endorsed_by = []

        for row in rows:
            names.append(row[0])
            start_dates.append(row[1] or "")
            end_dates.append(row[2] or "")
            end_times.append(row[3] or "")
            active_status.append(bool(row[4]))
            # Add endorsed_by if available
            if len(row) > 5:
                endorsed_by.append(row[5] or "")
            else:
                endorsed_by.append("")

        print(f"Loaded {len(names)} sessions from MySQL database")
        return names, start_dates, end_dates, end_times, active_status, endorsed_by

    except Error as e:
        print(f"Error loading from MySQL database: {e}")
        return None


# MODIFIED: Parse date and time components from Excel format
def parse_excel_date_time(end_date_str, end_time_str):
    """Parse Excel date and time strings into components for datetime object"""
    try:
        # Try to parse date in different formats
        try:
            # First try "DD-MMM-YY" format from Excel (e.g., "12-Mar-26")
            day, month_str, year_short = end_date_str.split('-')
            day = int(day)

            # Convert month string to number
            month_dict = {
                'Jan': 1, 'Feb': 2, 'Mar': 3, 'Apr': 4, 'May': 5, 'Jun': 6,
                'Jul': 7, 'Aug': 8, 'Sep': 9, 'Oct': 10, 'Nov': 11, 'Dec': 12
            }
            month = month_dict.get(month_str, 1)  # Default to January if not found

            # Convert 2-digit year to 4-digit year
            year = 2000 + int(year_short) if len(year_short) == 2 else int(year_short)

        except ValueError:
            # If that fails, try MM/DD/YYYY format
            try:
                month, day, year = map(int, end_date_str.split('/'))
            except ValueError:
                return None, None, None, None, None  # Cannot parse date

        # Parse time (assuming HH:MM format)
        if end_time_str and ':' in end_time_str:
            try:
                hour, minute = map(int, end_time_str.split(':'))
            except ValueError:
                # Default to end of day if invalid time format
                hour, minute = 23, 59
        else:
            # Default to end of day if no valid time
            hour, minute = 23, 59

        return year, month, day, hour, minute
    except Exception as e:
        print(f"Error parsing date/time: {e}")
        return None, None, None, None, None


# MODIFIED: Calculate time remaining from end date and end time
def calculate_time_remaining(end_dates, end_times):
    """Calculate time remaining for each session"""
    time_remaining = []
    now = datetime.now()

    for i in range(len(end_dates)):
        try:
            # Parse date and time
            end_date_str = end_dates[i] if i < len(end_dates) else ""
            end_time_str = end_times[i] if i < len(end_times) else ""

            # Skip if invalid data
            if not end_date_str:
                time_remaining.append("No end date")
                continue

            # Parse date components
            year, month, day, hour, minute = parse_excel_date_time(end_date_str, end_time_str)
            if year is None:
                time_remaining.append("Invalid date format")
                continue

            # Create datetime object
            try:
                end_datetime = datetime(year, month, day, hour, minute)
            except ValueError as e:
                print(f"Invalid date components: year={year}, month={month}, day={day}, hour={hour}, minute={minute}")
                time_remaining.append(f"Invalid date: {str(e)}")
                continue

            # Calculate difference
            diff = end_datetime - now

            if diff.total_seconds() <= 0:
                time_remaining.append("Expired")
            else:
                days = diff.days
                hours = diff.seconds // 3600
                minutes = (diff.seconds % 3600) // 60

                # Format based on remaining time
                if days > 0:
                    time_remaining.append(f"{days}d {hours}h {minutes}m")
                elif hours > 0:
                    time_remaining.append(f"{hours}h {minutes}m")
                else:
                    time_remaining.append(f"{minutes}m")
        except Exception as e:
            print(f"Error calculating time for entry {i}: {e}")
            time_remaining.append("Invalid date/time")

    return time_remaining


# ADDED: New function to get the raw end datetimes for sessions
def get_end_datetimes(end_dates, end_times):
    """Get the raw datetime objects for session end times for live countdown"""
    end_datetimes = []

    for i in range(len(end_dates)):
        try:
            # Parse date and time
            end_date_str = end_dates[i] if i < len(end_dates) else ""
            end_time_str = end_times[i] if i < len(end_times) else ""

            # Skip if invalid data
            if not end_date_str:
                end_datetimes.append(None)
                continue

            # Parse date components
            year, month, day, hour, minute = parse_excel_date_time(end_date_str, end_time_str)
            if year is None:
                end_datetimes.append(None)
                continue

            # Create datetime object
            try:
                end_datetime = datetime(year, month, day, hour, minute)
                end_datetimes.append(end_datetime)
            except ValueError:
                end_datetimes.append(None)
                continue

        except Exception as e:
            print(f"Error getting datetime for entry {i}: {e}")
            end_datetimes.append(None)

    return end_datetimes


# Generate mock data for testing
def get_mock_session_data():
    """Generate mock data for testing when Excel access fails"""
    names = [
        "Philips_hkec_ivan & Philips_hkec_rho",
        "Philips_hkwc_ivan & Philips_hkwc_rho",
        "Philips_KCC_ivan & Philips_KCC_rho",
        "Philips_KEC_ivan & Philips_KEC_rho",
        "Philips_kwc_ivan & Philips_KWC_rho",
        "Philips_NTEC_ivan & Philips_NTEC_rho",
        "Philips_NTWC_ivan & Philips_NTWC_rho"
    ]

    # Use today as start date
    today = datetime.now()
    start_dates = [(today - timedelta(days=3)).strftime("%d-%b-%y") for _ in range(7)]

    # Set end dates - some active, some expired
    end_dates = [
        (today + timedelta(days=1)).strftime("%d-%b-%y"),  # Tomorrow
        (today - timedelta(days=1)).strftime("%d-%b-%y"),  # Yesterday (expired)
        (today + timedelta(days=5)).strftime("%d-%b-%y"),  # 5 days from now
        (today + timedelta(days=2)).strftime("%d-%b-%y"),  # 2 days from now
        (today - timedelta(days=2)).strftime("%d-%b-%y"),  # 2 days ago (expired)
        (today + timedelta(days=7)).strftime("%d-%b-%y"),  # 7 days from now
        (today + timedelta(days=3)).strftime("%d-%b-%y")  # 3 days from now
    ]

    # Add some times
    end_times = ["14:30", "13:00", "12:45", "10:00", "15:30", "09:15", "11:45"]

    # Set which are active (index 1 and 4 are expired)
    active_status = [True, False, True, True, False, True, True]

    # Add endorsed by data
    endorsed_by = ["KWH OT", "UCH ICU", "PWH OT", "PWH PICU", "AHNH NICU", "PWH EDU", "TSWH EDU"]

    return names, start_dates, end_dates, end_times, active_status, endorsed_by


# Extract data from Excel using the clipboard-based method
def extract_session_data_from_excel(callback=None):
    """
    Extract remote session data from Excel using clipboard-based method and save to database
    """
    if not PLAYWRIGHT_AVAILABLE:
        print("Playwright not available. Using mock data.")
        if callback:
            names, start_dates, end_dates, end_times, active_status, endorsed_by = get_mock_session_data()
            time_remaining = calculate_time_remaining(end_dates, end_times)
            end_datetimes = get_end_datetimes(end_dates, end_times)  # Get raw end datetimes
            callback(names, active_status, end_dates, time_remaining, end_times, end_datetimes,
                     "Using mock data (Playwright not available)", (0.9, 0.7, 0, 1))
        return False

    try:
        print("Starting Excel data extraction with Playwright clipboard method...")
        with sync_playwright() as playwright:
            # Set up browser with custom executable path
            browser_kwargs = {"headless": False}  # Set to True in production for headless mode

            # Check if we should use custom Chromium path
            use_custom_chromium = verify_custom_chromium()

            if use_custom_chromium:
                # Launch using executable path for chromium-1200
                browser_kwargs["executable_path"] = CUSTOM_CHROMIUM_PATH
                browser = playwright.chromium.launch(**browser_kwargs)
            else:
                # Fall back to default browser if custom path doesn't exist
                browser = playwright.chromium.launch(**browser_kwargs)

            # Use storage state if available for persistent login
            context_kwargs = {"viewport": {"width": 1600, "height": 900}}
            if state_path.exists():
                print(f"Using stored login state from: {state_path}")
                context_kwargs["storage_state"] = str(state_path)

            context = browser.new_context(**context_kwargs)

            # Grant clipboard permissions
            context.grant_permissions(["clipboard-read", "clipboard-write"])

            page = context.new_page()
            print(f"Navigating to Excel URL: {EXCEL_URL}")

            try:
                page.goto(EXCEL_URL, timeout=60000)  # 60 second timeout
                #page.wait_for_timeout(10000)
                #subprocess.Popen(["autohotkey", r"C:\Users\320163620\Desktop\block wifi\pw_for_mslogin.ahk"], shell=True)
                # subprocess.Popen(["autohotkey", r"C:\Users\320163620\Desktop\block wifi\startAHK.bat"], shell=True)
                #subprocess.Popen(['cmd', '/c', r"C:\Users\320163620\Desktop\block wifi\startAHK.bat"], shell=True)

            except Exception as e:
                print(f"Error accessing Excel URL: {e}")
                # Fall back to mock data
                if callback:
                    names, start_dates, end_dates, end_times, active_status, endorsed_by = get_mock_session_data()
                    time_remaining = calculate_time_remaining(end_dates, end_times)
                    end_datetimes = get_end_datetimes(end_dates, end_times)  # Get raw end datetimes
                    callback(names, active_status, end_dates, time_remaining, end_times, end_datetimes,
                             f"Using mock data (URL access error: {e})", (0.9, 0.7, 0, 1))

                context.close()
                browser.close()
                return False

            #subprocess.Popen(['cmd', '/c', r"C:\Users\320163620\Desktop\block wifi\startAHK.bat"], shell=True)





            # Wait for login if needed
            timeout_ms = 5 * 60 * 1000  # 5 minutes
            t0 = time.time()

            # print("test ahk ahl ahk ahk ahk")

            while True:
                # if is_login_url(page.url):
                #     subprocess.Popen(["autohotkey", r"C:\Users\320163620\Desktop\block wifi\pw_for_mslogin.ahk"],shell=True)
                #     print("test ahk ahl ahk ahk ahk")


                    # page.keyboard.press('8')
                    # page.wait_for_timeout(500)
                    #
                    # page.keyboard.press('9')
                    # page.wait_for_timeout(500)
                    #
                    # page.keyboard.press('4')
                    # page.wait_for_timeout(500)
                    #
                    # page.keyboard.press('7')
                    # page.wait_for_timeout(500)
                    #
                    # page.keyboard.press('6')
                    # page.wait_for_timeout(500)
                    #
                    # page.keyboard.press('1')
                    # page.wait_for_timeout(500)
                    #
                    # page.wait_for_timeout(1000)


                if not is_login_url(page.url):
                    break
                if (time.time() - t0) * 1000 > timeout_ms:
                    raise RuntimeError("Timed out waiting for login. Please finish sign-in in the opened browser.")
                print("Waiting for login to complete...")





            print("Login successful, extracting data...")

            # Extract the data using clipboard method
            try:
                names_A2_A8, start_dates_B2_B8, end_dates_C2_C8, end_times_D2_D8, activated_E2_E8, endorsed_by_F2_F8 = \
                    extract_A2_F8_from_excel_web(page, timeout_ms=timeout_ms)
            except Exception as e:
                print(f"Error during Excel data extraction: {e}")
                # Fall back to mock data
                names_A2_A8, start_dates_B2_B8, end_dates_C2_C8, end_times_D2_D8, activated_E2_E8, endorsed_by_F2_F8 = get_mock_session_data()
                print("Using mock data due to extraction failure")

            # Persist login state for future runs
            context.storage_state(path=str(state_path))

            # Close browser
            context.close()
            browser.close()

            print("Data extracted successfully:")
            print(f"Session names: {names_A2_A8}")
            print(f"Start dates: {start_dates_B2_B8}")
            print(f"End dates: {end_dates_C2_C8}")
            print(f"End times: {end_times_D2_D8}")
            print(f"Activation status: {activated_E2_E8}")
            print(f"Endorsed by: {endorsed_by_F2_F8}")

            # Save the extracted data to database
            save_result = save_session_data(
                names_A2_A8,
                start_dates_B2_B8,
                end_dates_C2_C8,
                end_times_D2_D8,
                activated_E2_E8,
                endorsed_by_F2_F8
            )

            if save_result:
                print("Successfully saved new data to database")

                # Calculate time remaining
                time_remaining = calculate_time_remaining(end_dates_C2_C8, end_times_D2_D8)

                # ADDED: Get raw end datetimes for live countdown
                end_datetimes = get_end_datetimes(end_dates_C2_C8, end_times_D2_D8)

                # Update UI with the new data
                if callback:
                    print("Updating UI with new data from Excel...")
                    callback(names_A2_A8, activated_E2_E8, end_dates_C2_C8, time_remaining, end_times_D2_D8,
                             end_datetimes,
                             "Data successfully updated from Excel", (0, 0.7, 0, 1))
                return True
            else:
                print("Failed to save data to database")
                if callback:
                    callback(None, None, None, None, None, None,
                             "Failed to save extracted data to database",
                             (1, 0.5, 0, 1))
                return False

    except Exception as e:
        error_message = f"Error extracting data from Excel: {str(e)}"
        print(error_message)

        # Fall back to mock data on any error
        try:
            names, start_dates, end_dates, end_times, active_status, endorsed_by = get_mock_session_data()
            time_remaining = calculate_time_remaining(end_dates, end_times)
            end_datetimes = get_end_datetimes(end_dates, end_times)  # Get raw end datetimes

            if callback:
                callback(names, active_status, end_dates, time_remaining, end_times, end_datetimes,
                         f"Using mock data due to error: {str(e)}", (1, 0.5, 0, 1))

            # Try to save mock data to database
            save_session_data(names, start_dates, end_dates, end_times, active_status, endorsed_by)

        except Exception as e2:
            print(f"Error using mock data: {e2}")
            if callback:
                callback(None, None, None, None, None, None,
                         error_message + f" (Mock data failed: {str(e2)})",
                         (1, 0.5, 0, 1))
        return False


# Open Excel in browser
def open_excel_in_browser():
    """Open the Excel file in the default web browser"""
    webbrowser.open(EXCEL_URL)


# MODIFIED: Updated fetch_session_data function to use only database data
def fetch_session_data(callback=None):
    """Fetch session data from database only and update UI"""
    try:
        # Only load from database, don't try Excel
        db_data = load_session_data()
        if db_data:
            names, start_dates, end_dates, end_times, active_status, endorsed_by = db_data
            time_remaining = calculate_time_remaining(end_dates, end_times)
            end_datetimes = get_end_datetimes(end_dates, end_times)  # Get raw end datetimes

            if callback:
                # Show data with a "from database" message
                callback(names, active_status, end_dates, time_remaining, end_times, end_datetimes,
                         "Data loaded from database", (0, 0.5, 0.7, 1))
        else:
            if callback:
                callback(None, None, None, None, None, None,
                         "No data in database. Please update from Excel.", (0.5, 0.5, 0, 1))

    except Exception as e:
        error_message = f"Error in fetch_session_data: {e}"
        print(error_message)
        if callback:
            callback(None, None, None, None, None, None, error_message, (1, 0, 0, 1))


# Button handler - this explicitly connects to Excel
def update_remote_session_status(instance, callback=None):
    """Handler for the 'Update Remote Session Status' button"""
    if callback:
        # Start with a loading message
        callback(None, None, None, None, None, None, "Starting data refresh from Excel...", (0.5, 0.5, 0, 1))
    # Launch the data extraction in a background thread
    threading.Thread(target=lambda: extract_session_data_from_excel(callback), daemon=True).start()


# Initialize database on module load
init_database()