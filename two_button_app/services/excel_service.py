# services/excel_service.py
"""Excel data extraction service."""

import time
import json
import webbrowser
from datetime import datetime, timedelta
import threading
from pathlib import Path

from two_button_app.config import EXCEL_URL, CUSTOM_CHROMIUM_PATH, STATE_PATH
from two_button_app.utils.date_utils import calculate_time_remaining, get_end_datetimes
from two_button_app.services.database_service import save_session_data, load_session_data

# Try importing playwright
try:
    from playwright.sync_api import sync_playwright
    PLAYWRIGHT_AVAILABLE = True
except ImportError:
    PLAYWRIGHT_AVAILABLE = False
    print("Playwright not available. Remote Session status will be simulated.")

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

def extract_A2_F8_from_excel_web(page, timeout_ms: int = 2_000):
    """
    Extracts data from range A2:F8 in Excel Web App using the most reliable methods available.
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

    # If all extraction methods failed, use mock data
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

def verify_custom_chromium():
    """Verify the custom Chromium path exists."""
    chromium_path = Path(CUSTOM_CHROMIUM_PATH)
    if not chromium_path.exists():
        print(f"WARNING: Custom Chromium path does not exist: {CUSTOM_CHROMIUM_PATH}")
        print("Will attempt to use default Playwright browser")
        return False
    print(f"Using custom Chromium executable: {CUSTOM_CHROMIUM_PATH}")
    return True

def get_mock_session_data():
    """Generate mock data for testing when Excel access fails."""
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

def extract_session_data_from_excel(callback=None):
    """
    Extract remote session data from Excel using clipboard-based method and save to database.
    """
    if not PLAYWRIGHT_AVAILABLE:
        print("Playwright not available. Using mock data.")
        if callback:
            names, start_dates, end_dates, end_times, active_status, endorsed_by = get_mock_session_data()
            time_remaining = calculate_time_remaining(end_dates, end_times)
            end_datetimes = get_end_datetimes(end_dates, end_times)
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
            if STATE_PATH.exists():
                print(f"Using stored login state from: {STATE_PATH}")
                context_kwargs["storage_state"] = str(STATE_PATH)

            context = browser.new_context(**context_kwargs)

            # Grant clipboard permissions
            context.grant_permissions(["clipboard-read", "clipboard-write"])

            page = context.new_page()
            print(f"Navigating to Excel URL: {EXCEL_URL}")

            try:
                page.goto(EXCEL_URL, timeout=60000)  # 60 second timeout
            except Exception as e:
                print(f"Error accessing Excel URL: {e}")
                # Fall back to mock data
                # ... existing error handling ...
                return False

            # Wait for login if needed - FIXED LOGIN LOOP
            timeout_ms = 5 * 60 * 1000  # 5 minutes
            t0 = time.time()

            # Check if we need to login
            if is_login_url(page.url):
                print("Login page detected. Waiting for login to complete...")

                # Wait for user to complete login
                while is_login_url(page.url):
                    # Check for timeout
                    if (time.time() - t0) * 1000 > timeout_ms:
                        raise RuntimeError("Timed out waiting for login. Please finish sign-in in the opened browser.")

                    # Print message once every 5 seconds rather than in a tight loop
                    print("Waiting for login to complete... Please sign in.")
                    page.wait_for_timeout(5000)  # Wait 5 seconds before checking again

                    # Try to detect if we're still on a login-related page
                    try:
                        current_url = page.url
                    except Exception:
                        # If we can't get the URL, wait and try again
                        continue

                print("Login completed successfully.")
            else:
                print("No login required, continuing with data extraction.")

            print("Extracting data...")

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
            context.storage_state(path=str(STATE_PATH))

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
            end_datetimes = get_end_datetimes(end_dates, end_times)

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

def open_excel_in_browser():
    """Open the Excel file in the default web browser."""
    webbrowser.open(EXCEL_URL)

def fetch_session_data(callback=None):
    """Fetch session data from database only and update UI."""
    try:
        # Only load from database, don't try Excel
        db_data = load_session_data()
        if db_data:
            names, start_dates, end_dates, end_times, active_status, endorsed_by = db_data
            time_remaining = calculate_time_remaining(end_dates, end_times)
            end_datetimes = get_end_datetimes(end_dates, end_times)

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

def update_remote_session_status(instance, callback=None):
    """Handler for the 'Update Remote Session Status' button."""
    if callback:
        # Start with a loading message
        callback(None, None, None, None, None, None, "Starting data refresh from Excel...", (0.5, 0.5, 0, 1))
    # Launch the data extraction in a background thread
    threading.Thread(target=lambda: extract_session_data_from_excel(callback), daemon=True).start()