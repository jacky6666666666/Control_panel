# config.py
"""Configuration and constants for the application."""

import os
from pathlib import Path

# Paths
GOOGLE_HOTKEY_PATH = r"C:\Users\320163620\Desktop\block wifi\calling_HA"
FIREFOX_HOTKEY_PATH = r"C:\Users\320163620\Desktop\block wifi\calling_HA\firefox"
MAIN_LOGIC_PATH = r"C:\Users\320163620\Desktop\block wifi"

# Excel URL
EXCEL_URL = r"https://share.philips.com/:x:/r/sites/PSDDatabase/_layouts/15/Doc2.aspx?action=edit&sourcedoc=%7B95df5763-5f8e-437e-9361-85e2bee04b30%7D&wdExp=TEAMS-TREATMENT&web=1"

# Custom Chromium executable path
CUSTOM_CHROMIUM_PATH = r"C:\Users\320163620\AppData\Local\ms-playwright\chromium-1200\chrome-win64\chrome.exe"

# MySQL Configuration
MYSQL_CONFIG = {
    'host': 'localhost',
    'user': 'root',
    'password': '894761aB!',
    'database': 'session_data'
}

# Session name mapping
SESSION_NAME_MAPPING = {
    "Philips_hkec_ivan & Philips_hkec_rho": "HKEC",
    "Philips_hkwc_ivan & Philips_hkwc_rho": "HKWC",
    "Philips_KCC_ivan & Philips_KCC_rho": "KCC",
    "Philips_KEC_ivan & Philips_KEC_rho": "KEC",
    "Philips_kwc_ivan & Philips_KWC_rho": "KWC",
    "Philips_NTEC_ivan & Philips_NTEC_rho": "NTEC",
    "Philips_NTWC_ivan & Philips_NTWC_rho": "NTWC"
}

# Persistence settings for Playwright
HOME = Path.home()
DESKTOP = HOME / "Desktop"
if not DESKTOP.is_dir():
    DESKTOP = HOME / "OneDrive" / "Desktop"

TARGET_DIR = DESKTOP / "a1"
TARGET_DIR.mkdir(parents=True, exist_ok=True)
STATE_PATH = TARGET_DIR / "playwright_m365_storage_state.json"