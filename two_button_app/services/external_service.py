# services/external_service.py
"""External service operations for the application."""

import os
import subprocess
from two_button_app.config import GOOGLE_HOTKEY_PATH, FIREFOX_HOTKEY_PATH, MAIN_LOGIC_PATH


def run_reboot_script():
    """Run the reboot script."""
    print("Rebooting the application...")
    reboot_script = os.path.join(MAIN_LOGIC_PATH, r'reboot_app_script\reboot_script.bat')
    return subprocess.Popen(['cmd', '/c', reboot_script], shell=True)


def run_vbs_script():
    """Run the VBS script to disconnect WiFi."""
    print("Running VBS file to disconnect WiFi...")
    vbs_script = os.path.join(MAIN_LOGIC_PATH, r"hide_disconnect_redirect_ver3.vbs")
    return subprocess.Popen(['cscript', vbs_script], shell=True)


def run_block_wifi_bat():
    """Run the batch file to block WiFi."""
    print("Running batch file to block WiFi...")
    block_wifi_bat = os.path.join(MAIN_LOGIC_PATH, r"shutdown_disconnect_redirect_ver3.bat")
    return subprocess.Popen(['cmd', '/c', block_wifi_bat], shell=True)


def run_start_web_bat():
    """Run the batch file to start web links."""
    print("Running batch file to start web links...")
    start_web_bat = os.path.join(MAIN_LOGIC_PATH, r"start_webLink.bat")
    return subprocess.Popen(['cmd', '/c', start_web_bat], shell=True)


def run_ahk_script(script_name, browser_type="google"):
    """Run an AutoHotkey script for a specific cluster and browser."""
    base_path = GOOGLE_HOTKEY_PATH if browser_type.lower() == "google" else FIREFOX_HOTKEY_PATH

    # Determine full script name with extension
    if browser_type.lower() == "firefox" and not script_name.endswith("_firefox"):
        script_name = f"{script_name}_firefox"

    script_path = os.path.join(base_path, f"{script_name.lower()}.ahk")
    print(f"Running AHK script: {script_path}")

    return subprocess.Popen(["autohotkey", script_path], shell=True)