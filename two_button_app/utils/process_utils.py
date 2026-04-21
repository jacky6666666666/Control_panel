# utils/process_utils.py
"""Utilities for process management and execution."""

import os
import subprocess
import sys
import webbrowser

def run_subprocess(command, shell=True):
    """Run a subprocess with the given command."""
    try:
        return subprocess.Popen(command, shell=shell)
    except Exception as e:
        print(f"Error running subprocess: {e}")
        return None

def open_url_in_browser(url):
    """Open a URL in the default web browser."""
    try:
        webbrowser.open(url)
        return True
    except Exception as e:
        print(f"Error opening URL: {e}")
        return False

def run_ahk_script(script_path):
    """Run an AutoHotkey script."""
    try:
        subprocess.Popen(["autohotkey", script_path], shell=True)
        return True
    except Exception as e:
        print(f"Error running AHK script: {e}")
        return False