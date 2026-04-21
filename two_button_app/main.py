# main.py
"""Entry point for the application."""

import os
import sys
from pathlib import Path

# Make sure the project root is in the path
current_dir = Path(__file__).resolve().parent
if str(current_dir) not in sys.path:
    sys.path.append(str(current_dir))

# Create empty __init__.py files if they don't exist
for dir_path in ['ui', 'services', 'utils']:
    init_file = current_dir / dir_path / '__init__.py'
    init_file.parent.mkdir(exist_ok=True)
    if not init_file.exists():
        init_file.touch()

# Add a try-except block to catch and display any errors
try:
    print("Starting the app...")
    from ui.app import MyApp

    if __name__ == '__main__':
        MyApp().run()
        print("App has exited.")

except Exception as e:
    import traceback

    print(f"Error occurred: {e}")
    traceback.print_exc()
    input("Press Enter to exit...")