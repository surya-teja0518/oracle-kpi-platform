"""Shortcut to start the app with `python run.py` from the project root."""

import os
import sys

if __name__ == "__main__":
    app_main = os.path.join(os.path.dirname(os.path.abspath(__file__)), "app", "main.py")
    os.execv(sys.executable, [sys.executable, app_main])
