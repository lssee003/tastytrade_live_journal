"""Platform-specific helpers (macOS Excel automation)."""

import platform
import subprocess
from pathlib import Path


def _tell_excel(body: str):
    """Run AppleScript against Excel if it's running (macOS only; best effort)."""
    if platform.system() != "Darwin":
        return
    script = f'''
    tell application "System Events"
        if not (exists process "Microsoft Excel") then return
    end tell
    tell application "Microsoft Excel"
        {body}
    end tell
    '''
    try:
        subprocess.run(["osascript", "-e", script], capture_output=True, timeout=10)
    except Exception:
        pass


def save_excel_workbook(path: Path):
    """Tell Excel to save the workbook before we read it."""
    _tell_excel(f'if exists workbook "{path.name}" then save workbook "{path.name}"')


def close_excel_workbook(path: Path):
    """Close the workbook in Excel before we overwrite it."""
    _tell_excel(f'''set display alerts to false
        if exists workbook "{path.name}" then close workbook "{path.name}" saving no
        set display alerts to true''')


def reopen_in_excel(path: Path):
    """Open the file in Excel."""
    _tell_excel(f'open POSIX file "{path.resolve()}"')
