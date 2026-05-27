"""Platform-specific helpers (macOS Excel automation, etc.)."""

import platform
import subprocess
from pathlib import Path


def save_excel_workbook(path: Path):
    """Tell Excel to save the workbook before we read it (macOS only)."""
    if platform.system() != "Darwin":
        return
    filename = path.name
    script = f'''
    tell application "System Events"
        if not (exists process "Microsoft Excel") then return
    end tell
    tell application "Microsoft Excel"
        if exists workbook "{filename}" then
            save workbook "{filename}"
        end if
    end tell
    '''
    try:
        subprocess.run(["osascript", "-e", script], capture_output=True, timeout=10)
    except Exception:
        pass


def close_excel_workbook(path: Path):
    """Close the workbook in Excel before we overwrite it (macOS only)."""
    if platform.system() != "Darwin":
        return
    filename = path.name
    script = f'''
    tell application "System Events"
        if not (exists process "Microsoft Excel") then return
    end tell
    tell application "Microsoft Excel"
        set display alerts to false
        if exists workbook "{filename}" then
            close workbook "{filename}" saving no
        end if
        set display alerts to true
    end tell
    '''
    try:
        subprocess.run(["osascript", "-e", script], capture_output=True, timeout=10)
    except Exception:
        pass


def reopen_in_excel(path: Path):
    """Open the file in Excel (macOS only)."""
    if platform.system() != "Darwin":
        return
    abs_path = str(path.resolve())
    script = f'''
    tell application "System Events"
        if not (exists process "Microsoft Excel") then return
    end tell
    tell application "Microsoft Excel"
        open POSIX file "{abs_path}"
    end tell
    '''
    try:
        subprocess.run(["osascript", "-e", script], capture_output=True, timeout=10)
    except Exception:
        pass
