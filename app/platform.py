"""Platform-specific helpers (macOS Excel automation)."""

import platform
import re
import subprocess
import time
from datetime import datetime
from pathlib import Path


def _tell_excel(body: str) -> str:
    """Run AppleScript against Excel if it's running (macOS only; best effort).

    Returns the script's output, or "" if Excel isn't running or it failed.
    """
    if platform.system() != "Darwin":
        return ""
    script = f'''
    tell application "System Events"
        if not (exists process "Microsoft Excel") then return
    end tell
    tell application "Microsoft Excel"
        {body}
    end tell
    '''
    try:
        return subprocess.run(["osascript", "-e", script], capture_output=True,
                              text=True, timeout=10).stdout.strip()
    except Exception:
        return ""


def excel_has_unsaved_changes(path: Path) -> bool:
    """Whether the workbook is open in Excel with changes not yet saved."""
    return _tell_excel(f'if exists workbook "{path.name}" then '
                       f'return saved of workbook "{path.name}"') == "false"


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


# fileproviderctl item flags that mean the local copy can't be trusted or
# pushed yet, with the reason logged when one is set.
_SYNC_BLOCKERS = {
    ("isSyncPaused", "1"): "OneDrive sync is paused",
    ("isMostRecentVersionDownloaded", "0"): "a newer cloud version hasn't downloaded yet",
    ("isUploading", "1"): "OneDrive is still uploading the last version",
    ("isUploaded", "0"): "OneDrive hasn't uploaded the last version yet",
}


def wait_for_cloud_sync(path: Path, timeout: float, written_at: float | None = None) -> str | None:
    """Poll until OneDrive has the workbook in step with the cloud.

    Returns None once it is, or the reason it still isn't after `timeout`
    seconds. Opening the file in Excel before an upload lands makes OneDrive
    pause that file and Excel show its "Save Again" bar. Pass `written_at`
    (the file's mtime) after a write: until OneDrive notices the new file,
    its flags still describe the old one and read as uploaded.
    """
    deadline = time.monotonic() + timeout
    while (blocker := cloud_sync_blocker(path, written_at)) and time.monotonic() < deadline:
        time.sleep(2)
    return blocker


def cloud_sync_blocker(path: Path, written_at: float | None = None) -> str | None:
    """Why the cloud-synced workbook isn't in step with the cloud, or None.

    Fails open: if the state can't be read, callers carry on.
    """
    if platform.system() != "Darwin" or not path.exists():
        return None
    try:
        out = subprocess.run(["fileproviderctl", "evaluate", str(path)],
                             capture_output=True, text=True, timeout=10).stdout
    except Exception:
        return None
    return parse_sync_blocker(out, written_at, inode=path.stat().st_ino)


def parse_sync_blocker(evaluate_output: str, written_at: float | None = None,
                       inode: int | None = None) -> str | None:
    """First blocking flag in `fileproviderctl evaluate` output, if any.

    inode: the local file's. After Excel saves, macOS can keep reporting "newer
    version not downloaded" for hours over a version mismatch error, though that
    download did land: the error names the very file on disk. The error outlives
    our own in-place writes, so size isn't compared; the upload flags cover those.
    """
    if written_at is not None:
        seen = re.search(r'contentModificationDate = "([^"]+)";', evaluate_output)
        if seen and datetime.strptime(seen[1], "%Y-%m-%d %H:%M:%S %z").timestamp() < int(written_at):
            return "OneDrive hasn't picked up the new file yet"
    flags = dict(re.findall(r"^\s*(\w+) = (\d+);", evaluate_output, re.MULTILINE))
    landed = re.search(r"contentVersionMismatch\((\d+)@", evaluate_output)
    if landed and int(landed[1]) == inode:
        flags.pop("isMostRecentVersionDownloaded", None)
    for (name, bad), reason in _SYNC_BLOCKERS.items():
        if flags.get(name) == bad:
            return reason
    return None
