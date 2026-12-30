"""macOS notification banners."""

import subprocess
from pathlib import Path

from app.core.settings import LOG_DIR

_NOTIFIER_APP = Path.home() / "Applications" / "Trade Journal.app"  # sh scripts/build_notifier.sh
_NOTIFY_FILE = LOG_DIR / "notify.txt"                              # read (then deleted) by the app


def notify(title: str, subtitle: str, message: str, sound: str = "Glass"):
    """Show a macOS notification banner.

    Goes through the Trade Journal notifier app so the banner carries its icon;
    falls back to plain osascript (Script Editor icon) if the app isn't built.
    """
    try:
        if _NOTIFIER_APP.exists():
            LOG_DIR.mkdir(exist_ok=True)
            _NOTIFY_FILE.write_text("\n".join([title, subtitle, message, sound]))
            subprocess.run(["open", "-g", str(_NOTIFIER_APP)], capture_output=True, timeout=5)
        else:
            script = (f'display notification "{message}" with title "{title}" '
                      f'subtitle "{subtitle}" sound name "{sound}"')
            subprocess.run(["osascript", "-e", script], capture_output=True, timeout=5)
    except Exception:
        pass
