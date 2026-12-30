"""Configuration loading, authentication, logging setup, and shared paths."""

import json
import logging
import sys
from logging.handlers import RotatingFileHandler
from pathlib import Path
from zoneinfo import ZoneInfo

log = logging.getLogger("journal")

ROOT = Path(__file__).resolve().parents[2]
CONFIG_FILE = ROOT / "config" / "config.json"
DATA_DIR = ROOT / "data"   # journal entries, trade snapshot, XP stats, snoozes
LOG_DIR = ROOT / "logs"    # journal.log + the notifier's transient handoff files
ET = ZoneInfo("America/New_York")


def _journal_file() -> Path:
    """Workbook location from config.json's "journal_file", else the project root."""
    try:
        name = json.loads(CONFIG_FILE.read_text()).get("journal_file")
    except (OSError, ValueError):
        name = None
    return ROOT / Path(name or "live_journal.xlsx").expanduser()


LIVE_JOURNAL_FILE = _journal_file()


def setup_logging():
    """Log to logs/journal.log (rotated at 1 MB), and to the terminal when there is one."""
    LOG_DIR.mkdir(exist_ok=True)
    handlers = [RotatingFileHandler(LOG_DIR / "journal.log", maxBytes=1_000_000, backupCount=3)]
    if sys.stderr.isatty():
        handlers.append(logging.StreamHandler())
    for h in handlers:
        h.setLevel(logging.INFO)  # tastytrade forces its own logger to DEBUG on import
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)-8s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
        handlers=handlers,
    )
    # One INFO line per HTTP request, each carrying the account number
    for name in ("httpx", "yfinance"):
        logging.getLogger(name).setLevel(logging.WARNING)


def load_config() -> dict:
    """Read config/config.json and validate required fields."""
    if not CONFIG_FILE.exists():
        log.error("Config file not found: %s", CONFIG_FILE)
        log.error("Run: cp config/config.example.json config/config.json, then fill it in")
        sys.exit(1)
    config = json.loads(CONFIG_FILE.read_text())
    required = ["client_secret", "refresh_token", "account_number"]
    missing = [k for k in required if not config.get(k) or str(config[k]).startswith("YOUR_")]
    if missing:
        log.error("Fill in config/config.json first. Missing: %s", ", ".join(missing))
        sys.exit(1)
    return config


def create_session(config: dict, is_sandbox: bool = False):
    """Create a tastytrade Session from OAuth credentials."""
    from tastytrade import Session
    return Session(config["client_secret"], config["refresh_token"], is_test=is_sandbox)
