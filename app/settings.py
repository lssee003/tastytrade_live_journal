"""Configuration loading, authentication, and shared paths."""

import json
import logging
import sys
from pathlib import Path
from zoneinfo import ZoneInfo

log = logging.getLogger("journal")

LIVE_JOURNAL_FILE = Path("/Users/you/Library/CloudStorage/OneDrive-Personal/live_journal.xlsx")
CONFIG_FILE = Path("config/config.json")
ET = ZoneInfo("America/New_York")


def load_config() -> dict:
    """Read config/config.json and validate required fields."""
    if not CONFIG_FILE.exists():
        log.error("Config file not found: %s", CONFIG_FILE)
        log.error("Create config/config.json with client_secret, refresh_token, account_number")
        sys.exit(1)
    with open(CONFIG_FILE) as f:
        config = json.load(f)
    required = ["client_secret", "refresh_token", "account_number"]
    missing = [k for k in required if not config.get(k) or str(config[k]).startswith("YOUR_")]
    if missing:
        log.error("Missing or placeholder values in config: %s", ", ".join(missing))
        sys.exit(1)
    return config


def create_session(config: dict, is_sandbox: bool = False):
    """Create a tastytrade Session from OAuth credentials."""
    from tastytrade import Session
    return Session(config["client_secret"], config["refresh_token"], is_test=is_sandbox)
