#!/usr/bin/env python3
"""Tastytrade Live Trade Journal — CLI entry point."""

import argparse
import asyncio
import logging
import subprocess
import sys
from datetime import datetime, time as dtime
from pathlib import Path

from app.settings import LIVE_JOURNAL_FILE, ET, load_config, create_session
from app.api import fetch_portfolio_data, fetch_market_data
from app.journal import build_journal_from_api, extract_symbols
from app.excel import create_live_journal

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-8s | %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("journal")


# ─── Scheduling ──────────────────────────────────────────────────────────────

def is_market_hours() -> bool:
    """True if current ET time is Mon-Fri 9:30-16:00."""
    now = datetime.now(ET)
    if now.weekday() >= 5:
        return False
    return dtime(9, 30) <= now.time() <= dtime(16, 0)


def run_scheduler(args):
    """Run APScheduler to do a full refresh every 15 min during market hours."""
    from apscheduler.schedulers.blocking import BlockingScheduler

    def job():
        if not is_market_hours():
            log.info("Market closed — skipping refresh")
            return
        log.info("Running full refresh...")
        asyncio.run(run_journal_update(args))

    scheduler = BlockingScheduler()
    scheduler.add_job(job, "interval", minutes=15)
    log.info("Scheduler started — refreshing every 15 min during market hours")
    log.info("Press Ctrl+C to stop")

    job()

    try:
        scheduler.start()
    except KeyboardInterrupt:
        log.info("Scheduler stopped")


# ─── Main Orchestrator ───────────────────────────────────────────────────────

async def run_journal_update(args):
    """Fetch portfolio from API and create the Excel workbook."""
    config = load_config()

    if getattr(args, "rebuild", False) and LIVE_JOURNAL_FILE.exists():
        LIVE_JOURNAL_FILE.unlink()
        log.info("Deleted %s for rebuild", LIVE_JOURNAL_FILE)

    try:
        session = create_session(config, is_sandbox=args.sandbox)
        log.info("Fetching Tastytrade portfolio data...")
        portfolio = await fetch_portfolio_data(
            session, config["account_number"], config.get("start_date"),
        )
        log.info("  NLV: $%.2f | Cash: $%.2f | Open positions: %d",
                 portfolio["nlv"], portfolio["cash"],
                 len(portfolio["positions"]))
    except Exception as e:
        log.error("Tastytrade API failed: %s", e)
        log.error("Verify credentials in config/config.json")
        sys.exit(1)

    journal_data = build_journal_from_api(
        portfolio["positions"], portfolio["trades"], config.get("start_date"),
    )
    symbols = extract_symbols(journal_data)
    log.info("Fetching market data for %d symbols...", len(symbols))
    market_data = fetch_market_data(symbols)

    account_data = {
        "nlv": portfolio["nlv"],
        "current_nlv": portfolio["current_nlv"],
        "cash": portfolio["cash"],
        "start_date": config.get("start_date"),
    }
    create_live_journal(journal_data, market_data, account_data, portfolio["stop_orders"])

    # Prompt for any new trades missing journal entries
    from app.prompt import prompt_new_trades
    prompt_new_trades()


def init_git():
    """Initialize a git repo with a sensible .gitignore."""
    if Path(".git").exists():
        log.info("Git repo already initialized")
        return
    subprocess.run(["git", "init"], check=True)
    Path(".gitignore").write_text(
        "# Credentials\n"
        "config/config.json\n"
        "tokens.json\n"
        ".env\n"
        "\n"
        "# Excel output\n"
        "*.xlsx\n"
        "\n"
        "# Python\n"
        ".venv/\n"
        "__pycache__/\n"
        "*.pyc\n"
        "*.pyo\n"
        "\n"
        "# IDE\n"
        ".idea/\n"
        ".vscode/\n"
        "*.swp\n"
    )
    log.info("Git initialized with .gitignore")


def main():
    parser = argparse.ArgumentParser(description="Tastytrade Live Trade Journal")
    parser.add_argument("--schedule", action="store_true",
                        help="Auto-refresh Market_Data every 15 min during market hours")
    parser.add_argument("--refresh", action="store_true",
                        help="One-shot full refresh (for launchd): API + market data + rebuild")
    parser.add_argument("--sandbox", action="store_true",
                        help="Use Tastytrade sandbox/certification environment")
    parser.add_argument("--rebuild", action="store_true",
                        help="Delete live_journal.xlsx and regenerate from scratch")
    parser.add_argument("--init-git", action="store_true",
                        help="Initialize git repo with .gitignore")
    parser.add_argument("--journal", action="store_true",
                        help="Open the journal form for every unjournaled trade (ignores snoozes)")
    args = parser.parse_args()

    if args.init_git:
        init_git()
        return

    if args.journal:
        from app.prompt import journal_backlog
        journal_backlog()
        return

    if args.refresh:
        asyncio.run(run_journal_update(args))
    elif args.schedule:
        run_scheduler(args)
    else:
        asyncio.run(run_journal_update(args))


if __name__ == "__main__":
    main()
