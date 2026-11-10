#!/usr/bin/env python3
"""Tastytrade Live Trade Journal — CLI entry point."""

import argparse
import asyncio
import logging
import sys
from datetime import datetime

import httpx

from app import store
from app.settings import LIVE_JOURNAL_FILE, load_config, create_session, setup_logging
from app.api import fetch_portfolio_data, fetch_market_data
from app.journal import build_trades, extract_open_symbols
from app.excel import create_live_journal
from app.models import Snapshot

log = logging.getLogger("journal")


async def refresh(sandbox: bool = False, rebuild: bool = False):
    """Fetch from the API, snapshot it, rebuild the workbook, then prompt for journaling."""
    config = load_config()

    if rebuild and LIVE_JOURNAL_FILE.exists():
        LIVE_JOURNAL_FILE.unlink()
        log.info("Deleted %s for rebuild", LIVE_JOURNAL_FILE)

    try:
        session = create_session(config, is_sandbox=sandbox)
        log.info("Fetching Tastytrade portfolio data...")
        portfolio = await fetch_portfolio_data(
            session, config["account_number"], config.get("start_date"),
        )
        log.info("  NLV: $%.2f | Cash: $%.2f", portfolio["current_nlv"], portfolio["cash"])
    except httpx.TransportError as e:
        log.warning("Network unavailable (%s) — skipping this refresh", type(e).__name__)
        sys.exit(1)
    except Exception as e:
        log.error("Tastytrade API failed: %s: %s", type(e).__name__, e)
        log.error("If this persists, re-run get_token.py or check config/config.json")
        sys.exit(1)

    trades = build_trades(portfolio["trades"], config.get("start_date"))
    symbols = extract_open_symbols(trades)
    log.info("Fetching market data for %d open symbols...", len(symbols))
    snap = Snapshot(
        trades=trades,
        account={
            "nlv": portfolio["nlv"],
            "current_nlv": portfolio["current_nlv"],
            "cash": portfolio["cash"],
            "start_date": config.get("start_date"),
        },
        stop_orders=portfolio["stop_orders"],
        market=fetch_market_data(symbols),
        fetched_at=datetime.now().isoformat(timespec="seconds"),
    )
    store.save_snapshot(snap)
    create_live_journal(snap)

    from app.prompt import prompt_new_trades
    prompt_new_trades()


def main():
    parser = argparse.ArgumentParser(description="Tastytrade Live Trade Journal")
    parser.add_argument("--sandbox", action="store_true",
                        help="Use Tastytrade sandbox/certification environment")
    parser.add_argument("--rebuild", action="store_true",
                        help="Delete the workbook and regenerate it (journal entries are kept)")
    parser.add_argument("--journal", action="store_true",
                        help="Open the journal form for every unjournaled trade (ignores snoozes)")
    args = parser.parse_args()
    setup_logging()

    if args.journal:
        from app.prompt import journal_backlog
        journal_backlog()
    else:
        asyncio.run(refresh(sandbox=args.sandbox, rebuild=args.rebuild))


if __name__ == "__main__":
    main()
