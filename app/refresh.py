"""The refresh pipeline: API → trades → snapshot → workbook → journaling prompt.

Shared by the one-shot CLI refresh and the streaming listener. Errors are
raised, not handled: the caller decides whether to exit or carry on.
The slow synchronous work (yfinance, Excel, OneDrive waits) runs in a worker
thread so a streaming connection keeps being read meanwhile.
"""

import asyncio
import logging
from dataclasses import replace
from datetime import datetime

from app.broker.api import fetch_market_data, fetch_portfolio_data, fetch_stop_orders
from app.core import store
from app.core.models import Snapshot
from app.trades.journal import build_trades, extract_open_symbols
from app.workbook.excel import create_live_journal

log = logging.getLogger("journal")


async def refresh(session, config: dict):
    """Full refresh: fetch history, rebuild the workbook, prompt for new trades."""
    log.info("Fetching Tastytrade portfolio data...")
    portfolio = await fetch_portfolio_data(
        session, config["account_number"], config.get("start_date"),
    )
    log.info("  NLV: $%.2f | Cash: $%.2f", portfolio["current_nlv"], portfolio["cash"])
    await asyncio.to_thread(_publish, portfolio, config)


def _publish(portfolio: dict, config: dict):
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

    from app.journaling.prompt import prompt_new_trades
    prompt_new_trades()


async def refresh_stops(session, config: dict):
    """Light refresh after a stop order changed: re-read live stops only.

    Rebuilds the workbook from the last snapshot when a stop actually moved;
    falls back to a full refresh if there's no snapshot yet.
    """
    from tastytrade import Account

    snap = store.load_snapshot()
    if snap is None:
        return await refresh(session, config)
    account = await Account.get(session, account_number=config["account_number"])
    stops = await fetch_stop_orders(session, account)
    if stops == snap.stop_orders:
        log.info("Stops unchanged — workbook left as is")
        return
    log.info("Stops changed: %s → %s", snap.stop_orders, stops)
    snap = replace(snap, stop_orders=stops)
    await asyncio.to_thread(_rebuild, snap)


def retry_workbook() -> bool:
    """Make a workbook update OneDrive blocked earlier. Returns whether it's still pending."""
    if store.workbook_pending() and (snap := store.load_snapshot()):
        log.info("Retrying the blocked workbook update")
        create_live_journal(snap)
    return store.workbook_pending()


def _rebuild(snap: Snapshot):
    store.save_snapshot(snap)
    create_live_journal(snap)
