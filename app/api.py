"""External data fetching from the tastytrade API and yfinance."""

import logging

import yfinance as yf

log = logging.getLogger("journal")


async def fetch_portfolio_data(session, account_number: str, start_date: str | None = None) -> dict:
    """Fetch positions, balances, and trade history from the tastytrade API.

    If start_date is given (YYYY-MM-DD), attempts to fetch the BOD balance
    snapshot for that date to use as starting capital.
    """
    from datetime import date as dt_date
    from tastytrade import Account

    account = await Account.get(session, account_number=account_number)
    balances = await account.get_balances(session)
    positions = await account.get_positions(session, include_marks=True)
    sd = dt_date.fromisoformat(start_date) if start_date else None
    history = await account.get_history(session, per_page=250, page_offset=None,
                                        start_date=sd)
    trades = [t for t in history if t.transaction_type == "Trade"]

    starting_nlv = float(balances.net_liquidating_value)
    if start_date:
        try:
            sd = dt_date.fromisoformat(start_date)
            snaps = await account.get_balance_snapshots(
                session, snapshot_date=sd, time_of_day="BOD",
            )
            if snaps:
                starting_nlv = float(snaps[0].net_liquidating_value)
        except Exception as e:
            log.warning("Could not fetch balance snapshot for %s: %s", start_date, e)

    return {
        "nlv": starting_nlv,
        "current_nlv": float(balances.net_liquidating_value),
        "cash": float(balances.cash_balance),
        "positions": positions,
        "trades": trades,
    }


def fetch_market_data(symbols: list[str]) -> dict:
    """Fetch current prices and stats from yfinance for each symbol."""
    data = {}
    for sym in symbols:
        try:
            info = yf.Ticker(sym).info
            data[sym] = {
                "name": info.get("shortName", sym),
                "price": info.get("currentPrice") or info.get("regularMarketPrice", 0) or 0,
                "volume": info.get("volume") or info.get("regularMarketVolume", 0) or 0,
                "prev_close": info.get("previousClose", 0) or 0,
                "day_high": info.get("dayHigh", 0) or 0,
                "day_low": info.get("dayLow", 0) or 0,
            }
            log.info("  %s: $%.2f", sym, data[sym]["price"])
        except Exception as e:
            log.warning("yfinance failed for %s: %s", sym, e)
            data[sym] = {
                "name": sym, "price": 0, "volume": 0,
                "prev_close": 0, "day_high": 0, "day_low": 0,
            }
    return data
