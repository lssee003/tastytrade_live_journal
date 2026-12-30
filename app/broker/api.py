"""External data fetching from the tastytrade API and yfinance."""

import logging

import yfinance as yf

log = logging.getLogger("journal")


async def fetch_portfolio_data(session, account_number: str, start_date: str | None = None) -> dict:
    """Fetch balances, trade history, and live stop orders from the tastytrade API.

    If start_date is given (YYYY-MM-DD), attempts to fetch the BOD balance
    snapshot for that date to use as starting capital.
    """
    from datetime import date as dt_date
    from tastytrade import Account

    account = await Account.get(session, account_number=account_number)
    balances = await account.get_balances(session)
    sd = dt_date.fromisoformat(start_date) if start_date else None
    history = await account.get_history(session, per_page=250, page_offset=None,
                                        start_date=sd)
    # Include Receive Deliver so exercised/assigned options and their
    # delivered stock legs appear (they aren't booked as "Trade").
    trades = [t for t in history
              if t.transaction_type in ("Trade", "Receive Deliver")]

    stop_orders = await fetch_stop_orders(session, account)

    starting_nlv = float(balances.net_liquidating_value)
    if sd:
        try:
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
        "trades": trades,
        "stop_orders": stop_orders,
    }


STOP_TYPES = {"Stop", "Stop Limit"}
# Placed outside market hours, a stop waits as "Received" until the open.
WORKING = {"Received", "Routed", "In Flight", "Live", "Replace Requested"}


async def fetch_stop_orders(session, account) -> dict[str, float]:
    """Working stop-losses as {underlying_symbol: stop_price}.

    Only stop/stop-limit orders that close a position count: a buy stop placed
    to enter or add on a breakout isn't a stop-loss.

    Reads the raw response: account.get_live_orders() validates every order, so
    one value the SDK doesn't know (e.g. an "Ext Overnight" entry) hides every stop.
    Keeps the highest stop when a symbol has several. Never raises: on an API
    error it logs and returns {}.
    """
    stop_orders = {}
    try:
        data = await session._get(f"/accounts/{account.account_number}/orders/live")
        for order in data["items"]:
            if order.get("order-type") not in STOP_TYPES or order.get("status") not in WORKING:
                continue
            if any(leg["action"].endswith("to Open") for leg in order["legs"]):
                continue
            sym = order["underlying-symbol"]
            # Stop price is in stop-trigger (string), not price
            raw = order.get("stop-trigger") or order.get("price")
            if raw is None:
                continue
            price = float(raw)
            if sym not in stop_orders or price > stop_orders[sym]:
                stop_orders[sym] = price
        log.info("  Stop orders: %d active", len(stop_orders))
    except Exception as e:
        log.warning("Could not fetch live orders: %s", e)
    return stop_orders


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
