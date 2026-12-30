"""Turn tastytrade transaction history into FIFO-matched Trades."""

import logging
from collections import defaultdict
from datetime import date as dt_date, datetime

from app.core.models import Trade

log = logging.getLogger("journal")


def _parse_occ_symbol(occ: str) -> dict | None:
    """Parse OCC option symbol (e.g. 'CEG   260320C00370000').

    Returns {"call_put": "Call"/"Put", "strike": float, "expiry": date} or None.
    """
    try:
        tail = occ[-15:]  # YYMMDD + C/P + 8 strike digits
        expiry = dt_date(2000 + int(tail[0:2]), int(tail[2:4]), int(tail[4:6]))
        call_put = "Call" if tail[6] == "C" else "Put"
        strike = int(tail[7:15]) / 1000
        return {"call_put": call_put, "strike": strike, "expiry": expiry}
    except (ValueError, IndexError):
        return None


def _midnight(d: dt_date) -> datetime:
    return datetime(d.year, d.month, d.day)


def _option_fields(occ: str | None, entry_date: dt_date) -> dict:
    """option / dte / expiry for an OCC symbol; empty for equities."""
    parsed = _parse_occ_symbol(occ) if occ else None
    if not parsed:
        return {}
    return {
        "option": f'{parsed["call_put"]} ${parsed["strike"]:.2f}',
        "dte": (parsed["expiry"] - entry_date).days,
        "expiry": _midnight(parsed["expiry"]),
    }


def extract_symbols(trades: list[Trade]) -> list[str]:
    """Unique tickers across all trades."""
    return sorted({t.ticker for t in trades})


def extract_open_symbols(trades: list[Trade]) -> list[str]:
    """Tickers with at least one open equity position (yfinance can't price options)."""
    return sorted({t.ticker for t in trades if t.is_open and t.option is None})


def build_trades(transactions, start_date: str | None = None) -> list[Trade]:
    """Open positions and closed round-trips from trade history, newest first.

    Handles both long (BTO->STC) and short (STO->BTC) trades; shorts carry a
    negative qty. FIFO matching per symbol per direction.
    """
    sd = dt_date.fromisoformat(start_date) if start_date else None

    relevant = transactions
    if sd:
        relevant = [t for t in transactions if t.transaction_date >= sd]

    long_opens: dict[str, list] = defaultdict(list)
    long_closes: dict[str, list] = defaultdict(list)
    short_opens: dict[str, list] = defaultdict(list)
    short_closes: dict[str, list] = defaultdict(list)

    for t in sorted(relevant, key=lambda x: x.executed_at):
        is_option = t.instrument_type.value == "Equity Option"
        key = t.symbol if is_option else t.underlying_symbol
        sub = t.transaction_sub_type
        # Map option exercise/assignment legs to the closing action that
        # settles the option position (both close at price 0):
        #   Exercise   -> you were long  -> Sell to Close
        #   Assignment -> you were short -> Buy to Close
        if sub == "Exercise":
            sub = "Sell to Close"
        elif sub == "Assignment":
            sub = "Buy to Close"
        if sub == "Buy to Open":
            long_opens[key].append(t)
        elif sub == "Sell to Close":
            long_closes[key].append(t)
        elif sub == "Sell to Open":
            short_opens[key].append(t)
        elif sub == "Buy to Close":
            short_closes[key].append(t)

    long_matched, long_remaining = _fifo_match(long_opens, long_closes, +1)
    short_matched, short_remaining = _fifo_match(short_opens, short_closes, -1)

    # (executed_at, Trade) pairs — executed_at gives a stable intra-day order
    keyed: list[tuple[datetime, Trade]] = []

    for sym in sorted(long_remaining.keys() | short_remaining.keys()):
        for o, qty_sign in long_remaining.get(sym, []) + short_remaining.get(sym, []):
            keyed.append((o["executed_at"], Trade(
                entry_date=_midnight(o["date"]),
                ticker=o["symbol"],
                entry_price=o["avg_price"],
                qty=int(o["total_qty"]) * qty_sign,
                **_option_fields(o.get("occ_symbol"), o["date"]),
            )))

    for m in long_matched + short_matched:
        multiplier = 100 if m.get("occ_symbol") else 1
        keyed.append((m["entry_executed_at"], Trade(
            entry_date=_midnight(m["entry_date"]),
            ticker=m["symbol"],
            entry_price=m["entry_price"],
            qty=m["qty"],
            close_date=_midnight(m["close_date"]),
            close_price=m["close_price"],
            pnl=(m["close_price"] - m["entry_price"]) * m["qty"] * multiplier,
            # drives the Win/Loss label + greying in the Trade_Log sheet
            settlement=m.get("settlement"),
            **_option_fields(m.get("occ_symbol"), m["entry_date"]),
        )))

    keyed.sort(key=lambda x: x[0], reverse=True)
    trades = [t for _, t in keyed]

    log.info("Journal: %d open, %d closed (%d long, %d short)",
             sum(t.is_open for t in trades), sum(not t.is_open for t in trades),
             len(long_matched), len(short_matched))
    return trades


def _aggregate_fills(fill_list):
    """Group fills by (symbol, txn_date) and return aggregated entries."""
    grouped: dict[tuple, dict] = {}
    for t in fill_list:
        is_option = t.instrument_type.value == "Equity Option"
        key = (t.symbol, t.transaction_date)
        if key not in grouped:
            grouped[key] = {
                "symbol": t.underlying_symbol,
                "occ_symbol": t.symbol if is_option else None,
                "date": t.transaction_date,
                "executed_at": t.executed_at,
                "total_cost": 0.0,
                "total_qty": 0.0,
                "settlement": None,
            }
        g = grouped[key]
        qty = float(t.quantity)
        # Exercise/assignment legs carry no price — they settle the option at 0.
        price = float(t.price) if t.price is not None else 0.0
        if t.transaction_sub_type == "Exercise":
            g["settlement"] = "exercised"
        elif t.transaction_sub_type == "Assignment":
            g["settlement"] = "assigned"
        g["total_qty"] += qty
        g["total_cost"] += qty * price
        if t.executed_at < g["executed_at"]:
            g["executed_at"] = t.executed_at
    result = []
    for g in grouped.values():
        g["avg_price"] = g["total_cost"] / g["total_qty"] if g["total_qty"] else 0
        result.append(g)
    return sorted(result, key=lambda x: x["executed_at"])


def _fifo_match(opens_map, closes_map, qty_sign: int):
    """FIFO match opens with closes. qty_sign: +1 for longs, -1 for shorts."""
    matched = []
    remaining = {}
    all_syms = set(opens_map.keys()) | set(closes_map.keys())
    for sym in all_syms:
        sym_opens = _aggregate_fills(opens_map.get(sym, []))
        sym_closes = _aggregate_fills(closes_map.get(sym, []))
        open_queue = list(sym_opens)
        for close in sym_closes:
            close_qty = close["total_qty"]
            while close_qty > 0 and open_queue:
                o = open_queue[0]
                match_qty = min(o["total_qty"], close_qty)
                matched.append({
                    "symbol": o["symbol"],
                    "occ_symbol": o.get("occ_symbol"),
                    "entry_date": o["date"],
                    "entry_executed_at": o["executed_at"],
                    "entry_price": o["avg_price"],
                    "qty": int(match_qty) * qty_sign,
                    "close_date": close["date"],
                    "close_price": close["avg_price"],
                    "settlement": close.get("settlement"),
                })
                o["total_qty"] -= match_qty
                close_qty -= match_qty
                if o["total_qty"] <= 0:
                    open_queue.pop(0)
        remaining[sym] = [(o, qty_sign) for o in open_queue if o["total_qty"] > 0]
    return matched, remaining
