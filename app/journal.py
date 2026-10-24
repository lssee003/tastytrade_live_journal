"""Journal data building from API trade history and symbol extraction."""

import logging
import re
from collections import defaultdict
from datetime import date as dt_date, datetime

import openpyxl

from app.settings import LIVE_JOURNAL_FILE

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


def extract_symbols(journal_data: list[list]) -> list[str]:
    """Unique ticker symbols from column B."""
    return sorted({row[1] for row in journal_data[1:] if row[1] is not None})


def extract_open_symbols(journal_data: list[list]) -> list[str]:
    """Symbols with at least one open equity position (column N empty).

    Excludes options (column E populated) since yfinance can't price them.
    """
    syms = set()
    for row in journal_data[1:]:
        if row[1] is not None and row[13] is None and row[4] is None:
            syms.add(row[1])
    return sorted(syms)


def _strip_pills(val) -> str | None:
    """Convert rich-text or bracketed pill format back to plain comma-separated."""
    if val is None:
        return None
    # CellRichText: extract plain text from each TextBlock
    if not isinstance(val, str):
        try:
            text = ''.join(block.text if hasattr(block, 'text') else str(block) for block in val)
        except TypeError:
            text = str(val)
    else:
        text = val
    # Rich-text pills use · as separator
    if '·' in text:
        parts = [p.strip() for p in text.split('·') if p.strip()]
        return ', '.join(parts)
    # Legacy bracket format
    if '[' in text:
        parts = re.findall(r'\[([^\]]+)\]', text)
        if parts:
            return ', '.join(parts)
    return text


def header_index(ws, header: str) -> int:
    """0-based index of a Trade_Log column by its header — computed columns
    have moved between versions, so readers look them up rather than hardcode."""
    for i, cell in enumerate(ws[1]):
        if cell.value == header:
            return i
    raise KeyError(header)


def read_manual_columns() -> dict[tuple, tuple]:
    """Read user-entered manual columns from existing Trade_Log sheet.

    Returns a dict keyed by (Date, Ticker, Option) mapping to
    (SL, Strategy, Rationale, Star, Notes, AAR, Init SL) values.  Returns an
    empty dict if the file doesn't exist or has no manual data.
    """
    if not LIVE_JOURNAL_FILE.exists():
        return {}

    wb = openpyxl.load_workbook(str(LIVE_JOURNAL_FILE), data_only=True)
    if "Trade_Log" not in wb.sheetnames:
        wb.close()
        return {}

    ws = wb["Trade_Log"]
    init_sl = header_index(ws, "Init SL")
    manual: dict[tuple, tuple] = {}
    for row in ws.iter_rows(min_row=2, max_col=init_sl + 1, values_only=True):
        row = tuple(row) + (None,) * (init_sl + 1 - len(row))
        # Key: Date + Ticker + Option only — entry price excluded because the API
        # can compute a slightly different average across runs (multiple fills).
        key = (row[0], row[1], row[4])  # Date, Ticker, Option
        # H=SL(7), J=Strategy(9), K=Rationale(10), L=Star(11), M=Notes(12),
        # Q=AAR(16), Init SL by header
        rationale = _strip_pills(row[10])
        vals = (row[7], row[9], rationale, row[11], row[12], row[16], row[init_sl])
        if any(v is not None for v in vals):
            manual[key] = vals
    wb.close()
    log.info("Read %d manual entries from existing Trade_Log", len(manual))
    return manual



def build_journal_from_api(positions, trades, start_date: str | None = None) -> list[list]:
    """Build journal data from live tastytrade positions and trade history.

    Includes both currently-open positions AND closed round-trip trades.
    Handles both long (BTO->STC) and short (STO->BTC) trades.
    Short positions use negative quantity so Excel formulas work correctly.
    Uses FIFO matching per symbol per direction. Sorted by date descending.
    """
    headers = [
        "Date", "Ticker", "Entry", "Qty", "Option", "DTE", "Expiry", "SL",
        "Strategy", "Rationale", "\u2b50", "Notes",
        "Closing Date", "Closing", "Closing P&L", "AAR",
    ]

    sd = dt_date.fromisoformat(start_date) if start_date else None

    relevant = trades
    if sd:
        relevant = [t for t in trades if t.transaction_date >= sd]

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

    all_matched = long_matched + short_matched
    all_remaining: dict[str, list] = {}
    for d in (long_remaining, short_remaining):
        for sym, entries in d.items():
            all_remaining.setdefault(sym, []).extend(entries)

    # (sort_key, row) pairs — sort_key is executed_at for stable intra-day ordering
    keyed_rows: list[tuple] = []

    # Open positions
    for sym in sorted(all_remaining.keys()):
        for o, qty_sign in all_remaining[sym]:
            entry_date = o["date"]
            if sd and entry_date < sd:
                entry_date = sd
            row = [None] * 16
            row[0] = datetime(entry_date.year, entry_date.month, entry_date.day)
            row[1] = o["symbol"]
            row[2] = o["avg_price"]
            row[3] = int(o["total_qty"]) * qty_sign
            occ = o.get("occ_symbol")
            if occ:
                parsed = _parse_occ_symbol(occ)
                if parsed:
                    row[4] = f'{parsed["call_put"]} ${parsed["strike"]:.2f}'
                    row[5] = (parsed["expiry"] - entry_date).days
                    row[6] = datetime(parsed["expiry"].year, parsed["expiry"].month, parsed["expiry"].day)
            row.append(None)  # settlement marker (col 16); open legs have none
            keyed_rows.append((o["executed_at"], row))

    # Closed round-trips
    for m in all_matched:
        entry_date = m["entry_date"]
        if sd and entry_date < sd:
            entry_date = sd
        row = [None] * 16
        row[0] = datetime(entry_date.year, entry_date.month, entry_date.day)
        row[1] = m["symbol"]
        row[2] = m["entry_price"]
        row[3] = m["qty"]
        close_date = m["close_date"]
        row[12] = datetime(close_date.year, close_date.month, close_date.day)
        row[13] = m["close_price"]
        multiplier = 100 if m.get("occ_symbol") else 1
        row[14] = (m["close_price"] - m["entry_price"]) * m["qty"] * multiplier
        occ = m.get("occ_symbol")
        if occ:
            parsed = _parse_occ_symbol(occ)
            if parsed:
                row[4] = f'{parsed["call_put"]} ${parsed["strike"]:.2f}'
                row[5] = (parsed["expiry"] - entry_date).days
                row[6] = datetime(parsed["expiry"].year, parsed["expiry"].month, parsed["expiry"].day)
        # Settlement marker (col 16): "exercised"/"assigned"/None — drives the
        # Win/Loss label + greying in the Trade_Log sheet, no text in Option col.
        row.append(m.get("settlement"))
        keyed_rows.append((m["entry_executed_at"], row))

    keyed_rows.sort(key=lambda x: x[0], reverse=True)
    data_rows = [row for _, row in keyed_rows]

    log.info("Journal: %d open, %d closed (%d long, %d short)",
             sum(1 for r in data_rows if r[13] is None),
             sum(1 for r in data_rows if r[13] is not None),
             len(long_matched), len(short_matched))
    return [headers] + data_rows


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
