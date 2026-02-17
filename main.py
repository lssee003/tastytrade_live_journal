#!/usr/bin/env python3
"""Tastytrade Live Trade Journal

Fetches live market data from yfinance and account/trade data from the
tastytrade API, and generates/updates live_journal.xlsx with pure Excel
formulas and Bloomberg Terminal dark styling.
"""

import argparse
import asyncio
import json
import logging
import subprocess
import sys
from datetime import datetime, time as dtime
from pathlib import Path
from zoneinfo import ZoneInfo

import openpyxl
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import yfinance as yf

# ─── Paths ────────────────────────────────────────────────────────────────────
LIVE_JOURNAL_FILE = Path("live_journal.xlsx")
CONFIG_FILE = Path("config/config.json")
ET = ZoneInfo("America/New_York")

# ─── Bloomberg Terminal Dark Theme ────────────────────────────────────────────
BG_PRIMARY = "1B1B1E"
BG_ALT = "2D2D30"
BG_HEADER = "3C3C3F"
TEXT_PRIMARY = "D4D4D4"
TEXT_HEADER = "FFFFFF"
COLOR_GREEN = "4EC9B0"
COLOR_RED = "F44747"
COLOR_BLUE = "569CD6"
BORDER_COLOR = "3C3C3F"

FONT_BODY = Font(name="Consolas", size=11, color=TEXT_PRIMARY)
FONT_HEADER = Font(name="Consolas", size=12, color=TEXT_HEADER, bold=True)
FONT_TITLE = Font(name="Consolas", size=16, color=TEXT_HEADER, bold=True)
ROW_HEIGHT_DATA = 22
ROW_HEIGHT_HEADER = 28
FILL_PRIMARY = PatternFill("solid", fgColor=BG_PRIMARY)
FILL_ALT = PatternFill("solid", fgColor=BG_ALT)
FILL_HEADER = PatternFill("solid", fgColor=BG_HEADER)
THIN_BORDER = Border(
    left=Side("thin", BORDER_COLOR),
    right=Side("thin", BORDER_COLOR),
    top=Side("thin", BORDER_COLOR),
    bottom=Side("thin", BORDER_COLOR),
)

# ─── Logging ──────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-8s | %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("journal")


# ═══════════════════════════════════════════════════════════════════════════════
# Config & Auth
# ═══════════════════════════════════════════════════════════════════════════════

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


# ═══════════════════════════════════════════════════════════════════════════════
# Data Fetching
# ═══════════════════════════════════════════════════════════════════════════════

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
    history = await account.get_history(session, per_page=250, page_offset=None)
    trades = [t for t in history if t.transaction_type == "Trade"]

    # Starting NLV: prefer BOD snapshot at start_date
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


# ═══════════════════════════════════════════════════════════════════════════════
# Journal Reading
# ═══════════════════════════════════════════════════════════════════════════════

def extract_symbols(journal_data: list[list]) -> list[str]:
    """Unique ticker symbols from column B."""
    return sorted({row[1] for row in journal_data[1:] if row[1] is not None})


def extract_open_symbols(journal_data: list[list]) -> list[str]:
    """Symbols with at least one open position (column N empty)."""
    syms = set()
    for row in journal_data[1:]:
        if row[1] is not None and row[13] is None:  # B=ticker, N=closing
            syms.add(row[1])
    return sorted(syms)


def build_journal_from_api(positions, trades, start_date: str | None = None) -> list[list]:
    """Build journal data from live tastytrade positions and trade history.

    Includes both currently-open positions AND closed round-trip trades.
    Handles both long (BTO→STC) and short (STO→BTC) trades.
    Short positions use negative quantity so Excel formulas work correctly:
      Long P&L  = (close - entry) * (+qty)
      Short P&L = (close - entry) * (-qty)

    Uses FIFO matching per symbol per direction. Sorted by date descending.
    """
    from collections import defaultdict
    from datetime import date as dt_date

    headers = [
        "Date", "Ticker", "Entry", "Qty", "Option", "DTE", "Expiry", "SL",
        "Strategy", "Rationale", "\u2b50", "Notes",
        "Closing Date", "Closing", "Closing P&L", "AAR",
    ]

    sd = dt_date.fromisoformat(start_date) if start_date else None

    # Filter trades from start_date onwards
    relevant = trades
    if sd:
        relevant = [t for t in trades if t.transaction_date >= sd]

    # Separate into four buckets: long opens, long closes, short opens, short closes
    long_opens: dict[str, list] = defaultdict(list)
    long_closes: dict[str, list] = defaultdict(list)
    short_opens: dict[str, list] = defaultdict(list)
    short_closes: dict[str, list] = defaultdict(list)

    for t in sorted(relevant, key=lambda x: x.executed_at):
        sym = t.underlying_symbol
        if t.transaction_sub_type == "Buy to Open":
            long_opens[sym].append(t)
        elif t.transaction_sub_type == "Sell to Close":
            long_closes[sym].append(t)
        elif t.transaction_sub_type == "Sell to Open":
            short_opens[sym].append(t)
        elif t.transaction_sub_type == "Buy to Close":
            short_closes[sym].append(t)

    def aggregate_fills(fill_list):
        """Group fills by (symbol, txn_date) and return aggregated entries."""
        grouped: dict[tuple, dict] = {}
        for t in fill_list:
            key = (t.underlying_symbol, t.transaction_date)
            if key not in grouped:
                grouped[key] = {
                    "symbol": t.underlying_symbol,
                    "date": t.transaction_date,
                    "executed_at": t.executed_at,
                    "total_cost": 0.0,
                    "total_qty": 0.0,
                }
            g = grouped[key]
            qty = float(t.quantity)
            price = float(t.price)
            g["total_qty"] += qty
            g["total_cost"] += qty * price
            if t.executed_at < g["executed_at"]:
                g["executed_at"] = t.executed_at
        result = []
        for g in grouped.values():
            g["avg_price"] = g["total_cost"] / g["total_qty"] if g["total_qty"] else 0
            result.append(g)
        return sorted(result, key=lambda x: x["executed_at"])

    def fifo_match(opens_map, closes_map, qty_sign: int):
        """FIFO match opens with closes. qty_sign: +1 for longs, -1 for shorts."""
        matched = []
        remaining = {}
        all_syms = set(opens_map.keys()) | set(closes_map.keys())
        for sym in all_syms:
            sym_opens = aggregate_fills(opens_map.get(sym, []))
            sym_closes = aggregate_fills(closes_map.get(sym, []))
            open_queue = list(sym_opens)
            for close in sym_closes:
                close_qty = close["total_qty"]
                while close_qty > 0 and open_queue:
                    o = open_queue[0]
                    match_qty = min(o["total_qty"], close_qty)
                    matched.append({
                        "symbol": sym,
                        "entry_date": o["date"],
                        "entry_price": o["avg_price"],
                        "qty": int(match_qty) * qty_sign,
                        "close_date": close["date"],
                        "close_price": close["avg_price"],
                    })
                    o["total_qty"] -= match_qty
                    close_qty -= match_qty
                    if o["total_qty"] <= 0:
                        open_queue.pop(0)
            remaining[sym] = [(o, qty_sign) for o in open_queue if o["total_qty"] > 0]
        return matched, remaining

    # Match longs (BTO→STC) and shorts (STO→BTC) separately
    long_matched, long_remaining = fifo_match(long_opens, long_closes, +1)
    short_matched, short_remaining = fifo_match(short_opens, short_closes, -1)

    all_matched = long_matched + short_matched
    all_remaining: dict[str, list] = {}
    for d in (long_remaining, short_remaining):
        for sym, entries in d.items():
            all_remaining.setdefault(sym, []).extend(entries)

    # Build rows
    data_rows: list[list] = []

    # Open positions
    for sym in sorted(all_remaining.keys()):
        for o, qty_sign in all_remaining[sym]:
            entry_date = o["date"]
            if sd and entry_date < sd:
                entry_date = sd
            row = [None] * 16
            row[0] = datetime(entry_date.year, entry_date.month, entry_date.day)
            row[1] = sym
            row[2] = o["avg_price"]
            row[3] = int(o["total_qty"]) * qty_sign  # negative for shorts
            data_rows.append(row)

    # Closed round-trips
    for m in all_matched:
        entry_date = m["entry_date"]
        if sd and entry_date < sd:
            entry_date = sd
        row = [None] * 16
        row[0] = datetime(entry_date.year, entry_date.month, entry_date.day)
        row[1] = m["symbol"]
        row[2] = m["entry_price"]
        row[3] = m["qty"]  # already signed
        close_date = m["close_date"]
        row[12] = datetime(close_date.year, close_date.month, close_date.day)
        row[13] = m["close_price"]
        row[14] = (m["close_price"] - m["entry_price"]) * m["qty"]
        data_rows.append(row)

    # Sort by date descending (latest first)
    data_rows.sort(key=lambda r: r[0], reverse=True)

    log.info("Journal: %d open, %d closed (%d long, %d short)",
             sum(1 for r in data_rows if r[13] is None),
             sum(1 for r in data_rows if r[13] is not None),
             len(long_matched), len(short_matched))
    return [headers] + data_rows


def read_symbols_from_live_journal() -> list[str]:
    """Read ticker symbols from Market_Data sheet of an existing live_journal."""
    wb = openpyxl.load_workbook(str(LIVE_JOURNAL_FILE), data_only=True)
    ws = wb["Market_Data"]
    symbols = []
    for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
        if row[0] is not None:
            symbols.append(row[0])
    wb.close()
    return sorted(symbols)


# ═══════════════════════════════════════════════════════════════════════════════
# Dark Theme Helpers
# ═══════════════════════════════════════════════════════════════════════════════

def apply_dark_theme(ws, header_row=1, data_start=2, data_end=None, num_cols=None,
                     col_widths: dict[str, float] | None = None):
    """Apply Bloomberg Terminal dark styling to a worksheet."""
    if data_end is None:
        data_end = ws.max_row
    if num_cols is None:
        num_cols = ws.max_column

    # Header row
    ws.row_dimensions[header_row].height = ROW_HEIGHT_HEADER
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=header_row, column=col)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Data rows with alternating fills
    for row in range(data_start, data_end + 1):
        ws.row_dimensions[row].height = ROW_HEIGHT_DATA
        fill = FILL_PRIMARY if (row - data_start) % 2 == 0 else FILL_ALT
        for col in range(1, num_cols + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = FONT_BODY
            cell.fill = fill
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")

    # Column widths — use explicit map if provided, else sensible auto
    if col_widths:
        for letter, w in col_widths.items():
            ws.column_dimensions[letter].width = w
    else:
        for col in range(1, num_cols + 1):
            max_len = 0
            for row in range(1, data_end + 1):
                val = ws.cell(row=row, column=col).value
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[get_column_letter(col)].width = min(max(max_len + 3, 10), 30)

    # Freeze top row & set tab color
    ws.freeze_panes = f"A{data_start}"
    ws.sheet_properties.tabColor = COLOR_BLUE


def add_pnl_conditional_formatting(ws, col_letter: str, start_row: int, end_row: int):
    """Green font for positive values, red font for negative values."""
    green = Font(name="Consolas", size=11, color=COLOR_GREEN)
    red = Font(name="Consolas", size=11, color=COLOR_RED)
    rng = f"{col_letter}{start_row}:{col_letter}{end_row}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0"], font=green))
    ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], font=red))


# ═══════════════════════════════════════════════════════════════════════════════
# Sheet Builders
# ═══════════════════════════════════════════════════════════════════════════════

def build_trade_log_sheet(wb, journal_data: list[list]) -> int:
    """Build the Trade_Log sheet. Returns last data row number (n)."""
    ws = wb.active
    ws.title = "Trade_Log"

    # Headers A-P from journal + Q-T added
    original_headers = journal_data[0]
    extended = original_headers + ["Realized P&L", "Cumulative P&L", "Win/Loss", "% Return"]
    for c, h in enumerate(extended, 1):
        ws.cell(row=1, column=c, value=h)

    data_rows = journal_data[1:]
    n = 1 + len(data_rows)  # last data row
    for i, row_data in enumerate(data_rows):
        r = i + 2  # Excel row number

        # Columns A-P: verbatim values
        for c, val in enumerate(row_data, 1):
            ws.cell(row=r, column=c, value=val)

        # Q: Realized P&L
        ws.cell(row=r, column=17, value=f'=IF(N{r}="",0,(N{r}-C{r})*D{r})')
        # R: Cumulative P&L (sum all trades on or after this date)
        ws.cell(row=r, column=18, value=f"=SUMPRODUCT((A$2:A${n}>=A{r})*Q$2:Q${n})")
        # S: Win/Loss
        ws.cell(row=r, column=19,
                value=f'=IF(N{r}="","Open",IF(Q{r}>0,"Win",IF(Q{r}<0,"Loss","Break Even")))')
        # T: % Return
        ws.cell(row=r, column=20, value=f'=IF(N{r}="","",Q{r}/ABS(C{r}*D{r}))')
        ws.cell(row=r, column=20).number_format = "0.00%"

    # Number formats for currency columns
    for r in range(2, n + 1):
        for col in (3, 8, 14, 15, 17, 18):  # Entry, SL, Closing, Closing P&L, Realized, Cumul
            ws.cell(row=r, column=col).number_format = "#,##0.00"
        # Date format
        ws.cell(row=r, column=1).number_format = "YYYY-MM-DD"
        ws.cell(row=r, column=13).number_format = "YYYY-MM-DD"

    trade_log_widths = {
        "A": 12,   # Date
        "B": 8,    # Ticker
        "C": 10,   # Entry
        "D": 7,    # Qty
        "E": 14,   # Option
        "F": 6,    # DTE
        "G": 12,   # Expiry
        "H": 9,    # SL
        "I": 18,   # Strategy
        "J": 24,   # Rationale
        "K": 5,    # Star
        "L": 24,   # Notes
        "M": 14,   # Closing Date
        "N": 10,   # Closing
        "O": 14,   # Closing P&L
        "P": 24,   # AAR
        "Q": 14,   # Realized P&L
        "R": 16,   # Cumulative P&L
        "S": 12,   # Win/Loss
        "T": 10,   # % Return
    }
    apply_dark_theme(ws, num_cols=20, data_end=n, col_widths=trade_log_widths)

    # Conditional formatting on P&L columns
    for col_letter in ("O", "Q", "R"):
        add_pnl_conditional_formatting(ws, col_letter, 2, n)

    return n


def build_market_data_sheet(wb, market_data: dict):
    """Build the Market_Data sheet with raw yfinance values."""
    ws = wb.create_sheet("Market_Data")
    headers = [
        "Symbol", "Company Name", "Current Price", "Volume",
        "Previous Close", "Day High", "Day Low", "Last Updated",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for i, sym in enumerate(sorted(market_data), 2):
        d = market_data[sym]
        ws.cell(row=i, column=1, value=sym)
        ws.cell(row=i, column=2, value=d["name"])
        ws.cell(row=i, column=3, value=d["price"])
        ws.cell(row=i, column=4, value=d["volume"])
        ws.cell(row=i, column=5, value=d["prev_close"])
        ws.cell(row=i, column=6, value=d["day_high"])
        ws.cell(row=i, column=7, value=d["day_low"])
        ws.cell(row=i, column=8, value=now_str)

    last = 1 + len(market_data)
    for r in range(2, last + 1):
        for col in (3, 5, 6, 7):
            ws.cell(row=r, column=col).number_format = "#,##0.00"
        ws.cell(row=r, column=4).number_format = "#,##0"

    market_widths = {
        "A": 10, "B": 22, "C": 14, "D": 14,
        "E": 14, "F": 12, "G": 12, "H": 20,
    }
    apply_dark_theme(ws, num_cols=8, data_end=last, col_widths=market_widths)


def build_positions_sheet(wb, open_symbols: list[str], n: int):
    """Build the all-formula Positions sheet. n = last Trade_Log data row."""
    ws = wb.create_sheet("Positions")
    headers = [
        "Symbol", "Net Qty", "Avg Entry", "Current Price", "Market Value",
        "Cost Basis", "Unrealized P&L", "Unrealized %", "Realized P&L", "Total P&L",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)

    for i, sym in enumerate(open_symbols, 2):
        r = i
        # A: Symbol (raw value)
        ws.cell(row=r, column=1, value=sym)
        # B: Net Qty
        ws.cell(row=r, column=2,
                value=f'=SUMPRODUCT((Trade_Log!B$2:B${n}=A{r})*(Trade_Log!N$2:N${n}="")*Trade_Log!D$2:D${n})')
        # C: Avg Entry
        ws.cell(row=r, column=3,
                value=(f'=IF(B{r}=0,0,SUMPRODUCT((Trade_Log!B$2:B${n}=A{r})'
                       f'*(Trade_Log!N$2:N${n}="")*Trade_Log!C$2:C${n}'
                       f'*Trade_Log!D$2:D${n})/B{r})'))
        # D: Current Price
        ws.cell(row=r, column=4, value=f"=IFERROR(VLOOKUP(A{r},Market_Data!A:C,3,FALSE),0)")
        # E: Market Value
        ws.cell(row=r, column=5, value=f"=B{r}*D{r}")
        # F: Cost Basis
        ws.cell(row=r, column=6, value=f"=B{r}*C{r}")
        # G: Unrealized P&L
        ws.cell(row=r, column=7, value=f"=E{r}-F{r}")
        # H: Unrealized %
        ws.cell(row=r, column=8, value=f"=IF(F{r}=0,0,G{r}/F{r})")
        ws.cell(row=r, column=8).number_format = "0.00%"
        # I: Realized P&L
        ws.cell(row=r, column=9,
                value=f"=SUMPRODUCT((Trade_Log!B$2:B${n}=A{r})*Trade_Log!Q$2:Q${n})")
        # J: Total P&L
        ws.cell(row=r, column=10, value=f"=G{r}+I{r}")

    last_data = 1 + len(open_symbols)

    # Currency number formats
    for r in range(2, last_data + 1):
        for col in (3, 4, 5, 6, 7, 9, 10):
            ws.cell(row=r, column=col).number_format = "#,##0.00"

    # Totals row
    tr = last_data + 1
    ws.cell(row=tr, column=1, value="TOTAL")
    ws.cell(row=tr, column=1).font = Font(name="Consolas", size=11, color=TEXT_HEADER, bold=True)
    for col in (5, 6, 7, 9, 10):  # E, F, G, I, J
        cl = get_column_letter(col)
        ws.cell(row=tr, column=col, value=f"=SUM({cl}2:{cl}{last_data})")
        ws.cell(row=tr, column=col).number_format = "#,##0.00"

    positions_widths = {
        "A": 10, "B": 10, "C": 12, "D": 14, "E": 14,
        "F": 14, "G": 16, "H": 14, "I": 14, "J": 14,
    }
    apply_dark_theme(ws, num_cols=10, data_end=tr, col_widths=positions_widths)

    # Bold the totals row
    for col in range(1, 11):
        ws.cell(row=tr, column=col).font = Font(
            name="Consolas", size=11, color=TEXT_HEADER, bold=True
        )

    # Conditional formatting on P&L columns
    for cl in ("G", "I", "J"):
        add_pnl_conditional_formatting(ws, cl, 2, tr)


def build_dashboard_sheet(wb, journal_data: list[list], account_data: dict, n: int):
    """Build the Dashboard sheet with summary metrics, analytics, and chart."""
    ws = wb.create_sheet("Dashboard")

    TOTAL_COLS = 20
    TOTAL_ROWS = 60
    # Equity curve data lives in hidden columns far right
    EQ_COL = 16  # column P

    # ── Helper to style a panel header (merged 2 cols) ────────────────────────
    def _panel_header(row, col, title, accent_color=COLOR_BLUE):
        c1 = get_column_letter(col)
        c2 = get_column_letter(col + 1)
        ws.merge_cells(f"{c1}{row}:{c2}{row}")
        cell = ws.cell(row=row, column=col, value=title)
        cell.font = Font(name="Consolas", size=11, color=accent_color, bold=True)
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER
        ws.cell(row=row, column=col + 1).fill = FILL_HEADER
        ws.cell(row=row, column=col + 1).border = THIN_BORDER

    def _metric_row(row, col, label, value_or_formula, num_fmt="$#,##0.00",
                    is_formula=True, bold_val=False, idx=0):
        fill = FILL_PRIMARY if idx % 2 == 0 else FILL_ALT
        lbl = ws.cell(row=row, column=col, value=label)
        lbl.font = Font(name="Consolas", size=10, color=TEXT_PRIMARY)
        lbl.fill = fill
        lbl.border = THIN_BORDER
        lbl.alignment = Alignment(horizontal="left", vertical="center")

        val = ws.cell(row=row, column=col + 1, value=value_or_formula)
        val.font = Font(name="Consolas", size=10, color=TEXT_HEADER, bold=bold_val)
        val.fill = fill
        val.border = THIN_BORDER
        val.number_format = num_fmt
        val.alignment = Alignment(horizontal="right", vertical="center")

    # ══════════════════════════════════════════════════════════════════════════
    # ROW 1: Title
    # ══════════════════════════════════════════════════════════════════════════
    ws.merge_cells("A1:H1")
    title_cell = ws.cell(row=1, column=1, value="TASTYTRADE LIVE JOURNAL")
    title_cell.font = Font(name="Consolas", size=16, color=TEXT_HEADER, bold=True)
    title_cell.fill = FILL_HEADER
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36
    for c in range(2, 9):
        ws.cell(row=1, column=c).fill = FILL_HEADER

    # ROW 2: Subtitle
    ws.merge_cells("A2:H2")
    sub = ws.cell(row=2, column=1,
                  value=f"Last Updated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    sub.font = Font(name="Consolas", size=9, color=COLOR_BLUE)
    sub.fill = FILL_PRIMARY
    sub.alignment = Alignment(horizontal="center")
    for c in range(2, 9):
        ws.cell(row=2, column=c).fill = FILL_PRIMARY

    # ROW 3: spacer
    ws.row_dimensions[3].height = 8

    # ══════════════════════════════════════════════════════════════════════════
    # ROW 4-10: Three panels side by side
    #   A-B: Account Overview   D-E: Trade Statistics   G-H: Performance
    #   (C and F are narrow spacer columns)
    # ══════════════════════════════════════════════════════════════════════════

    # ── Panel 1: Account Overview (A4:B10) ────────────────────────────────────
    _panel_header(4, 1, "ACCOUNT OVERVIEW")
    acct_metrics = [
        ("Starting Capital",  account_data["nlv"],          False),
        ("Current NLV",       account_data["current_nlv"],  False),
        ("Cash Balance",      account_data["cash"],         False),
        ("Realized P&L",      "=SUM(Trade_Log!Q:Q)",        True),
        ("Unrealized P&L",    "=SUM(Positions!G:G)",        True),
        ("Total P&L",         "=B8+B9",                     True),
    ]
    for i, (label, val, is_f) in enumerate(acct_metrics):
        _metric_row(5 + i, 1, label, val, is_formula=is_f, bold_val=(i == 5), idx=i)
    add_pnl_conditional_formatting(ws, "B", 8, 10)

    # ── Panel 2: Trade Statistics (D4:E10) ────────────────────────────────────
    _panel_header(4, 4, "TRADE STATISTICS", COLOR_GREEN)
    stats = [
        ("Total Trades",   f'=COUNTIF(Trade_Log!N$2:N${n},"<>")',           "#,##0"),
        ("Win Rate",       "=IF(E5=0,0,E7/E5)",                             "0.0%"),
        ("Wins",           f'=COUNTIF(Trade_Log!S$2:S${n},"Win")',           "#,##0"),
        ("Losses",         f'=COUNTIF(Trade_Log!S$2:S${n},"Loss")',          "#,##0"),
        ("Break Even",     f'=COUNTIF(Trade_Log!S$2:S${n},"Break Even")',    "#,##0"),
        ("Avg Hold (days)",
         f'=IFERROR(SUMPRODUCT((Trade_Log!N$2:N${n}<>"")*1*(Trade_Log!M$2:M${n}-Trade_Log!A$2:A${n}))/COUNTIF(Trade_Log!N$2:N${n},"<>"),0)',
         "0.0"),
    ]
    for i, (label, formula, fmt) in enumerate(stats):
        _metric_row(5 + i, 4, label, formula, num_fmt=fmt, idx=i)
    # Color the win rate green/red
    add_pnl_conditional_formatting(ws, "E", 6, 6)

    # ── Panel 3: Performance (G4:H10) ─────────────────────────────────────────
    _panel_header(4, 7, "PERFORMANCE", "CE9178")
    perf = [
        ("Profit Factor",
         f'=IFERROR(SUMIF(Trade_Log!S$2:S${n},"Win",Trade_Log!Q$2:Q${n})/ABS(SUMIF(Trade_Log!S$2:S${n},"Loss",Trade_Log!Q$2:Q${n})),0)',
         "0.00"),
        ("Avg Win",
         f'=IFERROR(AVERAGEIF(Trade_Log!S$2:S${n},"Win",Trade_Log!Q$2:Q${n}),0)',
         "$#,##0.00"),
        ("Avg Loss",
         f'=IFERROR(AVERAGEIF(Trade_Log!S$2:S${n},"Loss",Trade_Log!Q$2:Q${n}),0)',
         "$#,##0.00"),
        ("Largest Win",
         f'=IFERROR(MAXIFS(Trade_Log!Q$2:Q${n},Trade_Log!S$2:S${n},"Win"),0)',
         "$#,##0.00"),
        ("Largest Loss",
         f'=IFERROR(MINIFS(Trade_Log!Q$2:Q${n},Trade_Log!S$2:S${n},"Loss"),0)',
         "$#,##0.00"),
        ("Expectancy",
         "=IF(E5=0,0,B10/E5)",
         "$#,##0.00"),
    ]
    for i, (label, formula, fmt) in enumerate(perf):
        _metric_row(5 + i, 7, label, formula, num_fmt=fmt, idx=i)
    add_pnl_conditional_formatting(ws, "H", 6, 10)

    # Row heights for metric rows
    for r in range(4, 11):
        ws.row_dimensions[r].height = 24
    ws.row_dimensions[4].height = 26

    # ══════════════════════════════════════════════════════════════════════════
    # ROW 11: spacer
    # ══════════════════════════════════════════════════════════════════════════
    ws.row_dimensions[11].height = 8

    # ══════════════════════════════════════════════════════════════════════════
    # Equity Curve Data — hidden in columns P-R (used by chart)
    # ══════════════════════════════════════════════════════════════════════════
    dates = sorted({row[0] for row in journal_data[1:] if row[0] is not None})
    # Header
    ws.cell(row=1, column=EQ_COL, value="Date")
    ws.cell(row=1, column=EQ_COL + 1, value="Cumulative P&L")
    ws.cell(row=1, column=EQ_COL + 2, value="Portfolio Value")
    for i, dt in enumerate(dates):
        r = 2 + i
        ws.cell(row=r, column=EQ_COL, value=dt)
        ws.cell(row=r, column=EQ_COL, ).number_format = "YYYY-MM-DD"
        ws.cell(row=r, column=EQ_COL + 1,
                value=f"=SUMPRODUCT((Trade_Log!A$2:A${n}<=P{r})*Trade_Log!Q$2:Q${n})")
        ws.cell(row=r, column=EQ_COL + 2, value=f"=$B$5+Q{r}")

    # ══════════════════════════════════════════════════════════════════════════
    # ROW 12+: Chart (full width)
    # ══════════════════════════════════════════════════════════════════════════
    if dates:
        last_eq_row = 1 + len(dates)
        chart = LineChart()
        chart.title = "PORTFOLIO VALUE"
        chart.style = 13
        chart.width = 32
        chart.height = 14

        data_ref = Reference(ws, min_col=EQ_COL + 2, min_row=1, max_row=last_eq_row)
        cat_ref = Reference(ws, min_col=EQ_COL, min_row=2, max_row=last_eq_row)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cat_ref)

        # Dark chart area
        chart.graphical_properties = GraphicalProperties()
        chart.graphical_properties.solidFill = BG_PRIMARY

        # Dark plot area
        chart.plot_area.graphicalProperties = GraphicalProperties()
        chart.plot_area.graphicalProperties.solidFill = "222225"
        chart.plot_area.graphicalProperties.line.solidFill = BORDER_COLOR
        chart.plot_area.graphicalProperties.line.width = 12700

        # Series: bright blue smooth line
        series = chart.series[0]
        series.graphicalProperties.line.solidFill = COLOR_BLUE
        series.graphicalProperties.line.width = 28000
        series.smooth = True

        # Axis text: light Consolas
        chart.y_axis.txPr = _make_axis_text_props()
        chart.x_axis.txPr = _make_axis_text_props()
        chart.y_axis.title = None
        chart.x_axis.title = None
        chart.y_axis.numFmt = "$#,##0"
        chart.y_axis.delete = False
        chart.x_axis.delete = False

        # Subtle gridlines
        chart.y_axis.majorGridlines = _make_gridlines("3C3C3F")
        chart.x_axis.majorGridlines = None

        # Title text styling
        chart.title = _make_chart_title("PORTFOLIO VALUE")

        chart.legend = None
        ws.add_chart(chart, "A12")

    # ══════════════════════════════════════════════════════════════════════════
    # Dark background fill for entire visible area
    # ══════════════════════════════════════════════════════════════════════════
    for r in range(1, TOTAL_ROWS + 1):
        for c in range(1, TOTAL_COLS + 1):
            cell = ws.cell(row=r, column=c)
            if cell.fill == PatternFill() or cell.fill is None:
                cell.fill = FILL_PRIMARY

    # ── Column widths ─────────────────────────────────────────────────────────
    ws.column_dimensions["A"].width = 20   # labels
    ws.column_dimensions["B"].width = 16   # values
    ws.column_dimensions["C"].width = 2    # spacer
    ws.column_dimensions["D"].width = 18   # labels
    ws.column_dimensions["E"].width = 14   # values
    ws.column_dimensions["F"].width = 2    # spacer
    ws.column_dimensions["G"].width = 16   # labels
    ws.column_dimensions["H"].width = 14   # values
    for letter in "IJKLMNOT":
        ws.column_dimensions[letter].width = 10

    ws.freeze_panes = "A2"
    ws.sheet_properties.tabColor = COLOR_BLUE


def _make_axis_text_props():
    """Create axis text properties with light-colored Consolas font."""
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties, Font as DrawingFont

    rpr = CharacterProperties(
        sz=900,
        solidFill=TEXT_PRIMARY,
        latin=DrawingFont(typeface="Consolas"),
    )
    ppr = ParagraphProperties(defRPr=rpr)
    p = Paragraph(pPr=ppr)
    return RichText(p=[p])


def _make_chart_title(text: str):
    """Create a styled chart title with light Consolas font."""
    from openpyxl.chart.title import title_maker
    from openpyxl.drawing.text import (
        CharacterProperties, Font as DrawingFont,
    )

    title = title_maker(text)
    # Restyle the paragraph run properties
    rpr = CharacterProperties(
        sz=1100,
        b=True,
        solidFill=TEXT_HEADER,
        latin=DrawingFont(typeface="Consolas"),
    )
    for p in title.tx.rich.paragraphs:
        p.pPr.defRPr = rpr
        for run in (p.r or []):
            run.rPr = rpr
    return title


def _make_gridlines(color_hex: str):
    """Create subtle gridlines for chart axes."""
    from openpyxl.chart.axis import ChartLines

    gp = GraphicalProperties()
    gp.line.solidFill = color_hex
    gp.line.width = 6350  # 0.5pt in EMUs
    return ChartLines(spPr=gp)


# ═══════════════════════════════════════════════════════════════════════════════
# Excel Generation & Update
# ═══════════════════════════════════════════════════════════════════════════════

def create_live_journal(journal_data: list[list], market_data: dict, account_data: dict):
    """Build live_journal.xlsx from scratch with all 4 sheets."""
    wb = openpyxl.Workbook()

    n = build_trade_log_sheet(wb, journal_data)
    build_market_data_sheet(wb, market_data)
    open_symbols = extract_open_symbols(journal_data)
    build_positions_sheet(wb, open_symbols, n)
    build_dashboard_sheet(wb, journal_data, account_data, n)

    # Remove the default empty sheet if it somehow still exists
    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    _save(wb, LIVE_JOURNAL_FILE, "Created")


def update_market_data_only(market_data: dict):
    """Refresh the Market_Data sheet in an existing live_journal.xlsx."""
    wb = openpyxl.load_workbook(str(LIVE_JOURNAL_FILE))
    ws = wb["Market_Data"]

    # Clear existing data rows
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=8):
        for cell in row:
            cell.value = None

    # Write fresh data
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for i, sym in enumerate(sorted(market_data), 2):
        d = market_data[sym]
        ws.cell(row=i, column=1, value=sym)
        ws.cell(row=i, column=2, value=d["name"])
        ws.cell(row=i, column=3, value=d["price"])
        ws.cell(row=i, column=4, value=d["volume"])
        ws.cell(row=i, column=5, value=d["prev_close"])
        ws.cell(row=i, column=6, value=d["day_high"])
        ws.cell(row=i, column=7, value=d["day_low"])
        ws.cell(row=i, column=8, value=now_str)

    last = 1 + len(market_data)
    for r in range(2, last + 1):
        for col in (3, 5, 6, 7):
            ws.cell(row=r, column=col).number_format = "#,##0.00"
        ws.cell(row=r, column=4).number_format = "#,##0"

    apply_dark_theme(ws, num_cols=8, data_end=last)

    # Clear orphan rows beyond new data range
    for row in range(last + 1, ws.max_row + 1):
        for col in range(1, 9):
            cell = ws.cell(row=row, column=col)
            cell.value = None
            cell.fill = PatternFill()
            cell.font = Font()
            cell.border = Border()

    # Update Dashboard timestamp
    if "Dashboard" in wb.sheetnames:
        wb["Dashboard"].cell(
            row=2, column=1,
            value=f"Last Updated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        )

    _save(wb, LIVE_JOURNAL_FILE, "Updated Market_Data in")


def _save(wb, path: Path, verb: str):
    """Save workbook with PermissionError handling."""
    try:
        wb.save(str(path))
        log.info("%s %s", verb, path)
    except PermissionError:
        log.error("%s is open in another application. Close it and retry.", path)
        sys.exit(1)


# ═══════════════════════════════════════════════════════════════════════════════
# Scheduling
# ═══════════════════════════════════════════════════════════════════════════════

def is_market_hours() -> bool:
    """True if current ET time is Mon-Fri 9:30-16:00."""
    now = datetime.now(ET)
    if now.weekday() >= 5:
        return False
    return dtime(9, 30) <= now.time() <= dtime(16, 0)


def run_scheduler(args):
    """Run APScheduler to refresh Market_Data every 15 min during market hours."""
    from apscheduler.schedulers.blocking import BlockingScheduler

    def job():
        if not is_market_hours():
            log.info("Market closed — skipping refresh")
            return
        if not LIVE_JOURNAL_FILE.exists():
            log.info("No live_journal.xlsx — run without --schedule first")
            return
        log.info("Refreshing market data...")
        symbols = read_symbols_from_live_journal()
        market_data = fetch_market_data(symbols)
        update_market_data_only(market_data)

    scheduler = BlockingScheduler()
    scheduler.add_job(job, "interval", minutes=15)
    log.info("Scheduler started — refreshing every 15 min during market hours")
    log.info("Press Ctrl+C to stop")

    # Run once immediately
    job()

    try:
        scheduler.start()
    except KeyboardInterrupt:
        log.info("Scheduler stopped")


# ═══════════════════════════════════════════════════════════════════════════════
# Orchestrator & CLI
# ═══════════════════════════════════════════════════════════════════════════════

async def run_journal_update(args):
    """Main async orchestrator: fetch portfolio from API, create/update Excel."""
    config = load_config()

    if getattr(args, "rebuild", False) and LIVE_JOURNAL_FILE.exists():
        LIVE_JOURNAL_FILE.unlink()
        log.info("Deleted %s for rebuild", LIVE_JOURNAL_FILE)

    # Always re-fetch trades from API and rebuild all sheets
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
    }
    create_live_journal(journal_data, market_data, account_data)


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
    parser.add_argument(
        "--schedule", action="store_true",
        help="Auto-refresh Market_Data every 15 min during market hours",
    )
    parser.add_argument(
        "--sandbox", action="store_true",
        help="Use Tastytrade sandbox/certification environment",
    )
    parser.add_argument(
        "--rebuild", action="store_true",
        help="Delete live_journal.xlsx and regenerate from scratch",
    )
    parser.add_argument(
        "--init-git", action="store_true",
        help="Initialize git repo with .gitignore",
    )
    args = parser.parse_args()

    if args.init_git:
        init_git()
        return

    if args.schedule:
        run_scheduler(args)
    else:
        asyncio.run(run_journal_update(args))


if __name__ == "__main__":
    main()
