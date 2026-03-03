"""Workbook creation, updating, and saving."""

import logging
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Border, Font, PatternFill

from app.settings import LIVE_JOURNAL_FILE
from app.journal import extract_open_symbols, read_manual_columns
from app.theme import apply_dark_theme
from app.sheets import (
    build_trade_log_sheet,
    build_market_data_sheet,
    build_positions_sheet,
    build_dashboard_sheet,
)

log = logging.getLogger("journal")


def create_live_journal(journal_data: list[list], market_data: dict, account_data: dict):
    """Build live_journal.xlsx from scratch with all 4 sheets."""
    from app.platform import save_excel_workbook
    save_excel_workbook(LIVE_JOURNAL_FILE)
    manual_data = read_manual_columns()
    wb = openpyxl.Workbook()

    n = build_trade_log_sheet(wb, journal_data, manual_data)
    build_market_data_sheet(wb, market_data)
    open_symbols = extract_open_symbols(journal_data)
    build_positions_sheet(wb, open_symbols, n)
    build_dashboard_sheet(wb, journal_data, account_data, n)

    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    _save(wb, LIVE_JOURNAL_FILE, "Created")


def update_market_data_only(market_data: dict):
    """Refresh the Market_Data sheet in an existing live_journal.xlsx."""
    wb = openpyxl.load_workbook(str(LIVE_JOURNAL_FILE))
    ws = wb["Market_Data"]

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=8):
        for cell in row:
            cell.value = None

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

    if "Dashboard" in wb.sheetnames:
        wb["Dashboard"].cell(
            row=2, column=1,
            value=f"Last Updated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        )

    _save(wb, LIVE_JOURNAL_FILE, "Updated Market_Data in")


def _save(wb, path: Path, verb: str):
    """Save workbook with PermissionError handling."""
    from app.platform import reopen_in_excel

    try:
        wb.save(str(path))
        log.info("%s %s", verb, path)
    except PermissionError:
        log.error("%s is open in another application. Close it and retry.", path)
        sys.exit(1)
    reopen_in_excel(path)
