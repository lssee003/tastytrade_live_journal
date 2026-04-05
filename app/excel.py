"""Workbook creation, updating, and saving."""

import logging
import sys
from pathlib import Path

import openpyxl

from app.settings import LIVE_JOURNAL_FILE
from app.journal import extract_open_symbols, read_manual_columns
from app.sheets import (
    build_trade_log_sheet,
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
    open_symbols = extract_open_symbols(journal_data)
    build_positions_sheet(wb, open_symbols, n, market_data)
    build_dashboard_sheet(wb, journal_data, account_data, n)

    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    _save(wb, LIVE_JOURNAL_FILE, "Created")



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
