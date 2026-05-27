"""Workbook creation, updating, and saving."""

import logging
import os
import sys
import time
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


def create_live_journal(journal_data: list[list], market_data: dict, account_data: dict, stop_orders: dict = None):
    """Build live_journal.xlsx from scratch with all 4 sheets."""
    from app.platform import save_excel_workbook, close_excel_workbook
    # Save first so manual edits are flushed to disk, then close before we overwrite.
    # This prevents Excel from showing a "file modified by another app" conflict dialog.
    save_excel_workbook(LIVE_JOURNAL_FILE)
    manual_data = read_manual_columns()
    close_excel_workbook(LIVE_JOURNAL_FILE)
    time.sleep(5)  # let OneDrive finish uploading before we overwrite
    wb = openpyxl.Workbook()

    n = build_trade_log_sheet(wb, journal_data, manual_data, stop_orders or {})
    open_symbols = extract_open_symbols(journal_data)
    build_positions_sheet(wb, open_symbols, n, market_data, stop_orders or {})

    # Compute P&L values in Python — avoids cross-sheet formula chains that
    # can trigger Excel's circular-reference detector on open.
    realized_pnl = sum(
        r[14] for r in journal_data[1:]
        if r[12] is not None and r[14] is not None
    )
    unrealized_pnl = sum(
        (market_data.get(r[1], {}).get("price", 0) - r[2]) * r[3]
        for r in journal_data[1:]
        if r[12] is None and r[4] is None  # open equity positions only
    )
    account_data["realized_pnl"] = round(realized_pnl, 2)
    account_data["unrealized_pnl"] = round(unrealized_pnl, 2)
    account_data["total_pnl"] = round(realized_pnl + unrealized_pnl, 2)

    build_dashboard_sheet(wb, journal_data, account_data, n)

    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    _save(wb, LIVE_JOURNAL_FILE, "Created")


def _save(wb, path: Path, verb: str):
    """Save workbook with PermissionError handling.

    Writes to a sibling .tmp file first, then atomically renames it into place.
    This prevents OneDrive from creating conflict copies when it detects a
    mid-write partial file in the watched sync folder.
    """
    from app.platform import reopen_in_excel

    tmp_path = path.with_suffix(".tmp")
    try:
        wb.save(str(tmp_path))
        os.replace(tmp_path, path)  # atomic swap; OneDrive sees one clean event
        log.info("%s %s", verb, path)
    except PermissionError:
        log.error("%s is open in another application. Close it and retry.", path)
        tmp_path.unlink(missing_ok=True)
        sys.exit(1)
    reopen_in_excel(path)
