"""Workbook assembly and saving."""

import logging
import shutil
import sys
import time
from pathlib import Path

import openpyxl

from app import gamify, metrics, store
from app.journal import extract_open_symbols
from app.models import Snapshot
from app.platform import close_excel_workbook, reopen_in_excel, save_excel_workbook
from app.settings import DATA_DIR, LIVE_JOURNAL_FILE
from app.sheets import (
    build_trade_log_sheet,
    build_positions_sheet,
    build_dashboard_sheet,
    build_risk_calc_sheet,
)
from app.sheets.risk_calc import INPUT_LABELS
from app.sheets.trade_log import read_entries

log = logging.getLogger("journal")


def create_live_journal(snap: Snapshot):
    """Rebuild the workbook from a snapshot plus the journal store.

    Journal edits typed into the previous workbook are folded into the store
    first, so a rebuild never drops them.
    """
    with store.locked():
        # Save first so manual edits are flushed to disk, then close before we overwrite.
        # This prevents Excel from showing a "file modified by another app" conflict dialog.
        save_excel_workbook(LIVE_JOURNAL_FILE)
        previous = _load_previous()
        close_excel_workbook(LIVE_JOURNAL_FILE)

        entries = store.load_entries()
        if previous and "Trade_Log" in previous.sheetnames:
            sheet = read_entries(previous["Trade_Log"])
            changed = store.merge_workbook_edits(entries, sheet, store.load_written())
            if changed:
                log.info("Picked up %d journal edit(s) made in Excel", changed)
        store.apply_live_stops(entries, snap.trades, snap.stop_orders)
        store.save_entries(entries)

        time.sleep(5)  # let OneDrive finish uploading before we overwrite
        wb = _build(snap, entries, _read_calc_inputs(previous))
        _save(wb, LIVE_JOURNAL_FILE)
        store.save_written(read_entries(wb["Trade_Log"]))
    reopen_in_excel(LIVE_JOURNAL_FILE)


def _build(snap: Snapshot, entries: dict, calc_inputs: dict) -> openpyxl.Workbook:
    """Trade_Log, Positions, Dashboard, Risk_Calc."""
    wb = openpyxl.Workbook()
    trades = snap.trades

    n = build_trade_log_sheet(wb, trades, entries)
    build_positions_sheet(wb, extract_open_symbols(trades), n, snap.market, snap.stop_orders)

    # Compute P&L values in Python — avoids cross-sheet formula chains that
    # can trigger Excel's circular-reference detector on open.
    realized = sum(t.pnl for t in metrics.closed_trades(trades))
    unrealized = sum(
        (snap.market.get(t.ticker, {}).get("price", 0) - t.entry_price) * t.qty
        for t in trades if t.is_open and t.option is None  # open equity positions only
    )
    account = {
        **snap.account,
        "realized_pnl": round(realized, 2),
        "unrealized_pnl": round(unrealized, 2),
        "total_pnl": round(realized + unrealized, 2),
    }

    stats = gamify.load_stats()
    journal_stats = {
        "xp": stats["xp"],
        "level": gamify.level_for(stats["xp"]),
        "streak": gamify.streak(stats),
    }
    build_dashboard_sheet(wb, trades, account, n, journal_stats)
    build_risk_calc_sheet(wb, account["current_nlv"], n, calc_inputs)

    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]
    wb.calculation.fullCalcOnLoad = True  # charts read formula cells; force a calc on open
    return wb


def _load_previous() -> openpyxl.Workbook | None:
    """The workbook as it stands now (cached values, not formulas), if readable."""
    if not LIVE_JOURNAL_FILE.exists():
        return None
    try:
        return openpyxl.load_workbook(str(LIVE_JOURNAL_FILE), data_only=True)
    except Exception as e:
        log.warning("Could not read the previous workbook: %s", e)
        return None


def _read_calc_inputs(previous: openpyxl.Workbook | None) -> dict:
    """Carry Risk_Calc inputs over from the previous workbook, matched by the
    label in column B so they survive layout changes."""
    if previous is None or "Risk_Calc" not in previous.sheetnames:
        return {}
    inputs = {}
    ws = previous["Risk_Calc"]
    for row in ws.iter_rows(min_row=1, max_row=40, min_col=2, max_col=3, values_only=True):
        label = str(row[0] or "")
        match = next((name for name in INPUT_LABELS if label.startswith(name)), None)
        if match:
            inputs[match] = row[1]
    return inputs


def _save(wb, path: Path):
    """Save workbook; exits if the file is locked.

    Builds the file in data/ (outside the OneDrive folder), then copies its
    bytes over the existing workbook. Overwriting in place keeps the same file,
    so OneDrive sees one modification instead of a delete + create, which is
    what triggered its "deleted files are removed everywhere" notice.
    """
    tmp_path = DATA_DIR / f"{path.stem}.building.xlsx"
    try:
        wb.save(str(tmp_path))
        shutil.copyfile(tmp_path, path)
        log.info("Created %s", path)
    except PermissionError:
        log.error("%s is open in another application. Close it and retry.", path)
        sys.exit(1)
    finally:
        tmp_path.unlink(missing_ok=True)
