"""Workbook assembly and saving."""

import logging
import sys
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

import openpyxl

from app.core import store
from app.core.models import Snapshot
from app.journaling import gamify
from app.trades import metrics
from app.trades.journal import extract_open_symbols
from app.system.platform import (
    close_excel_workbook,
    excel_has_unsaved_changes,
    reopen_in_excel,
    save_excel_workbook,
    wait_for_cloud_sync,
)
from app.core.settings import DATA_DIR, LIVE_JOURNAL_FILE
from app.workbook.sheets import (
    build_trade_log_sheet,
    build_positions_sheet,
    build_dashboard_sheet,
    build_risk_calc_sheet,
)
from app.workbook.sheets.risk_calc import INPUT_LABELS
from app.workbook.sheets.trade_log import read_entries

log = logging.getLogger("journal")

SYNC_TIMEOUT = 60  # seconds to wait for OneDrive before giving up
UPLOAD_SETTLE = 60  # OneDrive reports a write as uploaded before it lands; reopening
                    # sooner pauses the file and Excel shows "Save Again"
REBUILD_ATTEMPTS = 2  # rebuild again if a cloud version lands on top of ours


def create_live_journal(snap: Snapshot):
    """Rebuild the workbook from a snapshot plus the journal store.

    Journal edits typed into the previous workbook are folded into the store
    first, so a rebuild never drops them.
    """
    with store.building():
        # Save so edits typed in Excel reach the cloud, then close so we don't
        # overwrite a file Excel has open. Excel saves straight to OneDrive's
        # servers, so the local file only catches up when OneDrive downloads it.
        saved_at = time.time() if excel_has_unsaved_changes(LIVE_JOURNAL_FILE) else None
        save_excel_workbook(LIVE_JOURNAL_FILE)
        close_excel_workbook(LIVE_JOURNAL_FILE)
        try:
            # Wait for that save to land locally before reading it back, or the
            # download lands on top of our rebuild.
            blocker = wait_for_cloud_sync(LIVE_JOURNAL_FILE, SYNC_TIMEOUT, saved_at)
            if blocker:
                # Still record live stops: Init SL is the first stop seen, and a
                # stop that fills while we wait would otherwise never be captured.
                with store.locked():
                    entries = store.load_entries()
                    store.apply_live_stops(entries, snap.trades, snap.stop_orders)
                    store.save_entries(entries)
                store.set_workbook_pending(True)
                log.warning("Workbook not updated: %s. Trades and journal entries are "
                            "saved; the workbook will be retried.", blocker)
                return
            for attempt in range(1, REBUILD_ATTEMPTS + 1):
                ours = _rebuild(snap)
                store.set_workbook_pending(False)
                # Reopening before the upload lands makes OneDrive pause the file
                # and Excel show "Save Again".
                written_at = LIVE_JOURNAL_FILE.stat().st_mtime
                blocker = wait_for_cloud_sync(LIVE_JOURNAL_FILE, SYNC_TIMEOUT, written_at)
                if blocker:
                    log.warning("Reopening the workbook before sync finished: %s", blocker)
                time.sleep(UPLOAD_SETTLE)
                if LIVE_JOURNAL_FILE.read_bytes() == ours:
                    break
                # A cloud version (e.g. an Excel save still downloading) replaced
                # our build; reopening now would show "Save Again".
                log.warning("OneDrive replaced the rebuilt workbook with a cloud "
                            "version (attempt %d of %d)", attempt, REBUILD_ATTEMPTS)
        finally:
            reopen_in_excel(LIVE_JOURNAL_FILE)


def _rebuild(snap: Snapshot) -> bytes:
    """Fold Excel edits into the store, then write a fresh workbook from it.

    Returns the bytes written.
    """
    previous = _load_previous()
    with store.locked():
        entries = store.load_entries()
        if previous and "Trade_Log" in previous.sheetnames:
            _merge_edits(entries, previous)
        store.apply_live_stops(entries, snap.trades, snap.stop_orders)
        store.save_entries(entries)

    wb = _build(snap, entries, _read_calc_inputs(previous))
    wb.properties.created = _new_build_time()
    # Recorded before the file is written, so no copy is ever out there unrecognised
    store.save_written(_build_id(wb), read_entries(wb["Trade_Log"]))
    return _save(wb, LIVE_JOURNAL_FILE)


def _build_id(wb) -> str:
    """Which build a workbook came from: its creation time, which Excel keeps on save."""
    created = wb.properties.created
    return created.strftime("%Y-%m-%dT%H:%M:%S") if created else ""


def _new_build_time() -> datetime:
    """Now (UTC, whole seconds, as stored in the file), but later than every known build."""
    now = datetime.now(timezone.utc).replace(tzinfo=None, microsecond=0)
    last = max(store.load_written(), default=None)
    return max(now, datetime.fromisoformat(last) + timedelta(seconds=1)) if last else now


def _merge_edits(entries: dict, previous: openpyxl.Workbook):
    """Fold cells edited in Excel into entries, judged against that copy's own build."""
    build = _build_id(previous)
    built = store.load_written().get(build)
    if built is None:
        log.warning("Workbook is from an unknown build (%s) — ignoring its journal cells, "
                    "keeping journal.json", build or "no date")
        return
    sheet = read_entries(previous["Trade_Log"])
    changed = store.merge_workbook_edits(entries, sheet, built)
    if changed:
        log.info("Picked up %d journal edit(s) made in Excel", changed)
        # Edits are now in the store; if this copy comes back, don't replay them.
        store.save_entries(entries)
        store.save_written(build, {**built, **sheet})


def _build(snap: Snapshot, entries: dict, calc_inputs: dict) -> openpyxl.Workbook:
    """Trade_Log, Positions, Dashboard, Risk_Calc."""
    wb = openpyxl.Workbook()
    trades = snap.trades

    n = build_trade_log_sheet(wb, trades, entries)
    build_positions_sheet(wb, extract_open_symbols(trades), n, snap.market, snap.stop_orders,
                          snap.fetched_at)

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
        "fetched_at": snap.fetched_at,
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


def _save(wb, path: Path) -> bytes:
    """Save workbook and return the bytes written; exits if the file is locked.

    Builds the file in data/ (outside the OneDrive folder), then copies its
    bytes over the existing workbook. Overwriting in place keeps the same file,
    so OneDrive sees one modification instead of a delete + create, which is
    what triggered its "deleted files are removed everywhere" notice.
    """
    tmp_path = DATA_DIR / f"{path.stem}.building.xlsx"
    try:
        wb.save(str(tmp_path))
        data = tmp_path.read_bytes()
        path.write_bytes(data)
        log.info("Created %s", path)
        return data
    except PermissionError:
        log.error("%s is open in another application. Close it and retry.", path)
        sys.exit(1)
    finally:
        tmp_path.unlink(missing_ok=True)
