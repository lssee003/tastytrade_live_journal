"""Journal entries and the last fetched snapshot, kept as JSON under data/.

journal.json is the source of truth for everything you write about a trade,
keyed by models.trade_key. Entries outlive the workbook: a trade that drops out
of it (start_date moved, --rebuild) keeps its notes, and they come back if the
trade does.

Edits typed straight into Trade_Log are still picked up. written.json records
what the last build put in each journal cell, so a cell that no longer matches
it was changed in Excel.
"""

import fcntl
import json
import os
from contextlib import contextmanager

from app.models import Snapshot, Trade
from app.settings import DATA_DIR

JOURNAL_FILE = DATA_DIR / "journal.json"    # {trade_key: {field: value}}
WRITTEN_FILE = DATA_DIR / "written.json"    # same shape: cells as last written to Trade_Log
SNAPSHOT_FILE = DATA_DIR / "snapshot.json"  # models.Snapshot of the last refresh

FIELDS = ("sl", "strategy", "rationale", "stars", "notes", "aar", "init_sl")


@contextmanager
def locked():
    """Serialise read-modify-write of the store (refresh vs. journal window)."""
    DATA_DIR.mkdir(exist_ok=True)
    with open(DATA_DIR / ".lock", "w") as f:
        fcntl.flock(f, fcntl.LOCK_EX)
        yield


def _read(path, default):
    try:
        return json.loads(path.read_text())
    except FileNotFoundError:
        return default


def _write(path, obj):
    DATA_DIR.mkdir(exist_ok=True)
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(obj, indent=1, sort_keys=True))
    os.replace(tmp, path)


def load_entries() -> dict[str, dict]:
    return _read(JOURNAL_FILE, {})


def save_entries(entries: dict[str, dict]):
    _write(JOURNAL_FILE, {k: v for k, v in entries.items() if v})


def load_written() -> dict[str, dict]:
    return _read(WRITTEN_FILE, {})


def save_written(written: dict[str, dict]):
    _write(WRITTEN_FILE, written)


def load_snapshot() -> Snapshot | None:
    data = _read(SNAPSHOT_FILE, None)
    return Snapshot.from_json(data) if data else None


def save_snapshot(snap: Snapshot):
    _write(SNAPSHOT_FILE, snap.to_json())


def merge_workbook_edits(entries: dict, sheet: dict, written: dict) -> int:
    """Fold cells changed in Excel since the last build into entries.

    sheet / written: {trade_key: {field: value}} as read now / as last written.
    A cleared cell clears the field. Returns the number of fields changed.
    """
    changed = 0
    for key, cells in sheet.items():
        before = written.get(key, {})
        for f in FIELDS:
            if cells.get(f) == before.get(f):
                continue
            entry = entries.setdefault(key, {})
            if cells.get(f) is None:
                entry.pop(f, None)
            else:
                entry[f] = cells[f]
            changed += 1
    return changed


def apply_live_stops(entries: dict, trades: list[Trade], stop_orders: dict[str, float]):
    """Open trades follow their live stop order. Init SL is the first stop ever
    seen and then frozen, so trailing the stop never shrinks 1R after the fact."""
    for t in trades:
        if not t.is_open:
            continue
        entry = entries.get(t.key, {})
        if stop_orders.get(t.ticker) is not None:
            entry["sl"] = stop_orders[t.ticker]
        if entry.get("init_sl") is None and entry.get("sl") is not None:
            entry["init_sl"] = entry["sl"]
        if entry:
            entries[t.key] = entry


def apply_cards(entries: dict, cards: list[tuple[str, dict]]):
    """Store cards saved in the journaling window. A stop entered there is the
    trade's Init SL, and also its current SL while the trade is open."""
    for key, data in cards:
        entry = entries.setdefault(key, {})
        if data.get("sl") is not None:
            entry["init_sl"] = data["sl"]
            if data["is_open"]:
                entry["sl"] = data["sl"]
        for f in ("strategy", "rationale", "stars", "notes", "aar"):
            if data.get(f):
                entry[f] = data[f]
