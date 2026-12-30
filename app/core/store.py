"""Journal entries and the last fetched snapshot, kept as JSON under data/.

journal.json is the source of truth for everything you write about a trade,
keyed by models.trade_key. Entries outlive the workbook: a trade that drops out
of it (start_date moved, --rebuild) keeps its notes, and they come back if the
trade does.

Edits typed straight into Trade_Log are still picked up. written.json records
what each recent build put in its journal cells, so a cell that no longer
matches was changed in Excel. It is kept per build because OneDrive or Excel can
put an older copy of the workbook back: judged against a newer build, that
copy's blanks would read as deletions and erase entries.
"""

import fcntl
import json
import os
from contextlib import contextmanager

from app.core.models import Snapshot, Trade
from app.core.settings import DATA_DIR

JOURNAL_FILE = DATA_DIR / "journal.json"    # {trade_key: {field: value}}
WRITTEN_FILE = DATA_DIR / "written.json"    # {build id: same shape, cells as built}
SNAPSHOT_FILE = DATA_DIR / "snapshot.json"  # models.Snapshot of the last refresh

PENDING_FILE = DATA_DIR / "workbook_pending"  # present while the workbook is behind the snapshot
KEEP_BUILDS = 100  # how far back an older workbook copy can still be recognised

FIELDS = ("sl", "strategy", "rationale", "stars", "notes", "aar", "init_sl")


@contextmanager
def locked(name: str = ".lock"):
    """Serialise read-modify-write of the store (refresh vs. journal window).

    Hold it only for the file access itself: a journal card is saved under it,
    and anything slow would leave that card waiting in memory.
    """
    DATA_DIR.mkdir(exist_ok=True)
    with open(DATA_DIR / name, "w") as f:
        fcntl.flock(f, fcntl.LOCK_EX)
        yield


def building():
    """Serialise workbook builds, which wait on Excel and OneDrive for a minute or more."""
    return locked(".build.lock")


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


def load_written() -> dict[str, dict[str, dict]]:
    """Cells as built, per build id. Drops the older single-build format, whose
    top-level keys were trade keys ("date|ticker")."""
    return {b: cells for b, cells in _read(WRITTEN_FILE, {}).items() if "|" not in b}


def save_written(build: str, cells: dict[str, dict]):
    """Record one build's cells, keeping the latest KEEP_BUILDS (ids sort by time)."""
    written = {**load_written(), build: cells}
    _write(WRITTEN_FILE, {b: written[b] for b in sorted(written)[-KEEP_BUILDS:]})


def set_workbook_pending(pending: bool):
    if pending:
        PENDING_FILE.touch()
    else:
        PENDING_FILE.unlink(missing_ok=True)


def workbook_pending() -> bool:
    """Whether OneDrive blocked the last workbook update, so it still has to be made."""
    return PENDING_FILE.exists()


def load_snapshot() -> Snapshot | None:
    data = _read(SNAPSHOT_FILE, None)
    return Snapshot.from_json(data) if data else None


def save_snapshot(snap: Snapshot):
    _write(SNAPSHOT_FILE, snap.to_json())


def merge_workbook_edits(entries: dict, sheet: dict, written: dict) -> int:
    """Fold cells changed in Excel since that copy was built into entries.

    sheet / written: {trade_key: {field: value}} as read now / as built.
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
