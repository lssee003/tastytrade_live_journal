"""Gamified journaling popup for trades missing a Strategy or Rationale.

After each refresh, unjournaled trades are queued and a detached tkinter
window walks through them one card at a time. Every field earns XP (see
app.gamify); losing trades earn double. Skipping snoozes a trade until
tomorrow — it comes back, it never silently disappears.

Run `python main.py --journal` to work through the whole backlog on demand.
"""

import json
import logging
import os
import signal
import subprocess
import sys
import time
from datetime import date as dt_date, timedelta
from pathlib import Path

import openpyxl

from app import gamify
from app.settings import LIVE_JOURNAL_FILE

log = logging.getLogger("journal")

_LOGS = Path(__file__).resolve().parent.parent / "logs"
_SNOOZE_FILE = _LOGS / "prompted.json"          # {"snoozed": {trade_key: "YYYY-MM-DD"}}
_PENDING_FILE = _LOGS / "pending_prompts.json"  # trades handed to the detached window
_PID_FILE = _LOGS / "prompt.pid"                # present while a window is open

# Fixed chip order in the journaling window; custom typed tags are appended after.
_DEFAULT_TAGS = ["ABOVE ALL MA", "ABOVE MAJOR MA", "VOL SURGE", "INSIDE DAY", "VCP",
                 "MA WICK", "HOT THEME", "HIGH RS", "TML", "GAP UP", "EARNINGS",
                 "GAP FILL", "S→R FLIP", "R→S FLIP", "RED→GREEN", "GREEN→RED"]
_MAX_CUSTOM_TAGS = 6


# ─── Snoozes & window lock ───────────────────────────────────────────────────

def _load_snoozes() -> dict[str, str]:
    try:
        data = json.loads(_SNOOZE_FILE.read_text())
        return data.get("snoozed", {}) if isinstance(data, dict) else {}
    except Exception:
        return {}


def _snooze(keys: list[str]):
    if not keys:
        return
    snoozed = _load_snoozes()
    until = (dt_date.today() + timedelta(days=1)).isoformat()
    snoozed.update({k: until for k in keys})
    _LOGS.mkdir(exist_ok=True)
    _SNOOZE_FILE.write_text(json.dumps({"snoozed": snoozed}, indent=1))


def _window_open() -> bool:
    try:
        os.kill(int(_PID_FILE.read_text()), 0)
        return True
    except (FileNotFoundError, ValueError, ProcessLookupError, PermissionError):
        return False


def _focus_window():
    """Ask the open window to jump to the front (handled in prompt_ui)."""
    try:
        os.kill(int(_PID_FILE.read_text()), signal.SIGUSR1)
    except (FileNotFoundError, ValueError, ProcessLookupError, PermissionError):
        pass


# ─── Reading the workbook ────────────────────────────────────────────────────

def _trade_key(row) -> str:
    """Unique key for a trade row: date|ticker|option."""
    return f"{row[0]}|{row[1]}|{row[4]}"


def _find_unjournaled(ignore_snooze: bool = False) -> tuple[list[dict], dict]:
    """Trade_Log rows missing Strategy or Rationale, plus context for the form."""
    if not LIVE_JOURNAL_FILE.exists():
        return [], {}
    from app.journal import _strip_pills, header_index

    wb = openpyxl.load_workbook(str(LIVE_JOURNAL_FILE), data_only=True)
    if "Trade_Log" not in wb.sheetnames:
        wb.close()
        return [], {}

    today = dt_date.today().isoformat()
    snoozed = {} if ignore_snooze else _load_snoozes()
    trades, tag_counts = [], {}

    ws = wb["Trade_Log"]
    win_loss, init_sl = header_index(ws, "Win/Loss"), header_index(ws, "Init SL")
    width = max(win_loss, init_sl) + 1
    for row in ws.iter_rows(min_row=2, max_col=width, values_only=True):
        row = list(row) + [None] * (width - len(row))
        if row[1] is None:
            continue
        rationale = _strip_pills(row[10])
        for tag in (rationale or "").split(","):
            if tag.strip():
                tag_counts[tag.strip().upper()] = tag_counts.get(tag.strip().upper(), 0) + 1

        key = _trade_key(row)
        if row[9] and rationale:
            continue
        if snoozed.get(key, "") > today:
            continue
        date_val = row[0].strftime("%d %b %Y") if hasattr(row[0], "strftime") else str(row[0] or "")
        settled = row[win_loss] in ("Exercised", "Assigned")
        trades.append({
            "key": key,
            "date": date_val,
            "ticker": str(row[1]),
            "entry": row[2] or 0.0,
            "qty": row[3] or 0,
            "option": row[4],
            "is_open": row[13] is None,
            "pnl": None if settled else row[15],
            "sl": row[init_sl] if row[init_sl] is not None else row[7],
            "strategy": row[9],
            "rationale": rationale,
            "stars": row[11],
            "notes": row[12],
            "aar": row[16],
        })

    nlv = None
    if "Risk_Calc" in wb.sheetnames:
        nlv = wb["Risk_Calc"]["C6"].value
    wb.close()

    custom = sorted((t for t in tag_counts if t not in _DEFAULT_TAGS), key=lambda t: -tag_counts[t])
    tags = _DEFAULT_TAGS + custom[:_MAX_CUSTOM_TAGS]
    return trades, {"nlv": nlv if isinstance(nlv, (int, float)) else None, "tags": tags}


# ─── Writing entries back ────────────────────────────────────────────────────

def _write_entries(entries: list[tuple[str, dict]]):
    """Write saved cards into Trade_Log, locating rows by trade key (not row
    number — a refresh may have inserted rows while the window was open)."""
    if not entries:
        return
    from app.platform import save_excel_workbook, close_excel_workbook, reopen_in_excel
    from app.sheets.trade_log import _to_pills

    save_excel_workbook(LIVE_JOURNAL_FILE)
    close_excel_workbook(LIVE_JOURNAL_FILE)
    time.sleep(2)

    wb = openpyxl.load_workbook(str(LIVE_JOURNAL_FILE))
    from app.journal import header_index

    ws = wb["Trade_Log"]
    init_sl_col = header_index(ws, "Init SL") + 1
    rows = {}
    for r in range(2, ws.max_row + 1):
        vals = [ws.cell(row=r, column=c).value for c in (1, 2, 3, 4, 5)]
        rows[_trade_key(vals)] = r

    for key, data in entries:
        r = rows.get(key)
        if r is None:
            log.warning("Trade %s no longer in Trade_Log — entry not saved", key)
            continue
        if data.get("sl") is not None:
            ws.cell(row=r, column=init_sl_col, value=data["sl"])  # Init SL
            if data["is_open"]:
                ws.cell(row=r, column=8, value=data["sl"])      # H SL
        for field, col in (("strategy", 10), ("rationale", 11), ("stars", 12),
                           ("notes", 13), ("aar", 17)):
            val = data.get(field)
            if val:
                ws.cell(row=r, column=col, value=_to_pills(val) if field == "rationale" else val)

    tmp_path = LIVE_JOURNAL_FILE.with_suffix(".tmp")
    try:
        wb.save(str(tmp_path))
        os.replace(tmp_path, LIVE_JOURNAL_FILE)
        log.info("Saved %d journal entr%s", len(entries), "y" if len(entries) == 1 else "ies")
    except PermissionError:
        log.error("File locked — could not save journal entries")
        tmp_path.unlink(missing_ok=True)
    wb.close()
    reopen_in_excel(LIVE_JOURNAL_FILE)


def detect_stop(ticker: str) -> float | None:
    """Ask the API for the live stop on `ticker` right now (blocking).

    Returns None when there's no working stop order or the API can't be reached.
    """
    import asyncio
    from tastytrade import Account
    from app.api import fetch_stop_orders
    from app.settings import create_session, load_config

    async def lookup():
        config = load_config()
        session = create_session(config)
        account = await Account.get(session, account_number=config["account_number"])
        return (await fetch_stop_orders(session, account)).get(ticker)

    try:
        return asyncio.run(lookup())
    except (Exception, SystemExit) as e:  # load_config exits on bad config
        log.warning("Stop detection failed for %s: %s", ticker, e)
        return None


# ─── The form ────────────────────────────────────────────────────────────────

def _run_form(trades: list[dict], context: dict) -> tuple[list, list, dict | None]:
    """Show the journaling window. Returns (saved entries, skipped keys, summary)."""
    try:
        from app.prompt_ui import JournalWindow
    except ImportError:
        log.warning("tkinter not available — skipping prompt")
        return [], [], None
    window = JournalWindow(trades, context)
    window.run()
    return window.saved, window.skipped, window.summary


def _journal(trades: list[dict], context: dict):
    saved, skipped, _ = _run_form(trades, context)
    _snooze(skipped)
    _write_entries(saved)
    for key, data in saved:
        log.info("Journaled %s", key)


def _run_prompts_inline():
    """Entry point of the detached window process (python -m app.prompt)."""
    if not _PENDING_FILE.exists():
        return
    try:
        trades, context = json.loads(_PENDING_FILE.read_text())
    except Exception:
        return
    _PENDING_FILE.unlink(missing_ok=True)
    _journal_with_pid(trades, context)


def _journal_with_pid(trades: list[dict], context: dict):
    """Run the window, advertising its PID so others can find and focus it."""
    _LOGS.mkdir(exist_ok=True)
    _PID_FILE.write_text(str(os.getpid()))
    try:
        _journal(trades, context)
    finally:
        _PID_FILE.unlink(missing_ok=True)


def journal_backlog():
    """`python main.py --journal`: every unjournaled trade, snoozed or not.

    Also what clicking the notification banner runs — if a window is already
    open it is brought to the front instead of opening a second one.
    """
    if _window_open():
        log.info("Journal window already open — bringing it to the front")
        _focus_window()
        return
    trades, context = _find_unjournaled(ignore_snooze=True)
    if not trades:
        log.info("Journal is complete — nothing to fill in")
        return
    log.info("%d trade(s) in the journaling backlog", len(trades))
    _journal_with_pid(trades, context)


_NOTIFIER_APP = Path.home() / "Applications" / "Trade Journal.app"  # sh assets/build_notifier.sh
_NOTIFY_FILE = _LOGS / "notify.txt"                                # read (then deleted) by the app


def _notify(title: str, subtitle: str, message: str, sound: str = "Glass"):
    """Show a macOS notification banner.

    Goes through the Trade Journal notifier app so the banner carries its icon;
    falls back to plain osascript (Script Editor icon) if the app isn't built.
    """
    try:
        if _NOTIFIER_APP.exists():
            _LOGS.mkdir(exist_ok=True)
            _NOTIFY_FILE.write_text("\n".join([title, subtitle, message, sound]))
            subprocess.run(["open", "-g", str(_NOTIFIER_APP)], capture_output=True, timeout=5)
        else:
            script = (f'display notification "{message}" with title "{title}" '
                      f'subtitle "{subtitle}" sound name "{sound}"')
            subprocess.run(["osascript", "-e", script], capture_output=True, timeout=5)
    except Exception:
        pass


def _notify_backlog(count: int):
    """The 'trades waiting' banner, with streak + level as the hook."""
    stats = gamify.load_stats()
    lvl = gamify.level_for(stats["xp"])
    run = gamify.streak(stats)
    hook = f"🔥 {run}-trade streak on the line" if run else "⚡ Start a streak"
    _notify(f"📈 {count} trade{'s' if count != 1 else ''} to journal",
            f"Lv {lvl['level']} {lvl['title']} · {stats['xp']} XP",
            f"{hook} — losers pay double XP 💰")


def prompt_new_trades():
    """Called after each refresh: queue unjournaled trades in a detached window.

    Only one window at a time — if one is already open, the trades will be
    picked up by the next refresh after it closes.
    """
    if _window_open():
        log.info("Journal window already open — not spawning another")
        return
    trades, context = _find_unjournaled()
    if not trades:
        log.info("No new trades need journaling")
        return

    log.info("%d trade(s) need journaling — spawning prompt", len(trades))
    _notify_backlog(len(trades))
    _LOGS.mkdir(exist_ok=True)
    _PENDING_FILE.write_text(json.dumps([trades, context], default=str))
    subprocess.Popen(
        [sys.executable, "-m", "app.prompt"],
        cwd=str(Path(__file__).resolve().parent.parent),
        start_new_session=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )


# ── Allow running as a standalone module: python -m app.prompt ────────────
if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(message)s")
    _run_prompts_inline()
