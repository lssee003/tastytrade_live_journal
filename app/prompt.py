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
from datetime import date as dt_date, timedelta
from pathlib import Path

from app import gamify, store
from app.settings import DATA_DIR, LOG_DIR, ROOT

log = logging.getLogger("journal")

_SNOOZE_FILE = DATA_DIR / "snoozes.json"   # {trade_key: "YYYY-MM-DD" it's hidden until}
_PID_FILE = LOG_DIR / "prompt.pid"         # present while a window is open

# Fixed chip order in the journaling window; custom typed tags are appended after.
_DEFAULT_TAGS = ["ABOVE ALL MA", "ABOVE MAJOR MA", "VOL SURGE", "INSIDE DAY", "VCP",
                 "MA WICK", "HOT THEME", "HIGH RS", "TML", "GAP UP", "EARNINGS",
                 "GAP FILL", "S→R FLIP", "R→S FLIP", "RED→GREEN", "GREEN→RED"]
_MAX_CUSTOM_TAGS = 6


# ─── Snoozes & window lock ───────────────────────────────────────────────────

def _load_snoozes() -> dict[str, str]:
    try:
        return json.loads(_SNOOZE_FILE.read_text())
    except Exception:
        return {}


def _snooze(keys: list[str]):
    if not keys:
        return
    today = dt_date.today().isoformat()
    snoozed = {k: until for k, until in _load_snoozes().items() if until > today}
    until = (dt_date.today() + timedelta(days=1)).isoformat()
    snoozed.update({k: until for k in keys})
    DATA_DIR.mkdir(exist_ok=True)
    _SNOOZE_FILE.write_text(json.dumps(snoozed, indent=1))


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


# ─── The queue ───────────────────────────────────────────────────────────────

def _find_unjournaled(ignore_snooze: bool = False) -> tuple[list[dict], dict]:
    """Cards for trades missing a Strategy or Rationale, plus context for the form.

    Trades come from the last refresh's snapshot, entries from the journal store.
    """
    snap = store.load_snapshot()
    if snap is None:
        return [], {}
    entries = store.load_entries()
    today = dt_date.today().isoformat()
    snoozed = {} if ignore_snooze else _load_snoozes()

    cards, seen = [], set()
    for t in snap.trades:
        e = entries.get(t.key, {})
        # Partial closes of one entry share a key, and so share one card
        if t.key in seen or (e.get("strategy") and e.get("rationale")):
            continue
        seen.add(t.key)
        if snoozed.get(t.key, "") > today:
            continue
        cards.append({
            "key": t.key,
            "date": t.entry_date.strftime("%d %b %Y"),
            "ticker": t.ticker,
            "entry": t.entry_price or 0.0,
            "qty": t.qty or 0,
            "option": t.option,
            "is_open": t.is_open,
            "pnl": None if t.settlement else t.pnl,
            "sl": e["init_sl"] if e.get("init_sl") is not None else e.get("sl"),
            "strategy": e.get("strategy"),
            "rationale": e.get("rationale"),
            "stars": e.get("stars"),
            "notes": e.get("notes"),
            "aar": e.get("aar"),
        })

    tag_counts: dict[str, int] = {}
    for e in entries.values():
        for tag in (e.get("rationale") or "").split(","):
            if tag.strip():
                tag_counts[tag.strip().upper()] = tag_counts.get(tag.strip().upper(), 0) + 1
    custom = sorted((t for t in tag_counts if t not in _DEFAULT_TAGS), key=lambda t: -tag_counts[t])
    tags = _DEFAULT_TAGS + custom[:_MAX_CUSTOM_TAGS]
    return cards, {"nlv": snap.account.get("current_nlv"), "tags": tags}


# ─── Saving ──────────────────────────────────────────────────────────────────

def _save_cards(cards: list[tuple[str, dict]]):
    """Store saved cards, then rebuild the workbook from the last snapshot so
    they show up in Excel straight away."""
    if not cards:
        return
    with store.locked():
        entries = store.load_entries()
        store.apply_cards(entries, cards)
        store.save_entries(entries)
    log.info("Saved %d journal entr%s", len(cards), "y" if len(cards) == 1 else "ies")

    from app.excel import create_live_journal
    snap = store.load_snapshot()
    if snap:
        create_live_journal(snap)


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
    for key, data in saved:
        log.info("Journaled %s", key)
    _save_cards(saved)


def _run_queue():
    """Entry point of the detached window process (python -m app.prompt)."""
    trades, context = _find_unjournaled()
    if trades:
        _journal_with_pid(trades, context)


def _journal_with_pid(trades: list[dict], context: dict):
    """Run the window, advertising its PID so others can find and focus it."""
    LOG_DIR.mkdir(exist_ok=True)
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
        if store.load_snapshot() is None:
            log.info("No trades yet — run `python main.py` to fetch them first")
        else:
            log.info("Journal is complete — nothing to fill in")
        return
    log.info("%d trade(s) in the journaling backlog", len(trades))
    _journal_with_pid(trades, context)


_NOTIFIER_APP = Path.home() / "Applications" / "Trade Journal.app"  # sh assets/build_notifier.sh
_NOTIFY_FILE = LOG_DIR / "notify.txt"                              # read (then deleted) by the app


def _notify(title: str, subtitle: str, message: str, sound: str = "Glass"):
    """Show a macOS notification banner.

    Goes through the Trade Journal notifier app so the banner carries its icon;
    falls back to plain osascript (Script Editor icon) if the app isn't built.
    """
    try:
        if _NOTIFIER_APP.exists():
            LOG_DIR.mkdir(exist_ok=True)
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
    subprocess.Popen(
        [sys.executable, "-m", "app.prompt"],
        cwd=str(ROOT),
        start_new_session=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )


# ── Allow running as a standalone module: python -m app.prompt ────────────
if __name__ == "__main__":
    from app.settings import setup_logging
    setup_logging()
    _run_queue()
