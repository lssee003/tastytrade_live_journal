"""Native macOS prompts for journaling new trades.

After each refresh, check for trades missing Strategy/Rationale and pop up
a compact form. Uses tkinter (ships with Python) for the form and osascript
for the initial notification. Falls back gracefully if tkinter is unavailable.
"""

import json
import logging
import os
import subprocess
import time
from pathlib import Path

import openpyxl

from app.settings import LIVE_JOURNAL_FILE

log = logging.getLogger("journal")

# Small cache to avoid re-prompting trades the user already skipped
_PROMPTED_CACHE = Path(__file__).resolve().parent.parent / "logs" / "prompted.json"

# Trades queued for the detached subprocess to show, written right before spawn
_PENDING_FILE = Path(__file__).resolve().parent.parent / "logs" / "pending_prompts.json"


def _load_prompted() -> set:
    if _PROMPTED_CACHE.exists():
        try:
            return set(json.loads(_PROMPTED_CACHE.read_text()))
        except Exception:
            pass
    return set()


def _save_prompted(keys: set):
    _PROMPTED_CACHE.parent.mkdir(exist_ok=True)
    _PROMPTED_CACHE.write_text(json.dumps(list(keys)))


def _trade_key(row) -> str:
    """Unique key for a trade row: date|ticker|option."""
    return f"{row[0]}|{row[1]}|{row[4]}"


def _find_new_trades() -> list[dict]:
    """Find Trade_Log rows missing Strategy AND Rationale."""
    if not LIVE_JOURNAL_FILE.exists():
        return []

    wb = openpyxl.load_workbook(str(LIVE_JOURNAL_FILE), data_only=True)
    if "Trade_Log" not in wb.sheetnames:
        wb.close()
        return []

    ws = wb["Trade_Log"]
    prompted = _load_prompted()
    new_trades = []

    for excel_row, row in enumerate(ws.iter_rows(min_row=2, max_col=21, values_only=True), start=2):
        row = list(row)
        while len(row) < 21:
            row.append(None)

        strategy = row[9]    # J = Strategy
        rationale = row[10]  # K = Rationale
        key = _trade_key(row)

        if not strategy and not rationale and key not in prompted:
            date_val = row[0]
            if hasattr(date_val, 'strftime'):
                date_val = date_val.strftime("%Y-%m-%d")

            new_trades.append({
                "excel_row": excel_row,
                "key": key,
                "date": str(date_val or ""),
                "ticker": str(row[1] or ""),
                "entry": row[2],
                "qty": row[3],
                "option": str(row[4] or "Equity"),
                "is_open": row[13] is None,
                "existing_sl": row[7],
            })

    wb.close()
    return new_trades


def _notify(title: str, message: str):
    """Show a macOS notification banner."""
    script = f'''
    display notification "{message}" with title "{title}" sound name "Submarine"
    '''
    try:
        subprocess.run(["osascript", "-e", script], capture_output=True, timeout=5)
    except Exception:
        pass


def _show_form(trade: dict) -> dict | None:
    """Show a tkinter form for a single trade. Returns field dict or None if skipped."""
    try:
        import tkinter as tk
        from tkinter import ttk
    except ImportError:
        log.warning("tkinter not available — skipping prompt")
        return None

    result = {}
    cancelled = [False]

    root = tk.Tk()
    root.title("Trade Journal")
    root.configure(bg="#1B1B1E")
    root.resizable(False, False)

    # Center on screen
    w, h = 480, 520
    x = (root.winfo_screenwidth() - w) // 2
    y = (root.winfo_screenheight() - h) // 2
    root.geometry(f"{w}x{h}+{x}+{y}")
    root.attributes("-topmost", True)

    # Style
    bg = "#1B1B1E"
    bg2 = "#2D2D30"
    bg3 = "#3C3C3F"
    fg = "#D4D4D4"
    fg_bright = "#FFFFFF"
    blue = "#569CD6"
    green = "#4EC9B0"
    font_main = ("Consolas", 13)
    font_small = ("Consolas", 11)
    font_label = ("Consolas", 10)

    # Trade info header
    header = tk.Frame(root, bg=bg3, padx=16, pady=10)
    header.pack(fill="x")

    ticker_text = trade["ticker"]
    if trade["option"] != "Equity":
        ticker_text += f"  ({trade['option']})"

    tk.Label(header, text=ticker_text, font=("Consolas", 18, "bold"),
             fg=fg_bright, bg=bg3).pack(anchor="w")

    entry_price = f"${trade['entry']:.2f}" if trade['entry'] else "--"
    info_text = f"{trade['date']}  |  Entry: {entry_price}  |  Qty: {trade['qty']}"
    tk.Label(header, text=info_text, font=font_small,
             fg=fg, bg=bg3).pack(anchor="w", pady=(2, 0))

    status = "OPEN" if trade["is_open"] else "CLOSED"
    tk.Label(header, text=status, font=("Consolas", 10, "bold"),
             fg=green if trade["is_open"] else fg, bg=bg3).pack(anchor="w", pady=(2, 0))

    # Form body
    body = tk.Frame(root, bg=bg, padx=16, pady=12)
    body.pack(fill="both", expand=True)

    def add_field(parent, label_text, default="", is_text=False):
        tk.Label(parent, text=label_text, font=font_label,
                 fg=blue, bg=bg, anchor="w").pack(fill="x", pady=(8, 2))
        if is_text:
            widget = tk.Text(parent, height=3, font=font_small,
                             bg=bg2, fg=fg_bright, insertbackground=fg_bright,
                             relief="flat", padx=8, pady=6,
                             selectbackground=blue, highlightthickness=1,
                             highlightcolor=blue, highlightbackground=bg3)
            widget.pack(fill="x")
            if default:
                widget.insert("1.0", str(default))
            return widget
        else:
            var = tk.StringVar(value=str(default) if default else "")
            entry = tk.Entry(parent, textvariable=var, font=font_small,
                             bg=bg2, fg=fg_bright, insertbackground=fg_bright,
                             relief="flat", selectbackground=blue,
                             highlightthickness=1, highlightcolor=blue,
                             highlightbackground=bg3)
            entry.pack(fill="x", ipady=4)
            return var, entry

    # Strategy: combobox with predefined list
    from app.sheets.trade_log import STRATEGY_LIST
    tk.Label(body, text="STRATEGY", font=font_label,
             fg=blue, bg=bg, anchor="w").pack(fill="x", pady=(8, 2))
    style = ttk.Style()
    style.theme_use("clam")
    style.configure("Dark.TCombobox",
                    fieldbackground=bg2, background=bg2,
                    foreground=fg_bright, selectbackground=blue,
                    arrowcolor=fg, bordercolor=bg3, lightcolor=bg2,
                    darkcolor=bg2)
    strategy_var = tk.StringVar()
    strategy_combo = ttk.Combobox(body, textvariable=strategy_var,
                                  values=STRATEGY_LIST, font=font_small,
                                  style="Dark.TCombobox", state="normal")
    strategy_combo.pack(fill="x", ipady=4)
    strategy_entry = strategy_combo
    rationale_widget = add_field(body, "RATIONALE", is_text=True)

    # SL only for open positions
    sl_var = None
    if trade["is_open"]:
        sl_default = trade["existing_sl"] if trade["existing_sl"] else ""
        sl_var, _ = add_field(body, "STOP LOSS", default=sl_default)

    notes_var, _ = add_field(body, "NOTES (optional)")

    # Buttons
    btn_frame = tk.Frame(root, bg=bg, padx=16, pady=10)
    btn_frame.pack(fill="x")

    def on_save():
        result["strategy"] = strategy_var.get().strip()
        result["rationale"] = rationale_widget.get("1.0", "end-1c").strip()
        if sl_var:
            sl_text = sl_var.get().strip()
            if sl_text:
                try:
                    result["sl"] = float(sl_text)
                except ValueError:
                    pass
        result["notes"] = notes_var.get().strip()
        root.destroy()

    def on_skip():
        cancelled[0] = True
        root.destroy()

    tk.Button(btn_frame, text="Skip", font=font_small, fg=fg, bg=bg3,
              relief="flat", padx=16, pady=6, cursor="hand2",
              activebackground="#4a4a4d", activeforeground=fg,
              command=on_skip).pack(side="left")

    tk.Button(btn_frame, text="Save Entry", font=("Consolas", 11, "bold"),
              fg="#1B1B1E", bg=blue, relief="flat", padx=20, pady=6,
              cursor="hand2", activebackground="#6DAFE6",
              command=on_save).pack(side="right")

    # Enter = save, Escape = skip
    root.bind("<Escape>", lambda e: on_skip())
    root.bind("<Command-Return>", lambda e: on_save())

    # Focus first field
    root.after(100, lambda: strategy_entry.focus_set())

    root.mainloop()

    if cancelled[0]:
        return None
    return result if result else None


def _write_manual_data(excel_row: int, data: dict):
    """Write manual fields back to the Trade_Log sheet."""
    from app.platform import save_excel_workbook, close_excel_workbook, reopen_in_excel

    save_excel_workbook(LIVE_JOURNAL_FILE)
    close_excel_workbook(LIVE_JOURNAL_FILE)
    time.sleep(2)

    wb = openpyxl.load_workbook(str(LIVE_JOURNAL_FILE))
    ws = wb["Trade_Log"]

    from app.sheets.trade_log import _to_pills

    field_map = {
        "sl": 8,           # H
        "strategy": 10,    # J
        "rationale": 11,   # K
        "notes": 13,       # M
    }

    for field, col in field_map.items():
        val = data.get(field)
        if val:
            if field == "rationale":
                val = _to_pills(str(val))
            ws.cell(row=excel_row, column=col, value=val)

    tmp_path = LIVE_JOURNAL_FILE.with_suffix(".tmp")
    try:
        wb.save(str(tmp_path))
        os.replace(tmp_path, LIVE_JOURNAL_FILE)
        log.info("Saved journal entry for row %d", excel_row)
    except PermissionError:
        log.error("File locked — could not save")
        tmp_path.unlink(missing_ok=True)

    wb.close()
    reopen_in_excel(LIVE_JOURNAL_FILE)


def _run_prompts_inline():
    """Show forms for each queued trade (blocks until user finishes).

    Called in the detached subprocess, NOT in the refresh script. Reads the
    trade list written by prompt_new_trades() rather than re-scanning the
    workbook, since those trades were already marked as prompted at spawn
    time (so a later refresh won't queue them again while this window sits
    open/unattended).
    """
    if not _PENDING_FILE.exists():
        return
    try:
        trades = json.loads(_PENDING_FILE.read_text())
    except Exception:
        return
    _PENDING_FILE.unlink(missing_ok=True)

    for trade in trades:
        data = _show_form(trade)
        if data:
            _write_manual_data(trade["excel_row"], data)
            log.info("Journaled %s @ $%.2f", trade["ticker"], trade["entry"] or 0)
        else:
            log.info("Skipped %s", trade["ticker"])


def prompt_new_trades():
    """Main entry point — called from the refresh script.

    Checks for new trades, sends a macOS notification, then spawns the
    interactive form as a DETACHED subprocess so the refresh script can
    exit immediately. The popup stays on screen until you get to it.

    Trades are marked as "prompted" immediately, before the subprocess is
    spawned — not after the user finishes the form. Otherwise, every 15-min
    refresh while you're away from your computer would see the same
    unjournaled trades as "new" again and spawn another stacked popup.
    """
    trades = _find_new_trades()
    if not trades:
        log.info("No new trades need journaling")
        return

    log.info("%d trade(s) need journaling — spawning prompt", len(trades))
    _notify("Trade Journal", f"{len(trades)} new trade(s) need journaling")

    prompted = _load_prompted()
    prompted.update(trade["key"] for trade in trades)
    _save_prompted(prompted)
    _PENDING_FILE.write_text(json.dumps(trades))

    # Spawn a detached process that shows the forms
    # This lets the refresh script exit immediately
    import sys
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
