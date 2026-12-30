"""tkinter journaling window — one card per trade, with live XP, grade and R.

Plain tk widgets are used throughout (macOS ignores bg colours on tk.Button,
so buttons are clickable Labels). All visuals follow the Bloomberg-dark theme.
"""

import logging
import signal
import threading
import tkinter as tk
import tkinter.font as tkfont

from app.journaling import gamify
from app.journaling.meter_fx import QualityMeter
from app.workbook.sheets.trade_log import STRATEGIES
from app.workbook.theme import (
    BG_ALT, BG_HEADER, BG_PRIMARY, COLOR_BLUE, COLOR_GOLD, COLOR_GREEN,
    COLOR_ORANGE, COLOR_PURPLE, COLOR_RED, TEXT_HEADER, TEXT_MUTED, TEXT_PRIMARY,
)

log = logging.getLogger("journal")

BG, BG2, BG3 = f"#{BG_PRIMARY}", f"#{BG_ALT}", f"#{BG_HEADER}"
FG, FG_HI, FG_MUTED = f"#{TEXT_PRIMARY}", f"#{TEXT_HEADER}", f"#{TEXT_MUTED}"
BLUE, GREEN, RED = f"#{COLOR_BLUE}", f"#{COLOR_GREEN}", f"#{COLOR_RED}"
GOLD, ORANGE, PURPLE = f"#{COLOR_GOLD}", f"#{COLOR_ORANGE}", f"#{COLOR_PURPLE}"

_GRADE_COLORS = {"S": GOLD, "A": GREEN, "B": BLUE, "C": ORANGE, "D": RED}
_WIDTH = 600


def _mono() -> str:
    families = set(tkfont.families())
    return next((f for f in ("SF Mono", "Menlo", "Consolas") if f in families), "Courier")


class _Clickable(tk.Label):
    """A Label that behaves like a button / toggle chip, with hover colours."""

    def __init__(self, parent, text, command, bg, fg, hover_bg=None, **kw):
        super().__init__(parent, text=text, bg=bg, fg=fg, cursor="hand2", **kw)
        self.command = command
        self.base = (bg, fg)
        self.hover_bg = hover_bg
        self.bind("<Button-1>", lambda e: self.command())
        self.bind("<Enter>", lambda e: self.hover_bg and self.configure(bg=self.hover_bg))
        self.bind("<Leave>", lambda e: self.configure(bg=self.base[0]))

    def set_colors(self, bg, fg, hover_bg=None):
        self.base = (bg, fg)
        self.hover_bg = hover_bg
        self.configure(bg=bg, fg=fg)


class JournalWindow:
    """Walks through `trades`, collecting entries. Each is handed to
    on_save(key, data) as soon as Save is clicked; .skipped ([key]) and
    .summary are left after run()."""

    def __init__(self, trades: list[dict], context: dict, on_save):
        self.trades = trades
        self.on_save = on_save
        self.nlv = context.get("nlv")
        self.tags = context.get("tags", [])
        self.skipped: list[str] = []
        self.cards: list[dict] = []
        self.summary = None
        self.index = 0

        self.stats = gamify.load_stats()
        self.session_xp = 0

        self.root = tk.Tk()
        self.root.title("Trade Journal")
        self.root.configure(bg=BG)
        self.root.resizable(False, True)
        self.root.minsize(_WIDTH, 420)
        self.root.attributes("-topmost", True)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.bind("<Command-Return>", lambda e: self._save())
        self.root.bind("<Escape>", lambda e: self._skip())
        self.root.bind_all("<MouseWheel>", self._on_wheel)
        self.root.bind_all("<FocusIn>", self._reveal)
        self.canvas = None  # the current card's scroll area

        f = _mono()
        self.f_huge = (f, 28, "bold")
        self.f_big = (f, 18, "bold")
        self.f_mid = (f, 13, "bold")
        self.f_body = (f, 12)
        self.f_small = (f, 10)
        self.f_tiny = (f, 9, "bold")

        self.top = tk.Frame(self.root, bg=BG3)
        self.top.pack(fill="x")
        self.body = tk.Frame(self.root, bg=BG)
        self.body.pack(fill="both", expand=True)
        self._build_top_bar()

    # ── lifecycle ──

    def run(self):
        self._show_card()
        x = (self.root.winfo_screenwidth() - _WIDTH) // 2
        self.root.geometry(f"+{x}+40")
        # Clicking the notification banner sends SIGUSR1 (see prompt._focus_window).
        # Python only runs signal handlers between bytecodes, so keep a tick going.
        signal.signal(signal.SIGUSR1, lambda *_: self.root.after(0, self._bring_to_front))
        self._tick()
        self.root.mainloop()

    def _tick(self):
        self.root.after(250, self._tick)

    def _bring_to_front(self):
        self.root.deiconify()
        self.root.lift()
        self.root.attributes("-topmost", True)
        self.root.focus_force()

    def _on_close(self):
        # Closing mid-session snoozes whatever is left, same as skipping
        if self.summary is None:
            self.skipped.extend(t["key"] for t in self.trades[self.index:])
            self._finish(show=False)
        self._close()

    def _close(self):
        """Hide the window before destroying it, so it vanishes at once."""
        self.root.attributes("-topmost", False)
        self.root.withdraw()
        self.root.update()
        self.root.destroy()

    # ── top bar: level, XP bar, streak ──

    def _build_top_bar(self):
        inner = tk.Frame(self.top, bg=BG3, padx=18, pady=10)
        inner.pack(fill="x")
        self.lvl_label = tk.Label(inner, font=self.f_mid, bg=BG3, fg=GOLD)
        self.lvl_label.pack(side="left")
        streak = gamify.streak(self.stats)
        tk.Label(inner, text=f"▲ {streak}-TRADE STREAK" if streak else "START A STREAK",
                 font=self.f_tiny, bg=BG3, fg=ORANGE if streak else FG_MUTED).pack(side="right")
        self.xp_canvas = tk.Canvas(self.top, height=6, bg=BG2, highlightthickness=0)
        self.xp_canvas.pack(fill="x")
        self.xp_text = tk.Label(inner, font=self.f_small, bg=BG3, fg=FG)
        self.xp_text.pack(side="left", padx=(14, 0))
        self._refresh_top_bar()

    def _refresh_top_bar(self):
        xp = self.stats["xp"] + self.session_xp
        lvl = gamify.level_for(xp)
        self.lvl_label.configure(text=f"LV {lvl['level']} · {lvl['title'].upper()}")
        nxt = f"{xp:,} / {lvl['next']:,} XP" if lvl["next"] else f"{xp:,} XP · MAX"
        self.xp_text.configure(text=nxt)
        self.root.update_idletasks()
        w = self.xp_canvas.winfo_width() or _WIDTH
        self.xp_canvas.delete("all")
        self.xp_canvas.create_rectangle(0, 0, int(w * lvl["progress"]), 6, fill=GOLD, width=0)

    # ── trade card ──

    def _show_card(self):
        for child in self.body.winfo_children():
            child.destroy()
        t = self.trades[self.index]
        self.t = t
        self.mult = 100 if t["option"] else 1
        self.is_closed = not t["is_open"]
        self.is_loss = self.is_closed and (t["pnl"] or 0) < 0

        self._stepper()
        self._card_header()
        if self.is_loss:
            self._banner("HONEST LOSS  ·  2× XP",
                         "The trades you'd rather forget teach the most. Journal it fully.",
                         "#3A2A10", GOLD)

        self._footer()  # packed before the form so it always keeps its space
        form = self._scroll_area()
        self.xp_chips: dict[str, tk.Label] = {}
        self._strategy_section(form)
        self._stars_section(form)
        self._rationale_section(form)
        self._stop_section(form)
        self._notes_section(form)
        if self.is_closed:
            self._aar_section(form)
        self.busy = False
        self._fit_height()
        self.was_full = None  # None until the first draw, so an already-full card doesn't shine
        self._update_live()

    def _scroll_area(self) -> tk.Frame:
        """The form's frame, inside a canvas that scrolls when the window is too
        short for it, so every field stays reachable on any screen."""
        holder = tk.Frame(self.body, bg=BG)
        holder.pack(fill="both", expand=True, pady=(0, 16))
        canvas = tk.Canvas(holder, bg=BG, highlightthickness=0, yscrollincrement=12)
        canvas.pack(side="left", fill="both", expand=True)
        bar = tk.Scrollbar(holder, command=canvas.yview)
        form = tk.Frame(canvas, bg=BG, padx=18)
        item = canvas.create_window(0, 0, anchor="nw", window=form)

        def scrolled(lo, hi):
            bar.set(lo, hi)
            if float(lo) <= 0 and float(hi) >= 1:
                bar.pack_forget()
            elif not bar.winfo_manager():
                bar.pack(side="right", fill="y", before=canvas)

        canvas.configure(yscrollcommand=scrolled)
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(item, width=e.width))
        form.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        self.canvas, self.form = canvas, form
        return form

    def _on_wheel(self, event):
        if self.canvas and self.canvas.winfo_exists() and self.canvas.yview() != (0.0, 1.0):
            self.canvas.yview_scroll(-event.delta, "units")

    def _reveal(self, event):
        """Scroll a field reached with Tab into view."""
        w = event.widget
        if not (self.canvas and self.canvas.winfo_exists()
                and str(w).startswith(f"{self.form}.")):
            return
        top = w.winfo_rooty() - self.form.winfo_rooty()
        view, total = self.canvas.winfo_height(), self.form.winfo_height()
        seen = self.canvas.canvasy(0)
        if top < seen or top + w.winfo_height() > seen + view:
            self.canvas.yview_moveto(max(top - 40, 0) / total)

    def _fit_height(self):
        """Size the window to this card's content, up to what the screen can show."""
        self.root.update_idletasks()
        self.canvas.configure(height=self.form.winfo_reqheight())
        self.root.update_idletasks()
        h = min(max(self.root.winfo_reqheight(), 640), self.root.maxsize()[1])
        self.root.geometry(f"{_WIDTH}x{h}")

    def _stepper(self):
        bar = tk.Frame(self.body, bg=BG, padx=18, pady=8)
        bar.pack(fill="x")
        tk.Label(bar, text=f"TRADE {self.index + 1} OF {len(self.trades)}", font=self.f_tiny,
                 bg=BG, fg=FG_MUTED).pack(side="left")
        dots = tk.Frame(bar, bg=BG)
        dots.pack(side="right")
        for i in range(min(len(self.trades), 20)):
            color = GREEN if i < self.index else (BLUE if i == self.index else BG3)
            tk.Label(dots, text="●", font=self.f_small, bg=BG, fg=color).pack(side="left")

    def _card_header(self):
        t = self.t
        card = tk.Frame(self.body, bg=BG2, padx=18, pady=12,
                        highlightthickness=1, highlightbackground=BG3)
        card.pack(fill="x", padx=18)
        row = tk.Frame(card, bg=BG2)
        row.pack(fill="x")
        tk.Label(row, text=t["ticker"], font=self.f_huge, bg=BG2, fg=FG_HI).pack(side="left")
        side_long = (t["qty"] or 0) >= 0
        self._badge(row, "LONG" if side_long else "SHORT", GREEN if side_long else RED)
        self._badge(row, "OPEN" if t["is_open"] else "CLOSED", BLUE if t["is_open"] else FG_MUTED)
        if t["option"]:
            self._badge(row, t["option"].upper(), PURPLE)

        notional = abs(t["qty"] or 0) * (t["entry"] or 0) * self.mult
        info = f"{t['date']}  ·  {abs(t['qty'] or 0):,} @ ${t['entry'] or 0:,.2f}  ·  ${notional:,.0f} notional"
        tk.Label(card, text=info, font=self.f_small, bg=BG2, fg=FG).pack(anchor="w", pady=(4, 0))

        if self.is_closed and t["pnl"] is not None:
            res = tk.Frame(card, bg=BG2)
            res.pack(fill="x", pady=(8, 0))
            color = GREEN if t["pnl"] >= 0 else RED
            tk.Label(res, text=f"{'+' if t['pnl'] >= 0 else '-'}${abs(t['pnl']):,.2f}",
                     font=self.f_big, bg=BG2, fg=color).pack(side="left")
            self.r_label = tk.Label(res, text="", font=self.f_big, bg=BG2, fg=FG_MUTED)
            self.r_label.pack(side="right")
        else:
            self.r_label = None

    def _badge(self, parent, text, color):
        tk.Label(parent, text=f" {text} ", font=self.f_tiny, bg=BG2, fg=color,
                 highlightthickness=1, highlightbackground=color).pack(side="left", padx=(10, 0), pady=(8, 0))

    def _banner(self, title, text, bg, fg):
        b = tk.Frame(self.body, bg=bg, padx=14, pady=8)
        b.pack(fill="x", padx=18, pady=(8, 0))
        tk.Label(b, text=title, font=self.f_tiny, bg=bg, fg=fg).pack(anchor="w")
        tk.Label(b, text=text, font=self.f_small, bg=bg, fg=FG).pack(anchor="w")

    def _section(self, parent, title, field, hint=None):
        head = tk.Frame(parent, bg=BG)
        head.pack(fill="x", pady=(12, 4))
        tk.Label(head, text=title, font=self.f_tiny, bg=BG, fg=BLUE).pack(side="left")
        if hint:
            tk.Label(head, text=f"  {hint}", font=(self.f_small[0], 9), bg=BG, fg=FG_MUTED).pack(side="left")
        chip = tk.Label(head, font=self.f_tiny, bg=BG)
        chip.pack(side="right")
        self.xp_chips[field] = chip

    def _entry(self, parent, var, font=None):
        e = tk.Entry(parent, textvariable=var, font=font or self.f_body, bg=BG2, fg=FG_HI,
                     insertbackground=FG_HI, relief="flat", highlightthickness=1,
                     highlightcolor=BLUE, highlightbackground=BG3, selectbackground=BLUE)
        e.pack(fill="x", ipady=5)
        return e

    def _strategy_section(self, form):
        self._section(form, "SETUP", "strategy")
        self.strategy = tk.StringVar(value=self.t.get("strategy") or "")
        grid = tk.Frame(form, bg=BG)
        grid.pack(fill="x")
        self.strategy_chips = {}
        for i, (name, (bg, fg)) in enumerate(STRATEGIES.items()):
            chip = _Clickable(grid, name, lambda n=name: self._pick_strategy(n), bg=f"#{bg}",
                              fg=f"#{fg}", font=self.f_tiny, padx=6, pady=5)
            chip.grid(row=i // 4, column=i % 4, sticky="ew", padx=2, pady=2)
            self.strategy_chips[name] = chip
        for c in range(4):
            grid.columnconfigure(c, weight=1)
        self._paint_strategy()

    def _pick_strategy(self, name):
        self.strategy.set("" if self.strategy.get() == name else name)
        self._paint_strategy()
        self._update_live()

    def _paint_strategy(self):
        chosen = self.strategy.get()
        for name, chip in self.strategy_chips.items():
            bg, fg = STRATEGIES[name]
            if name == chosen:
                chip.set_colors(f"#{fg}", BG)
            elif chosen:
                chip.set_colors(BG2, FG_MUTED, f"#{bg}")
            else:
                chip.set_colors(BG2, f"#{fg}", f"#{bg}")

    def _stars_section(self, form):
        self._section(form, "CONVICTION", "stars", "how good was the setup?")
        self.stars = int(self.t.get("stars") or 0) if str(self.t.get("stars") or "").isdigit() else 0
        row = tk.Frame(form, bg=BG)
        row.pack(fill="x")
        self.star_labels = []
        for i in range(1, 6):
            lbl = _Clickable(row, "★", lambda i=i: self._set_stars(i), bg=BG, fg=BG3,
                             font=(self.f_big[0], 26))
            lbl.pack(side="left", padx=(0, 4))
            lbl.bind("<Enter>", lambda e, i=i: self._paint_stars(i))
            lbl.bind("<Leave>", lambda e: self._paint_stars(self.stars))
            self.star_labels.append(lbl)
        self.star_caption = tk.Label(row, font=self.f_small, bg=BG, fg=FG_MUTED)
        self.star_caption.pack(side="left", padx=10)
        self._paint_stars(self.stars)

    def _set_stars(self, n):
        self.stars = 0 if self.stars == n else n
        self._paint_stars(self.stars)
        self._update_live()

    def _paint_stars(self, n):
        for i, lbl in enumerate(self.star_labels, start=1):
            lbl.configure(fg=GOLD if i <= n else BG3)
        captions = ["", "B-grade, forced", "Meh", "Solid", "A setup", "A+ textbook"]
        self.star_caption.configure(text=captions[n])

    def _rationale_section(self, form):
        self._section(form, "WHY I TOOK IT", "rationale", "tap tags or type, comma-separated")
        self.rationale = tk.StringVar(value=self.t.get("rationale") or "")
        self._entry(form, self.rationale)
        grid = tk.Frame(form, bg=BG)
        grid.pack(fill="x", pady=(4, 0))
        self.tag_chips = {}
        for i, tag in enumerate(self.tags):
            chip = _Clickable(grid, tag, lambda t=tag: self._toggle_tag(t), bg=BG2, fg=FG_MUTED,
                              hover_bg=BG3, font=(self.f_small[0], 9), padx=6, pady=3)
            chip.grid(row=i // 4, column=i % 4, sticky="ew", padx=2, pady=2)
            self.tag_chips[tag] = chip
        for c in range(4):
            grid.columnconfigure(c, weight=1)
        self.rationale.trace_add("write", lambda *a: (self._paint_tags(), self._update_live()))
        self._paint_tags()

    def _current_tags(self) -> list[str]:
        return [p.strip() for p in self.rationale.get().split(",") if p.strip()]

    def _toggle_tag(self, tag):
        tags = self._current_tags()
        upper = [t.upper() for t in tags]
        if tag in upper:
            tags.pop(upper.index(tag))
        else:
            tags.append(tag)
        self.rationale.set(", ".join(tags))

    def _paint_tags(self):
        active = {t.upper() for t in self._current_tags()}
        for tag, chip in self.tag_chips.items():
            if tag in active:
                chip.set_colors("#0A3333", GREEN)
            else:
                chip.set_colors(BG2, FG_MUTED, BG3)

    def _stop_section(self, form):
        title = "STOP LOSS" if self.t["is_open"] else "INITIAL STOP"
        hint = "defines 1R" if self.t["is_open"] else "where was your stop? → R multiple"
        self._section(form, title, "sl", hint)
        sl = self.t.get("sl")
        self.sl = tk.StringVar(value=f"{sl:g}" if isinstance(sl, (int, float)) else "")
        row = tk.Frame(form, bg=BG)
        row.pack(fill="x")
        e = tk.Entry(row, textvariable=self.sl, font=self.f_mid, width=12, bg=BG2, fg=FG_HI,
                     insertbackground=FG_HI, relief="flat", highlightthickness=1,
                     highlightcolor=BLUE, highlightbackground=BG3)
        e.pack(side="left", ipady=5)
        # A closed trade's stop order is gone, so only open trades can detect.
        if self.t["is_open"]:
            self.detect_btn = _Clickable(row, "⟳ DETECT", self._detect_stop, bg=BG2, fg=BLUE,
                                         hover_bg=BG3, font=self.f_tiny, padx=8, pady=6)
            self.detect_btn.pack(side="left", padx=(6, 0))
        self.risk_label = tk.Label(row, font=self.f_small, bg=BG, fg=FG, anchor="w", justify="left")
        self.risk_label.pack(side="left", padx=12)
        self.sl.trace_add("write", lambda *a: self._update_live())

    def _notes_section(self, form):
        self._section(form, "NOTES", "notes", "optional · execution, emotions, market context")
        self.notes = tk.StringVar(value=self.t.get("notes") or "")
        self._entry(form, self.notes)
        self.notes.trace_add("write", lambda *a: self._update_live())

    def _aar_section(self, form):
        self._section(form, "AFTER-ACTION REVIEW", "aar", "what would you repeat? what would you change?")
        self.aar = tk.Text(form, height=3, font=self.f_body, bg=BG2, fg=FG_HI, insertbackground=FG_HI,
                           relief="flat", padx=8, pady=6, wrap="word", highlightthickness=1,
                           highlightcolor=BLUE, highlightbackground=BG3)
        self.aar.pack(fill="x")
        if self.t.get("aar"):
            self.aar.insert("1.0", self.t["aar"])
        self.aar.bind("<KeyRelease>", lambda e: self._update_live())

    def _footer(self):
        foot = tk.Frame(self.body, bg=BG3, padx=18, pady=12)
        foot.pack(fill="x", side="bottom")
        self.meter = QualityMeter(foot, bg=BG3, track=BG2, muted=FG_MUTED, gold=GOLD,
                                  fonts=(self.f_tiny, self.f_mid, self.f_big))
        self.meter.pack(fill="x", pady=(0, 4))

        buttons = tk.Frame(foot, bg=BG3)
        buttons.pack(fill="x")
        _Clickable(buttons, "Skip · ask tomorrow", self._skip, bg=BG3, fg=FG_MUTED, hover_bg=BG2,
                   font=self.f_small, padx=10, pady=8).pack(side="left")
        last = self.index == len(self.trades) - 1
        self.save_btn = _Clickable(buttons, f"{'Save & Finish' if last else 'Save & Next'}  ⌘↵",
                                   self._save, bg=BLUE, fg=BG, hover_bg="#6DAFE6",
                                   font=self.f_mid, padx=20, pady=8)
        self.save_btn.pack(side="right")

    # ── live scoring ──

    def _sl_value(self):
        try:
            return float(self.sl.get().strip().lstrip("$"))
        except ValueError:
            return None

    def _risk(self):
        """1R in dollars, or None if no stop / stop on the wrong side."""
        sl = self._sl_value()
        if sl is None:
            return None
        risk = (self.t["entry"] - sl) * (self.t["qty"] or 0) * self.mult
        return risk if risk > 0 else None

    def _filled(self) -> set[str]:
        filled = set()
        if self.strategy.get():
            filled.add("strategy")
        if self.rationale.get().strip():
            filled.add("rationale")
        if self.stars:
            filled.add("stars")
        if self._risk() is not None:
            filled.add("sl")
        if self.notes.get().strip():
            filled.add("notes")
        if self.is_closed and self.aar.get("1.0", "end-1c").strip():
            filled.add("aar")
        return filled

    def _update_live(self):
        filled = self._filled()
        score = gamify.score_entry(filled, self.is_closed, self.is_loss)
        mult = gamify.LOSS_MULTIPLIER if self.is_loss else 1

        for field, chip in self.xp_chips.items():
            xp = gamify.FIELD_XP[field] * mult
            if field in filled:
                chip.configure(text=f"✓ +{xp}", fg=GREEN)
            else:
                chip.configure(text=f"+{xp}", fg=FG_MUTED)

        grade = score["grade"]
        bonus = "  FULL CARD" if score["full"] else ""
        self.meter.set_labels(f"+{score['xp']} XP{bonus}", grade, _GRADE_COLORS[grade])
        fields = gamify.applicable_fields(self.is_closed)
        done = sum(f in filled for f in fields)
        self.meter.set(done, len(fields), _GRADE_COLORS[grade],
                       complete=score["full"] and self.was_full is False)
        self.was_full = score["full"]

        self._update_risk_text()

    def _update_risk_text(self):
        sl, risk = self._sl_value(), self._risk()
        if sl is None:
            self.risk_label.configure(text="no stop = undefined risk", fg=RED if self.t["is_open"] else FG_MUTED)
            if self.r_label:
                self.r_label.configure(text="?R", fg=FG_MUTED)
            return
        if risk is None:
            self.risk_label.configure(text="stop is on the wrong side of entry", fg=ORANGE)
            if self.r_label:
                self.r_label.configure(text="?R", fg=FG_MUTED)
            return
        pct = f"  ·  {risk / self.nlv:.2%} of NLV" if self.nlv else ""
        dist = abs(self.t["entry"] - sl) / self.t["entry"] if self.t["entry"] else 0
        self.risk_label.configure(text=f"1R = ${risk:,.2f}{pct}\n{dist:.1%} from entry", fg=FG)
        if self.r_label and self.t["pnl"] is not None:
            r = self.t["pnl"] / risk
            self.r_label.configure(text=f"{r:+.2f}R", fg=GREEN if r >= 0 else RED)

    def _detect_stop(self):
        """Fetch the live stop for this ticker off the UI thread, then fill it in."""
        if self.detect_btn.cget("text") != "⟳ DETECT":
            return  # lookup already running
        self.detect_btn.configure(text="⟳ …", fg=FG_MUTED)
        trade = self.t

        def work():
            from app.journaling.prompt import detect_stop
            price = detect_stop(trade["ticker"])
            self.root.after(0, done, price)

        def done(price):
            if self.t is not trade:
                return  # user moved to another card meanwhile
            self.detect_btn.configure(text="⟳ DETECT", fg=BLUE)
            if price is None:
                self.risk_label.configure(text=f"no live stop order for {trade['ticker']}", fg=ORANGE)
                self.root.after(2500, self._update_risk_text)
            else:
                self.sl.set(f"{price:g}")

        threading.Thread(target=work, daemon=True).start()

    # ── actions ──

    def _save(self):
        if self.summary is not None or self.busy:
            return
        filled = self._filled()
        if not filled:
            self._flash("Fill at least one field — or Skip", RED)
            return
        score = gamify.score_entry(filled, self.is_closed, self.is_loss)
        data = {
            "is_open": self.t["is_open"],
            "strategy": self.strategy.get() or None,
            "rationale": ", ".join(self._current_tags()) or None,
            "stars": self.stars or None,
            "sl": self._sl_value() if "sl" in filled else None,
            "notes": self.notes.get().strip() or None,
            "aar": self.aar.get("1.0", "end-1c").strip() if self.is_closed else None,
        }
        try:
            self.on_save(self.t["key"], data)
        except Exception:
            log.exception("Could not save %s", self.t["key"])
            self._flash("NOT SAVED — try again", RED)   # the card stays as typed
            return
        self.cards.append({"xp": score["xp"], "full": score["full"], "is_loss": self.is_loss,
                           "has_sl": "sl" in filled, "has_aar": "aar" in filled})
        self.session_xp += score["xp"]
        self.busy = True
        self._refresh_top_bar()
        self._flash(f"+{score['xp']} XP" + ("  ·  FULL CARD" if score["full"] else ""), GOLD,
                    then=self._advance)

    def _skip(self):
        if self.summary is not None or self.busy:
            return
        self.skipped.append(self.t["key"])
        self._advance()

    def _advance(self):
        self.index += 1
        if self.index < len(self.trades):
            self._show_card()
        else:
            self._finish(show=True)

    def _flash(self, text, color, then=None):
        """Float a toast up over the card, then run `then`."""
        lbl = tk.Label(self.root, text=text, font=self.f_big, bg=BG, fg=color, padx=16, pady=6,
                       highlightthickness=1, highlightbackground=color)
        steps = 14

        def frame(i):
            lbl.place(relx=0.5, rely=0.42 - i * 0.008, anchor="center")
            if i < steps:
                self.root.after(30, frame, i + 1)
            else:
                self.root.after(250, lambda: (lbl.destroy(), then and then()))

        frame(0)

    # ── session summary ──

    def _finish(self, show: bool):
        self.summary = gamify.record_session(self.cards, len(self.skipped))
        if show:
            self._show_summary()

    def _show_summary(self):
        s = self.summary
        for child in self.body.winfo_children():
            child.destroy()
        self._refresh_top_bar()
        box = tk.Frame(self.body, bg=BG, padx=30, pady=30)
        box.pack(fill="both", expand=True)

        tk.Label(box, text="SESSION COMPLETE", font=self.f_mid, bg=BG, fg=FG_MUTED).pack(pady=(10, 0))
        tk.Label(box, text=f"+{s['gained']} XP", font=(self.f_huge[0], 44, "bold"), bg=BG,
                 fg=GOLD).pack(pady=(6, 0))
        lvl = s["level"]
        if s["leveled_up"]:
            self._summary_line(box, f"LEVEL UP  →  LV {lvl['level']} · {lvl['title'].upper()}", GREEN, big=True)
        else:
            left = f"{lvl['next'] - s['xp']:,} XP to LV {lvl['level'] + 1}" if lvl["next"] else "Max level"
            self._summary_line(box, f"LV {lvl['level']} · {lvl['title'].upper()}  ·  {left}", FG)

        saved = len(self.cards)
        self._summary_line(box, f"{saved} trade{'s' if saved != 1 else ''} journaled", FG)
        if s["skipped"]:
            self._summary_line(box, f"{s['skipped']} skipped — back tomorrow. Streak reset to 0.", ORANGE)
        elif s["streak"]:
            self._summary_line(box, f"▲ {s['streak']} TRADES JOURNALED IN A ROW", ORANGE, big=True)

        for title, desc in s["new_badges"]:
            badge = tk.Frame(box, bg="#2A2140", padx=14, pady=8, highlightthickness=1,
                             highlightbackground=PURPLE)
            badge.pack(fill="x", pady=(12, 0))
            tk.Label(badge, text=f"◆ BADGE UNLOCKED  ·  {title.upper()}", font=self.f_tiny,
                     bg="#2A2140", fg=PURPLE).pack(anchor="w")
            tk.Label(badge, text=desc, font=self.f_small, bg="#2A2140", fg=FG).pack(anchor="w")

        tk.Label(box, text="The journal only works if it holds every trade.\nNo resets. Just reps.",
                 font=self.f_small, bg=BG, fg=FG_MUTED, justify="center").pack(pady=(24, 0))
        _Clickable(box, "Done", self._close, bg=BLUE, fg=BG, hover_bg="#6DAFE6",
                   font=self.f_mid, padx=30, pady=8).pack(pady=(20, 0))
        self.root.bind("<Return>", lambda e: self._close())

    def _summary_line(self, parent, text, color, big=False):
        tk.Label(parent, text=text, font=self.f_mid if big else self.f_body, bg=BG,
                 fg=color).pack(pady=(10, 0))
