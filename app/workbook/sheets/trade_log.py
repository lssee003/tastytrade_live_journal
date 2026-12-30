"""Trade_Log sheet: one row per Trade, with the journal entry's fields alongside."""

from datetime import datetime

from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.datavalidation import DataValidation

from app.core.models import Trade, trade_key
from app.workbook.theme import COLOR_GREEN, COLOR_RED, apply_dark_theme, add_pnl_conditional_formatting, cf_fill

# Cycling accent colors for tag runs (Bloomberg-friendly palette)
_TAG_COLORS = ["4EC9B0", "569CD6", "C586C0", "CE9178", "DCDCAA", "9CDCFE"]
_SEP_COLOR = "505050"

# Strategy pill definitions: bg (dark fill), fg (bright text)
STRATEGIES = {
    "BREAKOUT"              :   ("1A3A5C", "4FC3F7"),
    "10MA"                  :   ("3A1A5C", "CE93D8"),
    "20MA"                  :   ("3A2800", "FFB74D"),
    "50MA"                  :   ("3A2800", "FFB74D"),
    "U&R"                   :   ("0A3333", "4EC9B0"),
    "EP"                    :   ("1A3A1A", "A5D6A7"),
    "DELAYED EP"            :   ("3A1515", "EF9A9A"),
    "PARA SHORT"            :   ("003A18", "69F0AE"),
    "PARA LONG"             :   ("3A0000", "EF5350"),
    "OVERSOLD BOUNCE"       :   ("162A3A", "9CDCFE"),
    "WEDGE POP"             :   ("2A1A3A", "C586C0"),
    "OPTIONS"               :   ("1A2A0A", "DCDCAA"),
    "EQUITY LONG"           :   ("003A22", "4EC9B0"),
    "EQUITY SHORT"          :   ("3A0011", "F48FB1"),
}
STRATEGY_LIST = list(STRATEGIES.keys())

HEADERS = [
    "Date", "Ticker", "Entry", "Qty", "Option", "DTE", "Expiry", "SL", "Max Loss",
    "Strategy", "Rationale", "\u2b50", "Notes", "Closing Date", "Closing", "Closing P&L",
    "AAR", "Real P&L", "Win/Loss", "% Return", "Init SL", "1R $", "R Multiple",
    "Exit R", "Trade R",
]
# Journal entry field → column it's written to (1-based). Readers find these
# by header instead, so a workbook from an older layout still reads correctly.
ENTRY_COLS = {"sl": 8, "strategy": 10, "rationale": 11, "stars": 12,
              "notes": 13, "aar": 17, "init_sl": 21}

R_FORMAT = '+0.00"R";-0.00"R";0.00"R"'


def _to_pills(text: str) -> "CellRichText | str":
    """Format comma-separated rationale as colored rich-text tags separated by ·"""
    parts = [p.strip() for p in text.split(',') if p.strip()]
    if len(parts) <= 1:
        return text
    blocks = []
    for i, part in enumerate(parts):
        if i > 0:
            blocks.append(TextBlock(InlineFont(color=_SEP_COLOR), "  ·  "))
        color = _TAG_COLORS[i % len(_TAG_COLORS)]
        blocks.append(TextBlock(InlineFont(rFont="Consolas", color=color), part))
    return CellRichText(*blocks)


def _from_pills(val) -> str | None:
    """Inverse of _to_pills: rich text (or its plain "a  ·  b" form) → "a, b"."""
    if val is None:
        return None
    text = "".join(b.text if hasattr(b, "text") else str(b) for b in val) \
        if isinstance(val, CellRichText) else str(val)
    if "·" in text:
        return ", ".join(p.strip() for p in text.split("·") if p.strip())
    return text


def read_entries(ws) -> dict[str, dict]:
    """Journal fields per trade key as they currently stand in a Trade_Log sheet."""
    cols = {cell.value: i for i, cell in enumerate(ws[1])}
    wanted = {f: HEADERS[c - 1] for f, c in ENTRY_COLS.items()}
    if not all(h in cols for h in ("Date", "Ticker", "Option", *wanted.values())):
        return {}
    out = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        date, ticker = row[cols["Date"]], row[cols["Ticker"]]
        if ticker is None or not isinstance(date, datetime):
            continue
        cells = {}
        for f, header in wanted.items():
            val = row[cols[header]] if cols[header] < len(row) else None
            if f == "rationale":
                val = _from_pills(val)
            elif val is not None and not isinstance(val, (str, int, float)):
                val = str(val)
            cells[f] = val
        out[trade_key(date, ticker, row[cols["Option"]])] = cells
    return out


def build_trade_log_sheet(wb, trades: list[Trade], entries: dict[str, dict]) -> int:
    """Build the Trade_Log sheet. Returns last data row number (n).

    entries: journal entries by trade key, live stops already applied
    (store.apply_live_stops).
    """
    ws = wb.active
    ws.title = "Trade_Log"
    for c, h in enumerate(HEADERS, 1):
        ws.cell(row=1, column=c, value=h)

    n = 1 + len(trades)
    for r, t in enumerate(trades, 2):
        for c, val in enumerate((t.entry_date, t.ticker, t.entry_price, t.qty,
                                 t.option, t.dte, t.expiry), 1):
            ws.cell(row=r, column=c, value=val)
        ws.cell(row=r, column=14, value=t.close_date)
        ws.cell(row=r, column=15, value=t.close_price)
        ws.cell(row=r, column=16, value=t.pnl)

        entry = entries.get(t.key, {})
        for field, col in ENTRY_COLS.items():
            if field == "sl" and not t.is_open:
                continue  # a closed trade's stop lives on as Init SL
            val = entry.get(field)
            if val is not None:
                ws.cell(row=r, column=col, value=_to_pills(str(val)) if field == "rationale" else val)

        # I: Max Loss
        ws.cell(row=r, column=9,
                value=f'=IF(H{r}="","",(H{r}-C{r})*D{r}*IF(E{r}<>"",100,1))')
        # R: Realized P&L (100x multiplier for options)
        ws.cell(row=r, column=18, value=f'=IF(O{r}="",0,(O{r}-C{r})*D{r}*IF(E{r}<>"",100,1))')
        # S: Win/Loss — exercised/assigned option legs get a settlement label
        # instead of Win/Loss (the premium isn't an independent win or loss).
        if t.settlement:
            ws.cell(row=r, column=19, value=t.settlement.capitalize())
        else:
            ws.cell(row=r, column=19,
                    value=f'=IF(O{r}="","Open",IF(R{r}>0,"Win",IF(R{r}<0,"Loss","Break Even")))')
        # T: % Return
        ws.cell(row=r, column=20, value=f'=IF(O{r}="","",R{r}/ABS(C{r}*D{r}*IF(E{r}<>"",100,1)))')
        ws.cell(row=r, column=20).number_format = "0.00%"
        # V: 1R $ — initial risk of the whole entry (partial closes share one entry,
        # so every row carries the combined 1R); blank when the stop sits on the wrong side
        if t.settlement:
            ws.cell(row=r, column=22, value="")
        else:
            same = (f'($A$2:$A${n}=A{r})*($B$2:$B${n}=B{r})*($E$2:$E${n}=E{r})'
                    f'*($C$2:$C${n}-U{r})*$D$2:$D${n}')
            ws.cell(row=r, column=22,
                    value=f'=IF(U{r}="","",IF((C{r}-U{r})*D{r}>0,'
                          f'SUMPRODUCT({same})*IF(E{r}<>"",100,1),""))')
        # W: R Multiple — realized P&L in units of initial risk
        ws.cell(row=r, column=23, value=f'=IF(OR(O{r}="",V{r}=""),"",R{r}/V{r})')
        # X: Exit R — how far this exit sat from entry, in per-share risk units
        # (what the move was worth, regardless of how much size was sold there)
        ws.cell(row=r, column=24, value=f'=IF(OR(O{r}="",V{r}=""),"",(O{r}-C{r})/(C{r}-U{r}))')
        # Y: Trade R — the whole entry's R (sum of its rows' W), on the entry's first
        # row only and only once every share is closed; the Dashboard's R stats read
        # this so a trade scaled out in pieces counts once
        grp = f'($A$2:$A${n}=A{r})*($B$2:$B${n}=B{r})*($E$2:$E${n}=E{r})'
        first = f'($A$2:$A{r}=A{r})*($B$2:$B{r}=B{r})*($E$2:$E{r}=E{r})'
        ws.cell(row=r, column=25,
                value=f'=IF(OR(V{r}="",SUMPRODUCT({first})>1,'
                      f'SUMPRODUCT({grp}*($O$2:$O${n}=""))>0),"",'
                      f'SUMPRODUCT({grp},$W$2:$W${n}))')
        for col in (23, 24, 25):
            ws.cell(row=r, column=col).number_format = R_FORMAT

    for r in range(2, n + 1):
        for col in (3, 8, 9, 15, 16, 18, 21, 22):
            ws.cell(row=r, column=col).number_format = "#,##0.00"
        ws.cell(row=r, column=1).number_format = "DD-MM-YYYY"
        ws.cell(row=r, column=7).number_format = "DD-MM-YYYY"
        ws.cell(row=r, column=14).number_format = "DD-MM-YYYY"

    col_widths = {
        "A": 11, "B": 8, "C": 10, "D": 7, "E": 14, "F": 6, "G": 12,
        "H": 9, "I": 12, "J": 18, "K": 50, "L": 5, "M": 28, "N": 14, "O": 10,
        "P": 14, "Q": 24, "R": 11, "S": 12, "T": 10,
        "U": 10, "V": 11, "W": 12, "X": 10, "Y": 11,
    }
    apply_dark_theme(ws, num_cols=25, data_end=n, col_widths=col_widths)
    # W (per-piece R) only feeds Trade R and Total R; Exit R / Trade R are what's read
    ws.column_dimensions["W"].hidden = True

    # Strategy column (J): dropdown + pill conditional formatting
    if n >= 2:
        dv = DataValidation(
            type="list",
            formula1='"' + ",".join(STRATEGY_LIST) + '"',
            allow_blank=True,
            showErrorMessage=False,
        )
        ws.add_data_validation(dv)
        dv.add(f"J2:J{n}")

        for strategy, (bg_hex, fg_hex) in STRATEGIES.items():
            ws.conditional_formatting.add(
                f"J2:J{n}",
                FormulaRule(
                    formula=[f'$J2="{strategy}"'],
                    fill=cf_fill(bg_hex),
                    font=Font(name="Consolas", size=11, color=fg_hex, bold=True),
                ),
            )

    # Left-align Date (A) and Rationale (K) — overrides apply_dark_theme's center alignment
    for r in range(2, n + 1):
        ws.cell(row=r, column=1).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=r, column=11).alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
        ws.cell(row=r, column=13).alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
        ws.cell(row=r, column=17).alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)

    if n >= 2:
        for col_letter in ("I", "P", "R"):
            add_pnl_conditional_formatting(ws, col_letter, 2, n)

    # Grey/mute the Win/Loss cell for exercised or assigned option legs
    if n >= 2:
        for label in ("Exercised", "Assigned"):
            ws.conditional_formatting.add(
                f"S2:S{n}",
                FormulaRule(
                    formula=[f'$S2="{label}"'],
                    fill=cf_fill("242427"),
                    font=Font(name="Consolas", size=11, color="6E6E6E", italic=True),
                ),
            )

    if n >= 2:
        add_pnl_conditional_formatting(ws, "X", 2, n)
        for col in ("W", "Y"):
            add_pnl_conditional_formatting(ws, col, 2, n)
            # Big winners (2R+) get a highlighted pill; stop-overruns (worse than -1.2R) get flagged
            ws.conditional_formatting.add(
                f"{col}2:{col}{n}",
                FormulaRule(formula=[f'AND(ISNUMBER(${col}2),${col}2>=2)'],
                            fill=cf_fill("0F3D33"),
                            font=Font(name="Consolas", size=11, color=COLOR_GREEN, bold=True)),
            )
            ws.conditional_formatting.add(
                f"{col}2:{col}{n}",
                FormulaRule(formula=[f'AND(ISNUMBER(${col}2),${col}2<-1.2)'],
                            fill=cf_fill("4A1414"),
                            font=Font(name="Consolas", size=11, color=COLOR_RED, bold=True)),
            )
        # Init SL on the wrong side of entry (no valid 1R) → amber
        ws.conditional_formatting.add(
            f"U2:U{n}",
            FormulaRule(formula=['AND($U2<>"",$V2="",$S2<>"Exercised",$S2<>"Assigned")'],
                        fill=cf_fill("5C4400"),
                        font=Font(name="Consolas", size=11, color="FFFFFF", bold=True)),
        )

    # Red warning on empty SL cells for open positions (no closing date in N)
    if n >= 2:
        ws.conditional_formatting.add(
            f"H2:H{n}",
            FormulaRule(
                formula=['AND($H2="",$N2="")'],
                fill=cf_fill("8B0000"),
                font=Font(name="Consolas", size=11, color="FFFFFF", bold=True),
            ),
        )

    return n
