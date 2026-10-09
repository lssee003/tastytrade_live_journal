"""Trade_Log sheet builder."""

from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.datavalidation import DataValidation

from app.theme import COLOR_GREEN, COLOR_RED, apply_dark_theme, add_pnl_conditional_formatting, cf_fill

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

# Trade_Log columns persisted across rebuilds, in read_manual_columns() order:
# SL H, Strategy J, Rationale K, Star L, Notes M, AAR Q, Init SL V
MANUAL_COLS = (8, 10, 11, 12, 13, 17, 22)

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


def build_trade_log_sheet(wb, journal_data: list[list], manual_data: dict | None = None, stop_orders: dict | None = None) -> int:
    """Build the Trade_Log sheet. Returns last data row number (n)."""
    ws = wb.active
    ws.title = "Trade_Log"

    # Insert "Max Loss" column (I) between SL and Strategy
    original_headers = journal_data[0]
    headers = original_headers[:8] + ["Max Loss"] + original_headers[8:]
    extended = headers + ["Real P&L", "Cum P&L", "Win/Loss", "% Return",
                          "Init SL", "1R $", "R Multiple"]
    for c, h in enumerate(extended, 1):
        ws.cell(row=1, column=c, value=h)

    data_rows = journal_data[1:]
    n = 1 + len(data_rows)
    for i, row_data in enumerate(data_rows):
        r = i + 2

        # Columns A-H (1-8) from row_data[0:8]
        for c in range(8):
            ws.cell(row=r, column=c + 1, value=row_data[c])

        # Column I (9): Max Loss formula
        ws.cell(row=r, column=9,
                value=f'=IF(H{r}="","",(H{r}-C{r})*D{r}*IF(E{r}<>"",100,1))')

        # Columns J-Q (10-17) from row_data[8:16]
        for c in range(8, 16):
            ws.cell(row=r, column=c + 2, value=row_data[c])

        # Restore user-entered manual columns (SL H, Strategy J, Rationale K,
        # Star L, Notes M, AAR Q, Init SL V)
        is_open = row_data[12] is None  # no closing date
        if manual_data:
            key = (row_data[0], row_data[1], row_data[4])  # Date, Ticker, Option
            saved = manual_data.get(key)
            if saved:
                for col, val in zip(MANUAL_COLS, saved):
                    if col == 8 and not is_open:
                        continue  # never restore SL for closed positions
                    if val is not None:
                        ws.cell(row=r, column=col, value=val)

        # Rationale: format as pills
        rationale_cell = ws.cell(row=r, column=11)
        if rationale_cell.value:
            rationale_cell.value = _to_pills(str(rationale_cell.value))

        # Auto-fill SL (col H) from live stop orders for open positions
        if is_open and stop_orders:
            ticker = row_data[1]
            stop_price = stop_orders.get(ticker)
            if stop_price is not None:
                ws.cell(row=r, column=8, value=stop_price)

        # V: Init SL — the first stop ever seen for this trade. Frozen once set,
        # so trailing the live stop later doesn't shrink 1R after the fact.
        init_sl = ws.cell(row=r, column=22)
        if init_sl.value is None and is_open and ws.cell(row=r, column=8).value is not None:
            init_sl.value = ws.cell(row=r, column=8).value

        # R: Realized P&L (100x multiplier for options)
        ws.cell(row=r, column=18, value=f'=IF(O{r}="",0,(O{r}-C{r})*D{r}*IF(E{r}<>"",100,1))')
        # S: Cumulative P&L (sum all closed P&L up to and including this row's date)
        ws.cell(row=r, column=19, value=f"=SUMPRODUCT((A$2:A${n}<=A{r})*R$2:R${n})")
        # T: Win/Loss — exercised/assigned option legs get a settlement label
        # instead of Win/Loss (the premium isn't an independent win or loss).
        settlement = row_data[16] if len(row_data) > 16 else None
        if settlement:
            ws.cell(row=r, column=20, value=settlement.capitalize())
        else:
            ws.cell(row=r, column=20,
                    value=f'=IF(O{r}="","Open",IF(R{r}>0,"Win",IF(R{r}<0,"Loss","Break Even")))')
        # U: % Return
        ws.cell(row=r, column=21, value=f'=IF(O{r}="","",R{r}/ABS(C{r}*D{r}*IF(E{r}<>"",100,1)))')
        ws.cell(row=r, column=21).number_format = "0.00%"
        # W: 1R $ — initial risk; blank when the stop sits on the wrong side of entry
        if settlement:
            ws.cell(row=r, column=23, value="")
        else:
            ws.cell(row=r, column=23,
                    value=f'=IF(V{r}="","",IF((C{r}-V{r})*D{r}>0,(C{r}-V{r})*D{r}*IF(E{r}<>"",100,1),""))')
        # X: R Multiple — realized P&L in units of initial risk
        ws.cell(row=r, column=24, value=f'=IF(OR(O{r}="",W{r}=""),"",R{r}/W{r})')
        ws.cell(row=r, column=24).number_format = R_FORMAT

    for r in range(2, n + 1):
        for col in (3, 8, 9, 15, 16, 18, 19, 22, 23):
            ws.cell(row=r, column=col).number_format = "#,##0.00"
        ws.cell(row=r, column=1).number_format = "DD-MM-YYYY"
        ws.cell(row=r, column=7).number_format = "DD-MM-YYYY"
        ws.cell(row=r, column=14).number_format = "DD-MM-YYYY"

    col_widths = {
        "A": 11, "B": 8, "C": 10, "D": 7, "E": 14, "F": 6, "G": 12,
        "H": 9, "I": 12, "J": 18, "K": 50, "L": 5, "M": 28, "N": 14, "O": 10,
        "P": 14, "Q": 24, "R": 11, "S": 11, "T": 12, "U": 10,
        "V": 10, "W": 11, "X": 12,
    }
    apply_dark_theme(ws, num_cols=24, data_end=n, col_widths=col_widths)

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
        for col_letter in ("I", "P", "R", "S"):
            add_pnl_conditional_formatting(ws, col_letter, 2, n)

    # Grey/mute the Win/Loss cell for exercised or assigned option legs
    if n >= 2:
        for label in ("Exercised", "Assigned"):
            ws.conditional_formatting.add(
                f"T2:T{n}",
                FormulaRule(
                    formula=[f'$T2="{label}"'],
                    fill=cf_fill("242427"),
                    font=Font(name="Consolas", size=11, color="6E6E6E", italic=True),
                ),
            )

    if n >= 2:
        add_pnl_conditional_formatting(ws, "X", 2, n)
        # Big winners (2R+) get a highlighted pill; stop-overruns (worse than -1.2R) get flagged
        ws.conditional_formatting.add(
            f"X2:X{n}",
            FormulaRule(formula=['AND(ISNUMBER($X2),$X2>=2)'],
                        fill=cf_fill("0F3D33"),
                        font=Font(name="Consolas", size=11, color=COLOR_GREEN, bold=True)),
        )
        ws.conditional_formatting.add(
            f"X2:X{n}",
            FormulaRule(formula=['AND(ISNUMBER($X2),$X2<-1.2)'],
                        fill=cf_fill("4A1414"),
                        font=Font(name="Consolas", size=11, color=COLOR_RED, bold=True)),
        )
        # Init SL on the wrong side of entry (no valid 1R) → amber
        ws.conditional_formatting.add(
            f"V2:V{n}",
            FormulaRule(formula=['AND($V2<>"",$W2="",$T2<>"Exercised",$T2<>"Assigned")'],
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
