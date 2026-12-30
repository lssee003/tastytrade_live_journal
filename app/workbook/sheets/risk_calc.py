"""Risk_Calc sheet — position sizing, R table, 3-stop orders and portfolio heat,
with the 3-stop playbook infographic alongside. Laid out to fit one 1920×760pt
Excel window at 100% zoom:

  B:C  ① trade setup        ② position size
  E:F  ③ order ticket       ④ risk / reward     ⑤ portfolio heat
  H:K  ⑥ R table            ⑦ 3-stop orders
  M→   infographic (860×560pt)

Gold cells are the only unlocked cells (the sheet is protected without a
password), so Tab jumps straight between inputs. Input values are carried
across rebuilds by label (see INPUT_LABELS), so the layout can move freely.
"""

from pathlib import Path

from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.drawing.image import Image
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

from app.workbook.theme import (
    BG_HEADER, BORDER_COLOR, COLOR_BLUE, COLOR_GOLD, COLOR_GREEN, COLOR_ORANGE,
    COLOR_PURPLE, COLOR_RED, FILL_ALT, FILL_HEADER, FILL_PRIMARY,
    TEXT_HEADER, TEXT_MUTED, TEXT_PRIMARY, THIN_BORDER, cf_fill, fit_to_page,
)

_INFOGRAPHIC = Path(__file__).resolve().parents[3] / "assets" / "three_stop_playbook.png"

# (row, label, hint, number format, default) — values live in column C
_INPUTS = [
    (7, "Risk per Trade", "% of NLV", "0.00%", 0.01),
    (8, "Ticker", "optional", "@", None),
    (9, "Entry Price", None, "$#,##0.00", None),
    (10, "Stop Loss", None, "$#,##0.00", None),
    (11, "Target Price", "optional", "$#,##0.00", None),
    (12, "Multiplier", "1 or 100", "0", 1),
]
INPUT_LABELS = [label for _, label, *_ in _INPUTS]
_CLEAR_RANGE = "C8:C11"   # ticker, entry, stop, target — risk % and multiplier stay

# Cell addresses every formula is built from
NLV, RISK, TICKER, ENTRY, STOP, TARGET, MULT = "C6", "C7", "C8", "C9", "C10", "C11", "C12"
DIRECTION, RPS, DIST, BUDGET, SHARES, POS_VALUE, POS_PCT = "C15", "C16", "C17", "C18", "C19", "C20", "C21"
RISK_USD, RISK_PCT, RR, PROFIT = "F12", "F13", "F14", "F15"
OPEN_POS, NO_STOP, OPEN_RISK, HEAT = "F18", "F19", "F20", "F21"

_FONT = "Consolas"
_FILL_INPUT = PatternFill("solid", fgColor="2B2A1E")
_MONEY = "$#,##0.00"
_PCT = "0.00%"
_SHARES = "#,##0"
_SIGNED_MONEY = "+$#,##0.00;-$#,##0.00"

# 1 width unit = 6pt at 100% zoom → A..L ≈ 906pt, leaving ~1000pt for the infographic
_COL_WIDTHS = {"A": 2, "B": 26, "C": 14, "D": 2, "E": 26, "F": 14, "G": 2,
               "H": 24, "I": 13, "J": 14, "K": 12, "L": 2}
_ROW_HEIGHT = 26
_LAST_ROW = 23
_FILL_ROWS, _FILL_COLS = 40, 30
_IMG_PX = (1147, 747)      # openpyxl px = 0.75pt → 860×560pt on screen

# R table: (R multiple, note shown after the number)
_R_ROWS = [
    (-0.5, "half-way"), (-1, "planned stop"), (-1.25, "slippage"), (-1.5, "gap through"),
    (-1.75, ""), (-2, "blown stop"), (1, ""), (2, ""), (3, ""),
]


# ─── Cell helpers ────────────────────────────────────────────────────────────

def _font(color=TEXT_PRIMARY, size=12, bold=False, italic=False):
    return Font(name=_FONT, size=size, color=color, bold=bold, italic=italic)


def _merge(ws, row, c1, c2, value=None, row2=None):
    ws.merge_cells(start_row=row, start_column=c1, end_row=row2 or row, end_column=c2)
    return ws.cell(row=row, column=c1, value=value)


def _section(ws, row, c1, c2, title, accent):
    cell = _merge(ws, row, c1, c2, title)
    cell.font = _font(accent, 11, bold=True)
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(c1, c2 + 1):
        ws.cell(row=row, column=c).fill = FILL_HEADER
        ws.cell(row=row, column=c).border = Border(bottom=Side("medium", accent))


def _label(ws, row, col, text, hint=None, idx=0):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = _font(TEXT_PRIMARY, 11)
    cell.fill = FILL_PRIMARY if idx % 2 == 0 else FILL_ALT
    cell.border = THIN_BORDER
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    if hint:
        cell.value = CellRichText(
            TextBlock(InlineFont(rFont=_FONT, sz=11, color=TEXT_PRIMARY), text),
            TextBlock(InlineFont(rFont=_FONT, sz=9, color=TEXT_MUTED, i=True), f"  {hint}"),
        )
    return cell


def _value(ws, row, col, value, fmt=_MONEY, color=TEXT_HEADER, idx=0, bold=False):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = _font(color, 12, bold=bold)
    cell.fill = FILL_PRIMARY if idx % 2 == 0 else FILL_ALT
    cell.border = THIN_BORDER
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    return cell


def _input(ws, row, col, value, fmt):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = _font(COLOR_GOLD, 13, bold=True)
    cell.fill = _FILL_INPUT
    cell.border = Border(left=Side("thick", COLOR_GOLD), right=Side("thin", BORDER_COLOR),
                         top=Side("thin", BORDER_COLOR), bottom=Side("thin", BORDER_COLOR))
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center", indent=1)
    cell.protection = Protection(locked=False)
    return cell


def _table_header(ws, row, cols, headers):
    for c in range(cols[0], cols[-1] + 1):
        ws.cell(row=row, column=c).fill = PatternFill("solid", fgColor=BG_HEADER)
    for c, h in zip(cols, headers):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font = _font(TEXT_MUTED, 10, bold=True)
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="left" if c == cols[0] else "right",
                                   vertical="center", indent=1)


def _table_row(ws, row, cols, values, idx):
    """values: [(value, fmt, color, bold)] aligned to cols; spacer cells get the row fill."""
    fill = FILL_PRIMARY if idx % 2 == 0 else FILL_ALT
    for c in range(cols[0], cols[-1] + 1):
        ws.cell(row=row, column=c).fill = fill
    for c, (val, fmt, color, bold) in zip(cols, values):
        cell = ws.cell(row=row, column=c, value=val)
        cell.font = _font(color, 11, bold=bold)
        cell.border = THIN_BORDER
        cell.number_format = fmt
        cell.alignment = Alignment(horizontal="left" if c == cols[0] else "right",
                                   vertical="center", indent=1)


# ─── Blocks ──────────────────────────────────────────────────────────────────

def _write_title(ws):
    cell = _merge(ws, 2, 2, 7, "RISK CALCULATOR")
    cell.font = _font(TEXT_HEADER, 20, bold=True)
    cell.alignment = Alignment(horizontal="left", vertical="center")

    # No macros in .xlsx, so the button jumps to (selects) the trade inputs; Delete clears them
    clear = _merge(ws, 2, 10, 11, "⌫  CLEAR TRADE")
    clear.hyperlink = Hyperlink(ref="J2", location=f"'Risk_Calc'!{_CLEAR_RANGE}",
                                tooltip="Selects ticker, entry, stop and target — then press Delete")
    clear.font = _font(COLOR_RED, 11, bold=True)
    clear.alignment = Alignment(horizontal="center", vertical="center")
    edge = Side("thin", COLOR_RED)
    for c in (10, 11):
        ws.cell(row=2, column=c).fill = PatternFill("solid", fgColor="3A1414")
        ws.cell(row=2, column=c).border = Border(top=edge, bottom=edge,
                                                 left=edge if c == 10 else None,
                                                 right=edge if c == 11 else None)

    cell = _merge(ws, 3, 2, 11,
                  "Size by risk, not by conviction  ·  gold cells are inputs (Tab jumps between them)  ·  "
                  "CLEAR TRADE, then press Delete")
    cell.font = _font(COLOR_BLUE, 10, italic=True)
    cell.alignment = Alignment(horizontal="left", vertical="center")


def _write_inputs(ws, nlv, inputs):
    _section(ws, 5, 2, 3, "① TRADE SETUP", COLOR_GOLD)
    _label(ws, 6, 2, "Account Size", "live NLV", idx=0)
    _value(ws, 6, 3, nlv, idx=0, bold=True)
    for i, (row, label, hint, fmt, default) in enumerate(_INPUTS, start=1):
        _label(ws, row, 2, label, hint, idx=i)
        _input(ws, row, 3, inputs.get(label, default), fmt)

    dv_risk = DataValidation(type="list", formula1='"0.25%,0.5%,0.75%,1%,1.5%,2%"',
                             showErrorMessage=False)   # dropdown, but any value is allowed
    dv_price = DataValidation(type="decimal", operator="greaterThan", formula1="0",
                              allow_blank=True, showErrorMessage=True, error="Prices must be > 0.")
    dv_mult = DataValidation(type="list", formula1='"1,100"', allow_blank=False)
    for dv, ref in ((dv_risk, RISK), (dv_price, f"{ENTRY}:{TARGET}"), (dv_mult, MULT)):
        ws.add_data_validation(dv)
        dv.add(ref)


def _write_sizing(ws):
    _section(ws, 14, 2, 3, "② POSITION SIZE", COLOR_BLUE)
    rows = [
        ("Direction", f'=IF(OR({ENTRY}="",{STOP}=""),"—",IF({STOP}<{ENTRY},"LONG",'
                      f'IF({STOP}>{ENTRY},"SHORT","INVALID")))', "@"),
        ("Risk / Share", f'=IF(OR({ENTRY}="",{STOP}=""),"",ABS({ENTRY}-{STOP}))', _MONEY),
        ("Stop Distance", f'=IF({RPS}="","",{RPS}/{ENTRY})', _PCT),
        ("Risk Budget", f"={NLV}*{RISK}", _MONEY),
        ("Shares", f'=IF(OR({RPS}="",{RPS}=0),"",ROUNDDOWN({BUDGET}/({RPS}*{MULT}),0))', _SHARES),
        ("Position Value", f'=IF(ISNUMBER({SHARES}),{SHARES}*{ENTRY}*{MULT},"")', _MONEY),
        ("% of Account", f'=IF(ISNUMBER({POS_VALUE}),{POS_VALUE}/{NLV},"")', _PCT),
    ]
    for i, (text, formula, fmt) in enumerate(rows):
        _label(ws, 15 + i, 2, text, idx=i)
        _value(ws, 15 + i, 3, formula, fmt, idx=i, bold=text == "Shares")

    for word, color in (("LONG", COLOR_GREEN), ("SHORT", COLOR_RED), ("INVALID", COLOR_ORANGE)):
        ws.conditional_formatting.add(DIRECTION, FormulaRule(formula=[f'{DIRECTION}="{word}"'],
                                                             font=_font(color, 12, True)))
    # Above 100% of NLV means the position needs margin
    ws.conditional_formatting.add(POS_PCT, CellIsRule(operator="greaterThan", formula=["1"],
                                                      font=_font(COLOR_RED, 12, True)))


def _write_order_ticket(ws):
    _section(ws, 5, 5, 6, "③ ORDER TICKET", COLOR_GREEN)
    lbl = _merge(ws, 6, 5, 6, "SHARES TO BUY")
    lbl.font = _font(TEXT_MUTED, 10, bold=True)
    lbl.alignment = Alignment(horizontal="center", vertical="bottom")

    big = _merge(ws, 7, 5, 6, f'=IF(ISNUMBER({SHARES}),{SHARES},"—")', row2=8)
    big.font = _font(COLOR_GREEN, 34, bold=True)
    big.number_format = _SHARES
    big.alignment = Alignment(horizontal="center", vertical="center")

    ticket = _merge(ws, 9, 5, 6,
                    f'=IF(ISNUMBER({SHARES}),{DIRECTION}&" "&TEXT({SHARES},"#,##0")'
                    f'&IF({TICKER}<>""," "&UPPER({TICKER}),"")'
                    f'&" @ "&TEXT({ENTRY},"0.00")&"  STOP "&TEXT({STOP},"0.00"),'
                    f'"Enter entry + stop to size the trade")')
    ticket.font = _font(COLOR_GOLD, 11, bold=True)
    ticket.alignment = Alignment(horizontal="center", vertical="center")

    edge = Side("thin", COLOR_GREEN)
    for r in range(6, 10):
        for c in (5, 6):
            cell = ws.cell(row=r, column=c)
            cell.fill = PatternFill("solid", fgColor="16261F")
            cell.border = Border(left=edge if c == 5 else None, right=edge if c == 6 else None,
                                 bottom=edge if r == 9 else None)


def _write_reward(ws):
    _section(ws, 11, 5, 6, "④ RISK / REWARD", COLOR_PURPLE)
    rows = [
        ("Actual $ at Risk", f'=IF(ISNUMBER({SHARES}),{SHARES}*{RPS}*{MULT},"")', _MONEY),
        ("Actual Risk %", f'=IF(ISNUMBER({RISK_USD}),{RISK_USD}/{NLV},"")', _PCT),
        ("Target R:R", f'=IF(OR({TARGET}="",{RPS}="",{RPS}=0),"",({TARGET}-{ENTRY})/({ENTRY}-{STOP}))',
         '"1 : "0.00'),
        ("Profit at Target", f'=IF(AND(ISNUMBER({RR}),ISNUMBER({RISK_USD})),{RR}*{RISK_USD},"")', _MONEY),
    ]
    for i, (text, formula, fmt) in enumerate(rows):
        _label(ws, 12 + i, 5, text, idx=i)
        _value(ws, 12 + i, 6, formula, fmt, idx=i)
    # R:R below 2 is a weak trade; 3+ is what you're hunting
    ws.conditional_formatting.add(RR, CellIsRule(operator="lessThan", formula=["2"],
                                                 font=_font(COLOR_ORANGE, 12, True)))
    ws.conditional_formatting.add(RR, CellIsRule(operator="greaterThanOrEqual", formula=["3"],
                                                 font=_font(COLOR_GREEN, 12, True)))
    ws.conditional_formatting.add(PROFIT, CellIsRule(operator="greaterThan", formula=["0"],
                                                     font=_font(COLOR_GREEN, 12, True)))


def _write_heat(ws, n):
    """Open risk across the book if every stop is hit."""
    _section(ws, 17, 5, 6, "⑤ PORTFOLIO HEAT", COLOR_RED)
    tl = lambda col: f"Trade_Log!{col}$2:{col}${max(n, 2)}"
    rows = [
        ("Open Positions", f'=COUNTIFS({tl("B")},"<>",{tl("N")},"")', _SHARES),
        ("Without Stop", f'=COUNTIFS({tl("B")},"<>",{tl("N")},"",{tl("H")},"")', _SHARES),
        ("Open Risk", f'=MAX(0,-SUMIFS({tl("I")},{tl("N")},"",{tl("I")},"<0"))', _MONEY),
        ("Heat  % of NLV", f"=IF({NLV}=0,0,{OPEN_RISK}/{NLV})", _PCT),
        ("Heat Gauge", f'=REPT("█",MIN(10,ROUND({HEAT}*100,0)))&REPT("░",10-MIN(10,ROUND({HEAT}*100,0)))',
         "@"),
    ]
    for i, (text, formula, fmt) in enumerate(rows):
        _label(ws, 18 + i, 5, text, idx=i)
        _value(ws, 18 + i, 6, formula, fmt, idx=i, bold=text.startswith("Heat"))
    status = _merge(ws, 23, 5, 6,
                    f'=IF({NO_STOP}>0,"UNPROTECTED — "&{NO_STOP}&" without a stop",'
                    f'IF({HEAT}<=0.03,"COOL — room for new risk",'
                    f'IF({HEAT}<=0.06,"WARM — size down new entries","HOT — no new trades")))')
    status.font = _font(COLOR_GREEN, 11, bold=True)
    status.alignment = Alignment(horizontal="center", vertical="center")
    for c in (5, 6):
        ws.cell(row=23, column=c).fill = FILL_HEADER
        ws.cell(row=23, column=c).border = THIN_BORDER

    for ref in ("F22", "E23"):
        ws.conditional_formatting.add(ref, FormulaRule(
            formula=[f"OR(${NO_STOP[0]}${NO_STOP[1:]}>0,${HEAT[0]}${HEAT[1:]}>0.06)"],
            font=_font(COLOR_RED, 11, True)))
        ws.conditional_formatting.add(ref, FormulaRule(
            formula=[f"${HEAT[0]}${HEAT[1:]}>0.03"], font=_font(COLOR_ORANGE, 11, True)))
    ws.conditional_formatting.add(NO_STOP, CellIsRule(operator="greaterThan", formula=["0"],
                                                      font=_font(COLOR_RED, 12, True)))


def _write_r_table(ws):
    """R levels, downside first: price, P&L and % of account at each."""
    _section(ws, 5, 8, 11, "⑥ R TABLE  —  downside first", COLOR_RED)
    cols = [8, 9, 10, 11]
    _table_header(ws, 6, cols, ["R", "Price", "P&L", "% Acct"])
    for i, (r_mult, note) in enumerate(_R_ROWS):
        row = 7 + i
        color = COLOR_RED if r_mult < 0 else COLOR_GREEN
        suffix = f"  {note}" if note else ""
        _table_row(ws, row, cols, [
            (r_mult, f'+0.00"R{suffix}";-0.00"R{suffix}"', color, True),
            (f'=IF(OR({RPS}="",{RPS}=0),"",{ENTRY}+H{row}*({ENTRY}-{STOP}))', _MONEY, TEXT_HEADER, False),
            (f'=IF(ISNUMBER({RISK_USD}),H{row}*{RISK_USD},"")', _SIGNED_MONEY, color, False),
            (f'=IF(ISNUMBER(J{row}),J{row}/{NLV},"")', "+0.00%;-0.00%", color, False),
        ], i)

    # Planned stop (-1R) stands out; a thicker rule separates downside from upside
    stop_row = 7 + [r for r, _ in _R_ROWS].index(-1)
    for c in cols:
        ws.cell(row=stop_row, column=c).fill = PatternFill("solid", fgColor="3A1414")
    first_up = 7 + next(i for i, (r, _) in enumerate(_R_ROWS) if r > 0)
    for c in cols:
        ws.cell(row=first_up, column=c).border = Border(top=Side("medium", TEXT_MUTED),
                                                        bottom=Side("thin", BORDER_COLOR))
    # Target rung: the largest upside R at or below the target R:R
    last = 7 + len(_R_ROWS) - 1
    rr = f"${RR[0]}${RR[1:]}"
    ws.conditional_formatting.add(
        f"H{first_up}:K{last}",
        FormulaRule(formula=[f"AND(ISNUMBER({rr}),$H{first_up}<={rr},"
                             f"OR($H{first_up + 1}>{rr},ROW()={last}))"],
                    fill=cf_fill("3D2E66"), font=_font(COLOR_GOLD, 11, True)),
    )


def _write_three_stops(ws):
    """⅓ of the position at each of three stops: −⅓R, −⅔R and the planned stop."""
    top = 17
    _section(ws, top, 8, 11, "⑦ 3-STOP ORDERS  —  ⅓ size each", COLOR_ORANGE)
    cols = [8, 9, 10, 11]
    _table_header(ws, top + 1, cols, ["Tranche", "Stop", "Shares", "Loss if Hit"])
    third = f"ROUNDDOWN({SHARES}/3,0)"
    tranches = [
        ("STOP 1  −⅓R", f"{ENTRY}-({ENTRY}-{STOP})/3", third),
        ("STOP 2  −⅔R", f"{ENTRY}-2*({ENTRY}-{STOP})/3", third),
        ("STOP 3  −1R planned", STOP, f"{SHARES}-2*{third}"),
    ]
    for i, (name, price, shares) in enumerate(tranches):
        row = top + 2 + i
        _table_row(ws, row, cols, [
            (name, "@", COLOR_ORANGE if i == 0 else COLOR_RED, True),
            (f'=IF(OR({RPS}="",{RPS}=0),"",{price})', _MONEY, TEXT_HEADER, False),
            (f'=IF(ISNUMBER({SHARES}),{shares},"")', _SHARES, TEXT_HEADER, True),
            (f'=IF(ISNUMBER(J{row}),-J{row}*ABS({ENTRY}-I{row})*{MULT},"")', _SIGNED_MONEY, COLOR_RED, False),
        ], i)

    total, first, last = top + 5, top + 2, top + 4
    _table_row(ws, total, cols, [
        ("ALL 3 HIT", "@", TEXT_HEADER, True),
        (f'=IF(AND(ISNUMBER(K{total}),ISNUMBER({RISK_USD}),{RISK_USD}>0),K{total}/{RISK_USD},"")',
         '+0.00"R";-0.00"R"', COLOR_RED, True),
        (f'=IF(ISNUMBER({SHARES}),SUM(J{first}:J{last}),"")', _SHARES, TEXT_HEADER, True),
        (f'=IF(ISNUMBER({SHARES}),SUM(K{first}:K{last}),"")', _SIGNED_MONEY, COLOR_RED, True),
    ], 0)
    for c in cols:
        cell = ws.cell(row=total, column=c)
        cell.fill = FILL_HEADER
        cell.border = Border(top=Side("medium", COLOR_ORANGE))


def _place_infographic(ws):
    """The 3-stop playbook (assets/three_stop_playbook.png, rendered from the .svg)."""
    if not _INFOGRAPHIC.exists():
        return
    img = Image(str(_INFOGRAPHIC))
    img.width, img.height = _IMG_PX
    ws.add_image(img, "M2")


# ─── Public Entry Point ─────────────────────────────────────────────────────

def build_risk_calc_sheet(wb, nlv: float, n: int, inputs: dict | None = None):
    """Build the Risk_Calc sheet. nlv = current NLV, n = last Trade_Log data row,
    inputs = {input label: value} carried over from the previous workbook."""
    ws = wb.create_sheet("Risk_Calc")
    inputs = inputs or {}

    for r in range(1, _FILL_ROWS + 1):
        for c in range(1, _FILL_COLS + 1):
            ws.cell(row=r, column=c).fill = FILL_PRIMARY
    for letter, width in _COL_WIDTHS.items():
        ws.column_dimensions[letter].width = width
    for c in range(len(_COL_WIDTHS) + 1, _FILL_COLS + 1):
        ws.column_dimensions[get_column_letter(c)].width = 9
    ws.row_dimensions[1].height = 6
    ws.row_dimensions[2].height = 34
    ws.row_dimensions[3].height = 18
    ws.row_dimensions[4].height = 8
    for r in range(5, _LAST_ROW + 1):
        ws.row_dimensions[r].height = _ROW_HEIGHT

    _write_title(ws)
    _write_inputs(ws, nlv, inputs)
    _write_sizing(ws)
    _write_order_ticket(ws)
    _write_reward(ws)
    _write_heat(ws, n)
    _write_r_table(ws)
    _write_three_stops(ws)
    _place_infographic(ws)

    ws.sheet_view.showGridLines = False
    ws.sheet_view.showRowColHeaders = False
    ws.sheet_view.zoomScale = 100
    ws.sheet_properties.tabColor = COLOR_GOLD
    ws.row_dimensions[_LAST_ROW + 1].height = 8   # image runs ~6pt past the last row
    ws.print_area = f"A1:AC{_LAST_ROW + 3}"     # M..AC and 2 spare rows cover the infographic
    fit_to_page(ws, one_page=True)
    ws.protection.sheet = True
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.sheet_view.selection[0].activeCell = ENTRY
    ws.sheet_view.selection[0].sqref = ENTRY
