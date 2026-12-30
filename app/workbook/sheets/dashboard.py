"""Dashboard sheet builder — Bloomberg-dark, Tableau-style layout.

Grid: five 2-column "slots" (label + value) at B, E, H, K, N separated by
narrow spacer columns, so KPI cards, charts and panels all line up.

  Rows  2-3   Title + journal day counter
  Rows  5-8   5 KPI hero cards
  Rows 10-26  Equity curve (3 slots) + R-multiple distribution (2 slots)
  Rows 28-37  5 detail panels
  Rows 39+    Monthly P&L chart (2 slots) + Setup Edge table (3 slots)

Hidden helper columns AA-AH hold chart source data. R-based numbers are live
Excel formulas so editing an Init SL updates the dashboard: per-trade stats
read Trade_Log!Y (one value per fully closed entry, scale-outs combined) and
totals read Trade_Log!W (every realized piece, open trades included).
"""

from datetime import datetime

from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from app.core.models import Trade
from app.trades import metrics
from app.workbook.sheets.trade_log import R_FORMAT, STRATEGIES
from app.workbook.theme import (
    BG_HEADER, BORDER_COLOR, COLOR_BLUE, COLOR_GOLD, COLOR_GREEN, COLOR_ORANGE,
    COLOR_PURPLE, COLOR_RED, FILL_ALT, FILL_HEADER, FILL_PRIMARY, TEXT_HEADER,
    TEXT_MUTED, TEXT_PRIMARY, chart_text, fit_to_page, format_as_of, place_chart, style_dark_chart,
)

# ─── Layout Constants ────────────────────────────────────────────────────────
_SLOTS = [2, 5, 8, 11, 14]          # B, E, H, K, N — label column of each slot
_FIRST_COL, _LAST_COL = 2, 15       # B..O
_SPACERS = (1, 4, 7, 10, 13, 16)    # A, D, G, J, M, P
_LABEL_W, _VALUE_W, _SPACER_W = 20, 18, 2

_KPI_ROW = 5            # accent bar; label/value/subtitle follow
_CHART_TOP, _CHART_BOTTOM = 11, 26
_PANEL_ROW = 29         # panel headers; 8 metric rows below
_PANEL_ROWS = 8
_BOTTOM_ROW = 40        # monthly chart + setup edge
_FILL_ROWS, _FILL_COLS = 70, 26

# Hidden helper columns
_EQ_COL = 27            # AA-AB equity curve
_RDIST_COL = 29         # AC-AD R distribution
_MONTHLY_COL = 31       # AE-AF monthly P&L
_HELPER_COL = 34        # AH single-value helpers

_FONT = "Consolas"
_MONEY = "$#,##0.00"
_SIGNED_MONEY = '+$#,##0.00;-$#,##0.00;$0.00'

# (label, lower bound, upper bound, colour) — bounds are COUNTIFS criteria
_R_BINS = [
    ("<-1.5R", None, -1.5, "B71C1C"),
    ("-1R", -1.5, -0.5, COLOR_RED),
    ("-0.5R", -0.5, 0, "E57373"),
    ("0-1R", 0, 1, "80CBC4"),
    ("1-2R", 1, 2, COLOR_GREEN),
    ("2-3R", 2, 3, "26A69A"),
    ("3R+", 3, None, "00E5A0"),
]


def _font(color=TEXT_PRIMARY, size=10, bold=False, italic=False):
    return Font(name=_FONT, size=size, color=color, bold=bold, italic=italic)


def _tl(col: str, n: int) -> str:
    """Absolute Trade_Log column range over the data rows."""
    return f"Trade_Log!${col}$2:${col}${max(n, 2)}"


def _merge(ws, row, c1, c2, value=None):
    ws.merge_cells(start_row=row, start_column=c1, end_row=row, end_column=c2)
    return ws.cell(row=row, column=c1, value=value)


# ─── Header ──────────────────────────────────────────────────────────────────

def _write_title(ws, activity, start_date, prices_as_of):
    ws.row_dimensions[1].height = 10
    title = _merge(ws, 2, 2, 9, "TASTYTRADE LIVE JOURNAL")
    title.font = _font(TEXT_HEADER, 20, bold=True)
    title.alignment = Alignment(horizontal="left", vertical="center")

    since = datetime.fromisoformat(start_date).strftime("%d %b %Y").upper() if start_date else "INCEPTION"
    day = _merge(ws, 2, 11, _LAST_COL, f"DAY {activity['day_number']}  ·  SINCE {since}")
    day.font = _font(COLOR_GOLD, 14, bold=True)
    day.alignment = Alignment(horizontal="right", vertical="center")

    sub = _merge(ws, 3, 2, _LAST_COL,
                 f"Prices as of {format_as_of(prices_as_of)}  ·  "
                 "realized P&L basis  ·  R = P&L ÷ initial risk (Trade_Log Init SL), "
                 "partial exits combined per trade")
    sub.font = _font(TEXT_MUTED, 9, italic=True)
    sub.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 34
    ws.row_dimensions[3].height = 18
    ws.row_dimensions[4].height = 10


def _write_section(ws, row, title, accent=COLOR_BLUE):
    cell = _merge(ws, row, _FIRST_COL, _LAST_COL, title)
    cell.font = _font(accent, 11, bold=True)
    cell.alignment = Alignment(horizontal="left", vertical="center")
    for c in range(_FIRST_COL, _LAST_COL + 1):
        ws.cell(row=row, column=c).border = Border(bottom=Side("thin", accent))
    ws.row_dimensions[row].height = 24


# ─── KPI Cards ───────────────────────────────────────────────────────────────

def _write_kpi_cards(ws, cards):
    """Each card: accent bar, label, big value, subtitle — spanning one slot."""
    r = _KPI_ROW
    for slot, card in zip(_SLOTS, cards):
        c1, c2 = slot, slot + 1
        for c in (c1, c2):
            ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=card["accent"])
            for rr in (r + 1, r + 2, r + 3):
                ws.cell(row=rr, column=c).fill = FILL_HEADER

        lbl = _merge(ws, r + 1, c1, c2, card["label"])
        lbl.font = _font(TEXT_MUTED, 9, bold=True)
        lbl.alignment = Alignment(horizontal="center", vertical="bottom")

        val = _merge(ws, r + 2, c1, c2, card["value"])
        val.font = _font(card.get("color", TEXT_HEADER), 24, bold=True)
        val.number_format = card["fmt"]
        val.alignment = Alignment(horizontal="center", vertical="center")
        for rule in card.get("rules", []):
            ws.conditional_formatting.add(val.coordinate, rule)

        sub = _merge(ws, r + 3, c1, c2, card["subtitle"])
        sub.font = _font(TEXT_PRIMARY, 9, italic=True)
        sub.alignment = Alignment(horizontal="center", vertical="top")

    ws.row_dimensions[r].height = 4
    ws.row_dimensions[r + 1].height = 20
    ws.row_dimensions[r + 2].height = 40
    ws.row_dimensions[r + 3].height = 20
    ws.row_dimensions[r + 4].height = 12


def _pnl_rules(size):
    return [
        CellIsRule(operator="greaterThan", formula=["0"], font=_font(COLOR_GREEN, size, True)),
        CellIsRule(operator="lessThan", formula=["0"], font=_font(COLOR_RED, size, True)),
    ]


def _kpi_cards(k, account, ratios, n):
    start = account["nlv"]
    ret = k["total_pnl"] / start if start else 0
    x = _tl("Y", n)

    if k["trades"] == 0:
        pf_value = "—"
    elif k["losses"] == 0 and k["wins"] > 0:
        pf_value = "∞"
    else:
        pf_value = round(k["profit_factor"], 2)

    if ratios["sharpe"] is None:
        sharpe_value = "n/a"
        sharpe_sub = f"needs {metrics.MIN_DAYS_FOR_RATIOS} trading days ({ratios['days']} so far)"
    else:
        sharpe_value = round(ratios["sharpe"], 2)
        sortino = "n/a" if ratios["sortino"] is None else f"{ratios['sortino']:.2f}"
        sharpe_sub = f"Sortino {sortino}  ·  annualized"

    return [
        {"label": "NET P&L", "value": k["total_pnl"], "fmt": _SIGNED_MONEY,
         "subtitle": f"{ret:+.2%} on ${start:,.0f} start", "accent": COLOR_GREEN,
         "color": COLOR_GREEN if k["total_pnl"] >= 0 else COLOR_RED},
        {"label": "WIN RATE", "value": k["win_rate"], "fmt": "0.0%",
         "subtitle": f"{k['wins']}W  ·  {k['losses']}L  ·  {k['breakeven']}BE", "accent": COLOR_BLUE},
        {"label": "AVG R  (EXPECTANCY)", "value": f'=IFERROR(AVERAGE({x}),"—")', "fmt": R_FORMAT,
         "subtitle": (f'="Win "&IFERROR(TEXT(AVERAGEIF({x},">0"),"+0.00")&"R","—")'
                      f'&"  ·  Loss "&IFERROR(TEXT(AVERAGEIF({x},"<0"),"0.00")&"R","—")'),
         "accent": COLOR_PURPLE, "rules": _pnl_rules(24)},
        {"label": "PROFIT FACTOR", "value": pf_value, "fmt": "0.00",
         "subtitle": f"Payoff {k['payoff']:.2f}×  ·  {k['trades']} closed", "accent": COLOR_ORANGE,
         "rules": [CellIsRule(operator="lessThan", formula=["1"], font=_font(COLOR_RED, 24, True))]},
        {"label": "SHARPE", "value": sharpe_value, "fmt": "0.00",
         "subtitle": sharpe_sub, "accent": COLOR_GOLD},
    ]


# ─── Charts ──────────────────────────────────────────────────────────────────

def _write_helper(ws, col, header, rows, fmt=None):
    ws.cell(row=1, column=col, value=header[0])
    ws.cell(row=1, column=col + 1, value=header[1])
    for i, (label, val) in enumerate(rows):
        ws.cell(row=2 + i, column=col, value=label)
        cell = ws.cell(row=2 + i, column=col + 1, value=val)
        if fmt:
            cell.number_format = fmt
    return 1 + len(rows)


def _build_equity_chart(ws, points):
    if not points:
        _empty_box(ws, _SLOTS[0], _CHART_TOP, _SLOTS[2] + 1, _CHART_BOTTOM,
                   "EQUITY CURVE — appears after your first closed trade")
        return
    last = _write_helper(ws, _EQ_COL, ("Date", "Cumulative P&L"), points, _MONEY)
    chart = LineChart()
    chart.add_data(Reference(ws, min_col=_EQ_COL + 1, min_row=1, max_row=last), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=_EQ_COL, min_row=2, max_row=last))
    style_dark_chart(chart, "EQUITY CURVE  ·  cumulative realized P&L")
    line = chart.series[0].graphicalProperties.line
    line.solidFill = COLOR_GREEN if points[-1][1] >= 0 else COLOR_RED
    line.width = 32000
    chart.series[0].smooth = False
    chart.y_axis.numFmt = "$#,##0"
    # one point per trading day — label about a dozen of them
    chart.x_axis.tickLblSkip = chart.x_axis.tickMarkSkip = max(1, round(len(points) / 12))
    place_chart(ws, chart, _SLOTS[0], _CHART_TOP, _SLOTS[2] + 1, _CHART_BOTTOM)


def _build_r_distribution_chart(ws, n):
    """Histogram of per-trade R — live COUNTIFS over Trade_Log!Y."""
    x = _tl("Y", n)
    rows = []
    for label, lo, hi, _ in _R_BINS:
        crit = []
        if lo is not None:
            crit.append(f'{x},">={lo}"')
        if hi is not None:
            crit.append(f'{x},"<{hi}"')
        rows.append((label, f"=COUNTIFS({','.join(crit)})"))
    last = _write_helper(ws, _RDIST_COL, ("Bucket", "Trades"), rows)

    chart = BarChart()
    chart.add_data(Reference(ws, min_col=_RDIST_COL + 1, min_row=1, max_row=last), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=_RDIST_COL, min_row=2, max_row=last))
    style_dark_chart(chart, "R-MULTIPLE DISTRIBUTION")
    chart.gapWidth = 40
    series = chart.series[0]
    series.invertIfNegative = False
    for i, (*_, color) in enumerate(_R_BINS):
        pt = DataPoint(idx=i)
        pt.graphicalProperties.solidFill = color
        pt.graphicalProperties.line.noFill = True
        series.data_points.append(pt)
    series.dLbls = DataLabelList(showVal=True, showSerName=False, showCatName=False,
                                 showLegendKey=False, showPercent=False, showBubbleSize=False,
                                 dLblPos="outEnd")
    series.dLbls.txPr = chart_text(TEXT_HEADER, 900)
    chart.y_axis.numFmt = "0"
    chart.y_axis.majorGridlines = None
    chart.y_axis.delete = True
    place_chart(ws, chart, _SLOTS[3], _CHART_TOP, _SLOTS[4] + 1, _CHART_BOTTOM)


def _build_monthly_chart(ws, monthly, bottom):
    if not monthly:
        _empty_box(ws, _SLOTS[0], _BOTTOM_ROW, _SLOTS[1] + 1, bottom, "MONTHLY P&L — no closed months yet")
        return
    last = _write_helper(ws, _MONTHLY_COL, ("Month", "P&L"), monthly, _MONEY)
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=_MONTHLY_COL + 1, min_row=1, max_row=last), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=_MONTHLY_COL, min_row=2, max_row=last))
    style_dark_chart(chart, "MONTHLY P&L")
    chart.gapWidth = 50
    chart.series[0].invertIfNegative = False  # Excel paints negative bars white otherwise
    for i, (_, val) in enumerate(monthly):
        pt = DataPoint(idx=i)
        pt.graphicalProperties.solidFill = COLOR_GREEN if val >= 0 else COLOR_RED
        pt.graphicalProperties.line.noFill = True
        chart.series[0].data_points.append(pt)
    chart.y_axis.numFmt = "$#,##0"
    place_chart(ws, chart, _SLOTS[0], _BOTTOM_ROW, _SLOTS[1] + 1, bottom)


def _empty_box(ws, c1, r1, c2, r2, message):
    """Placeholder frame where a chart will appear once there is data."""
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    cell = ws.cell(row=r1, column=c1, value=message)
    cell.font = _font(TEXT_MUTED, 11, italic=True)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    side = Side("thin", BORDER_COLOR)
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(row=r, column=c).border = Border(
                left=side if c == c1 else None, right=side if c == c2 else None,
                top=side if r == r1 else None, bottom=side if r == r2 else None)


# ─── Detail Panels ───────────────────────────────────────────────────────────

def _panel(ws, slot, title, accent, rows):
    """Write a panel: header + up to _PANEL_ROWS (label, value, fmt[, rules]) rows."""
    c1, c2 = slot, slot + 1
    hdr = _merge(ws, _PANEL_ROW, c1, c2, title)
    hdr.font = _font(accent, 10, bold=True)
    hdr.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in (c1, c2):
        cell = ws.cell(row=_PANEL_ROW, column=c)
        cell.fill = FILL_HEADER
        cell.border = Border(top=Side("medium", accent), bottom=Side("thin", BORDER_COLOR))

    for i, spec in enumerate(rows):
        label, value, fmt = spec[:3]
        rules = spec[3] if len(spec) > 3 else []
        r = _PANEL_ROW + 1 + i
        fill = FILL_PRIMARY if i % 2 == 0 else FILL_ALT
        lbl = ws.cell(row=r, column=c1, value=label)
        lbl.font = _font(TEXT_PRIMARY, 10)
        lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        val = ws.cell(row=r, column=c2, value=value)
        val.font = _font(TEXT_HEADER, 10, bold=True)
        val.number_format = fmt
        val.alignment = Alignment(horizontal="right", vertical="center", indent=1)
        for cell in (lbl, val):
            cell.fill = fill
            cell.border = Border(bottom=Side("thin", BORDER_COLOR))
        for rule in rules:
            ws.conditional_formatting.add(val.coordinate, rule)


def _account_panel(ws, account):
    start = account["nlv"]
    pnl = _pnl_rules(10)
    _panel(ws, _SLOTS[0], "ACCOUNT", COLOR_BLUE, [
        ("Starting Capital", start, _MONEY),
        ("Current NLV", account["current_nlv"], _MONEY),
        ("Cash Balance", account["cash"], _MONEY),
        ("Realized P&L", account["realized_pnl"], _SIGNED_MONEY, pnl),
        ("Unrealized P&L", account["unrealized_pnl"], _SIGNED_MONEY, pnl),
        ("Total P&L", account["total_pnl"], _SIGNED_MONEY, pnl),
        ("Realized Return", account["realized_pnl"] / start if start else 0, "+0.00%;-0.00%", pnl),
        ("NLV Change", (account["current_nlv"] - start) / start if start else 0, "+0.00%;-0.00%", pnl),
    ])


def _risk_adjusted_panel(ws, ratios, dd):
    def ratio(v):
        return "n/a" if v is None else round(v, 2)

    calmar = None
    if ratios["ann_return"] is not None and dd["max_pct"] > 0:
        calmar = ratios["ann_return"] / dd["max_pct"]
    good = [CellIsRule(operator="greaterThanOrEqual", formula=["1"], font=_font(COLOR_GREEN, 10, True)),
            CellIsRule(operator="lessThan", formula=["0"], font=_font(COLOR_RED, 10, True))]
    _panel(ws, _SLOTS[1], "RISK-ADJUSTED", COLOR_PURPLE, [
        ("Sharpe Ratio", ratio(ratios["sharpe"]), "0.00", good),
        ("Sortino Ratio", ratio(ratios["sortino"]), "0.00", good),
        ("Calmar Ratio", ratio(calmar), "0.00", good),
        ("Volatility (ann.)", "n/a" if ratios["volatility"] is None else ratios["volatility"], "0.0%"),
        ("Return (ann.)", "n/a" if ratios["ann_return"] is None else ratios["ann_return"],
         "+0.0%;-0.0%", _pnl_rules(10)),
        ("Max Drawdown", -dd["max"], _SIGNED_MONEY, _pnl_rules(10)),
        ("Max Drawdown %", -dd["max_pct"], "0.00%", _pnl_rules(10)),
        ("Current Drawdown", -dd["current"], _SIGNED_MONEY, _pnl_rules(10)),
    ])


def _r_panel(ws, n):
    x, w, v, b = _tl("Y", n), _tl("W", n), _tl("U", n), _tl("B", n)
    r_rules = _pnl_rules(10)
    _panel(ws, _SLOTS[2], "R-MULTIPLE", COLOR_GREEN, [
        ("Expectancy", f'=IFERROR(AVERAGE({x}),"—")', R_FORMAT, r_rules),
        ("Avg Winner", f'=IFERROR(AVERAGEIF({x},">0"),"—")', R_FORMAT, r_rules),
        ("Avg Loser", f'=IFERROR(AVERAGEIF({x},"<0"),"—")', R_FORMAT, r_rules),
        ("Best Trade", f'=IF(COUNT({x})=0,"—",MAX({x}))', R_FORMAT, r_rules),
        ("Worst Trade", f'=IF(COUNT({x})=0,"—",MIN({x}))', R_FORMAT, r_rules),
        ("Total R", f"=SUM({w})", R_FORMAT, r_rules),
        ("Trades ≥ 2R", f'=COUNTIF({x},">=2")', "#,##0"),
        ("Stop Coverage", f"=IFERROR(COUNT({v})/COUNTA({b}),0)", "0%",
         [CellIsRule(operator="lessThan", formula=["0.9"], font=_font(COLOR_RED, 10, True))]),
    ])


def _trade_stats_panel(ws, trades, streak_data):
    """Per round trip: scale-outs of one entry are a single trade."""
    trips = metrics.round_trips(trades)
    wins = [t for t in trips if t.pnl > 0]
    losses = [t for t in trips if t.pnl < 0]
    still_open = len({t.key for t in trades if t.is_open})

    def avg(vals):
        return sum(vals) / len(vals) if vals else 0.0

    def hold(rows):
        return avg([(t.close_date - t.entry_date).days for t in rows])

    _panel(ws, _SLOTS[3], "TRADE STATS", COLOR_ORANGE, [
        ("Closed / Open", f"{len(trips)} / {still_open}", "@"),
        ("Avg Win", avg([t.pnl for t in wins]), _SIGNED_MONEY, _pnl_rules(10)),
        ("Avg Loss", avg([t.pnl for t in losses]), _SIGNED_MONEY, _pnl_rules(10)),
        ("Largest Win", max((t.pnl for t in wins), default=0), _SIGNED_MONEY, _pnl_rules(10)),
        ("Largest Loss", min((t.pnl for t in losses), default=0), _SIGNED_MONEY, _pnl_rules(10)),
        ("Avg Hold — Wins", hold(wins), '0.0" d"'),
        ("Avg Hold — Losses", hold(losses), '0.0" d"'),
        ("Max Win / Loss Run", f"{streak_data['max_win']}W / {streak_data['max_loss']}L", "@"),
    ])


def _discipline_panel(ws, n, activity, streak_data, journal_stats):
    b, j, k, h, nn = (_tl(c, n) for c in "BJKHN")
    helper = f"${get_column_letter(_HELPER_COL)}$2"
    ws.cell(row=1, column=_HELPER_COL, value="Journal %")
    ws.cell(row=2, column=_HELPER_COL, value=f'=IFERROR(COUNTIFS({j},"<>",{k},"<>")/COUNTA({b}),0)')

    bar = (f'=REPT("█",ROUND({helper}*10,0))&REPT("░",10-ROUND({helper}*10,0))'
           f'&"  "&TEXT({helper},"0%")')
    stats = journal_stats or {}
    level = stats.get("level")
    level_text = f"LV {level['level']} · {level['title']}" if level else "LV 1 · Rookie"
    jstreak = stats.get("streak", 0)
    cur = streak_data["current"]
    cur_text = f"{cur:+d} {'W' if cur > 0 else 'L' if cur < 0 else ''}".strip()

    busy_rule = [CellIsRule(operator="greaterThan", formula=["3"], font=_font(COLOR_RED, 10, True))]
    _panel(ws, _SLOTS[4], "DISCIPLINE", COLOR_GOLD, [
        ("Journal Complete", bar, "@"),
        ("Open w/o Stop", f'=COUNTIFS({b},"<>",{nn},"",{h},"")', "#,##0",
         [CellIsRule(operator="greaterThan", formula=["0"], font=_font(COLOR_RED, 10, True))]),
        ("Entries / Active Day", round(activity["avg_per_day"], 1), "0.0", busy_rule),
        ("Max Entries in a Day", activity["max_per_day"], "0", busy_rule),
        ("Current Run", cur_text, "@"),
        ("Journal Level", level_text, "@"),
        ("Journal Streak", f"{jstreak} trade{'s' if jstreak != 1 else ''}" + (" 🔥" if jstreak >= 10 else ""), "@"),
        ("Total XP", stats.get("xp", 0), '#,##0" XP"'),
    ])
    bar_cell = f"{get_column_letter(_SLOTS[4] + 1)}{_PANEL_ROW + 1}"
    ws.conditional_formatting.add(bar_cell, FormulaRule(formula=[f"{helper}>=0.9"], font=_font(COLOR_GREEN, 10, True)))
    ws.conditional_formatting.add(bar_cell, FormulaRule(formula=[f"{helper}<0.6"], font=_font(COLOR_RED, 10, True)))
    ws.conditional_formatting.add(bar_cell, FormulaRule(formula=[f"{helper}<0.9"], font=_font(COLOR_GOLD, 10, True)))


# ─── Setup Edge ──────────────────────────────────────────────────────────────

def _setup_edge_table(ws, n, strategies):
    """Per-strategy scorecard, live formulas over Trade_Log columns J/R/W/Y.
    CLOSED, WIN % and AVG R are per round trip (Trade R); NET P&L and TOTAL R
    count every realized piece."""
    cols = [_SLOTS[2], _SLOTS[2] + 1, _SLOTS[3], _SLOTS[3] + 1, _SLOTS[4], _SLOTS[4] + 1]
    headers = ["SETUP", "CLOSED", "WIN %", "NET P&L", "AVG R", "TOTAL R"]
    r0 = _BOTTOM_ROW
    span = range(_SLOTS[2], _LAST_COL + 1)
    for c in span:
        ws.cell(row=r0, column=c).fill = FILL_HEADER
        ws.cell(row=r0, column=c).border = Border(top=Side("medium", COLOR_BLUE))
    for c, h in zip(cols, headers):
        cell = ws.cell(row=r0, column=c, value=h)
        cell.font = _font(TEXT_MUTED, 9, bold=True)
        cell.alignment = Alignment(horizontal="center" if h != "SETUP" else "left", vertical="center",
                                   indent=1 if h == "SETUP" else 0)

    if not strategies:
        cell = _merge(ws, r0 + 1, _SLOTS[2], _LAST_COL,
                      "Tag trades with a Strategy to see which setups actually pay you")
        cell.font = _font(TEXT_MUTED, 10, italic=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        return r0 + 1

    j, rr, w, x = (_tl(c, n) for c in "JRWY")
    for i, name in enumerate(strategies):
        r = r0 + 1 + i
        crit = '""' if name == "UNTAGGED" else f"{get_column_letter(cols[0])}{r}"
        fill = FILL_PRIMARY if i % 2 == 0 else FILL_ALT
        values = [
            (name, "@"),
            (f'=COUNTIFS({j},{crit},{x},">-1E+300")', "#,##0"),
            (f'=IF({get_column_letter(cols[1])}{r}=0,"—",COUNTIFS({j},{crit},{x},">0")/{get_column_letter(cols[1])}{r})',
             "0%"),
            (f"=SUMIFS({rr},{j},{crit})", _SIGNED_MONEY),
            (f'=IFERROR(AVERAGEIFS({x},{j},{crit}),"—")', R_FORMAT),
            (f"=SUMIFS({w},{j},{crit})", R_FORMAT),
        ]
        for c in span:
            ws.cell(row=r, column=c).fill = fill
        for c, (val, fmt) in zip(cols, values):
            cell = ws.cell(row=r, column=c, value=val)
            cell.number_format = fmt
            cell.font = _font(TEXT_HEADER, 10)
            cell.alignment = Alignment(horizontal="center", vertical="center")
        name_cell = ws.cell(row=r, column=cols[0])
        bg, fg = STRATEGIES.get(name, (BG_HEADER, TEXT_MUTED))
        name_cell.fill = PatternFill("solid", fgColor=bg)
        name_cell.font = _font(fg, 10, bold=True)
        name_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for c in cols[3:]:
            ref = f"{get_column_letter(c)}{r}"
            for rule in _pnl_rules(10):
                ws.conditional_formatting.add(ref, rule)
        ws.row_dimensions[r].height = 22
    return r0 + len(strategies)


def _strategies_in_log(wb, n) -> list[str]:
    tl = wb["Trade_Log"]
    counts: dict[str, int] = {}
    untagged = False
    for r in range(2, n + 1):
        val = tl.cell(row=r, column=10).value
        if val:
            counts[str(val)] = counts.get(str(val), 0) + 1
        elif tl.cell(row=r, column=2).value:
            untagged = True
    names = sorted(counts, key=lambda s: -counts[s])
    return names + (["UNTAGGED"] if untagged and names else [])


# ─── Layout ──────────────────────────────────────────────────────────────────

def _apply_layout(ws):
    for c in range(1, _FILL_COLS + 1):
        letter = get_column_letter(c)
        if c in _SPACERS:
            ws.column_dimensions[letter].width = _SPACER_W
        elif c in _SLOTS:
            ws.column_dimensions[letter].width = _LABEL_W
        elif c - 1 in _SLOTS:
            ws.column_dimensions[letter].width = _VALUE_W
        else:
            ws.column_dimensions[letter].width = 8
    for r in range(_CHART_TOP, _CHART_BOTTOM + 1):
        ws.row_dimensions[r].height = 19
    for r in range(_PANEL_ROW, _PANEL_ROW + _PANEL_ROWS + 1):
        ws.row_dimensions[r].height = 22

    for r in range(1, _FILL_ROWS + 1):
        for c in range(1, _FILL_COLS + 1):
            cell = ws.cell(row=r, column=c)
            if cell.fill is None or cell.fill.fgColor.rgb in (None, "00000000"):
                cell.fill = FILL_PRIMARY

    for c in range(_EQ_COL, _HELPER_COL + 1):
        ws.column_dimensions[get_column_letter(c)].hidden = True

    ws.sheet_view.showGridLines = False
    ws.sheet_view.showRowColHeaders = False
    ws.sheet_properties.tabColor = COLOR_BLUE
    ws.print_area = f"A1:{get_column_letter(_SPACERS[-1])}{_BOTTOM_ROW + 14}"
    fit_to_page(ws, one_page=True)


# ─── Public Entry Point ─────────────────────────────────────────────────────

def build_dashboard_sheet(wb, trades: list[Trade], account_data: dict, n: int,
                          journal_stats: dict | None = None):
    """Build the Dashboard sheet. n = last Trade_Log data row."""
    ws = wb.create_sheet("Dashboard")
    start_date = account_data.get("start_date")

    k = metrics.kpis(trades)
    points = metrics.equity_curve(trades)
    dd = metrics.drawdown(points, account_data["nlv"])
    ratios = metrics.risk_adjusted(trades, account_data["nlv"], start_date)
    activity = metrics.activity(trades, start_date)
    streak_data = metrics.streaks(trades)

    _write_title(ws, activity, start_date, account_data.get("fetched_at"))
    _write_kpi_cards(ws, _kpi_cards(k, account_data, ratios, n))

    _write_section(ws, 10, "EQUITY  ·  R DISTRIBUTION")
    _build_equity_chart(ws, points)
    _build_r_distribution_chart(ws, n)

    _write_section(ws, 28, "DETAILED METRICS")
    _account_panel(ws, account_data)
    _risk_adjusted_panel(ws, ratios, dd)
    _r_panel(ws, n)
    _trade_stats_panel(ws, trades, streak_data)
    _discipline_panel(ws, n, activity, streak_data, journal_stats)

    _write_section(ws, _BOTTOM_ROW - 1, "MONTHLY  ·  SETUP EDGE")
    last_row = _setup_edge_table(ws, n, _strategies_in_log(wb, n))
    _build_monthly_chart(ws, metrics.monthly_pnl(trades), max(last_row, _BOTTOM_ROW + 12))

    _apply_layout(ws)
