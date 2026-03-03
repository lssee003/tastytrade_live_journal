"""Dashboard sheet builder — Tableau / Power BI inspired layout.

Three visual bands:
  Band 1 (rows 1-7):  Title + 4 KPI hero cards
  Band 2 (rows 8-24): Section header + 3 charts side-by-side
  Band 3 (rows 25-35): Section header + 5 detail panels

Hidden helper columns AA-AF hold chart source data.
"""

import logging
from collections import defaultdict
from datetime import datetime, timedelta

from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.drawing.fill import PatternFillProperties, ColorChoice
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from app.theme import (
    BG_PRIMARY, BG_ALT, BG_HEADER,
    TEXT_PRIMARY, TEXT_HEADER,
    COLOR_BLUE, COLOR_GREEN, COLOR_RED, BORDER_COLOR,
    FILL_PRIMARY, FILL_ALT, FILL_HEADER, THIN_BORDER,
    add_pnl_conditional_formatting,
)

log = logging.getLogger("journal")

# ─── Layout Constants ────────────────────────────────────────────────────────
_EQ_COL = 27        # Column AA — equity curve data
_MONTHLY_COL = 29   # Column AC — monthly P&L data
_WINLOSS_COL = 31   # Column AE — win/loss chart data

_FILL_ROWS = 40     # Rows of dark background
_FILL_COLS = 26     # Columns of dark background (A-Z)

_COL_WIDTHS = {
    "A": 22, "B": 18,   # Panel 1 / KPI 1
    "C": 2,              # spacer
    "D": 20, "E": 16,   # Panel 2 / KPI 2
    "F": 2,              # spacer
    "G": 18, "H": 16,   # Panel 3 / KPI 3
    "I": 2,              # spacer
    "J": 18, "K": 16,   # Panel 4 / KPI 4
    "L": 2,              # spacer
    "M": 16, "N": 16,   # Panel 5 (Risk Calculator)
}

# Chart sizing
_EQUITY_WIDTH = 18   # cm
_EQUITY_HEIGHT = 11  # cm
_MONTHLY_WIDTH = 12  # cm
_MONTHLY_HEIGHT = 11 # cm
_WINLOSS_WIDTH = 10  # cm
_WINLOSS_HEIGHT = 11 # cm

# KPI card accent colors
_KPI_ACCENTS = [COLOR_GREEN, COLOR_BLUE, "CE9178", TEXT_HEADER]


# ─── Computation Functions ───────────────────────────────────────────────────

def _compute_kpi_values(journal_data, account_data, n):
    """Compute 4 KPI hero-card values from journal_data.

    Returns dict with total_pnl, win_rate, profit_factor, total_trades.
    """
    closed = [r for r in journal_data[1:] if r[12] is not None]
    total_trades = len(closed)

    total_pnl = sum(r[14] for r in closed if r[14] is not None)

    wins = [r[14] for r in closed if r[14] is not None and r[14] > 0]
    losses = [r[14] for r in closed if r[14] is not None and r[14] < 0]

    win_rate = len(wins) / total_trades if total_trades > 0 else 0.0

    sum_wins = sum(wins)
    sum_losses = abs(sum(losses))
    profit_factor = sum_wins / sum_losses if sum_losses > 0 else 0.0

    return {
        "total_pnl": round(total_pnl, 2),
        "win_rate": round(win_rate, 4),
        "profit_factor": round(profit_factor, 2),
        "total_trades": total_trades,
    }


def _compute_streaks(journal_data):
    """Scan closed trades chronologically for win/loss streaks.

    Returns dict with current_streak, max_win_streak, max_loss_streak.
    """
    closed = [r for r in journal_data[1:] if r[12] is not None and r[14] is not None]
    closed.sort(key=lambda r: r[12])  # sort by closing date

    if not closed:
        return {"current_streak": 0, "max_win_streak": 0, "max_loss_streak": 0}

    max_win = 0
    max_loss = 0
    current = 0

    for r in closed:
        pnl = r[14]
        if pnl > 0:
            current = current + 1 if current > 0 else 1
        elif pnl < 0:
            current = current - 1 if current < 0 else -1
        else:
            current = 0  # break-even resets streak
        max_win = max(max_win, current) if current > 0 else max_win
        max_loss = min(max_loss, current) if current < 0 else max_loss

    return {
        "current_streak": current,
        "max_win_streak": max_win,
        "max_loss_streak": abs(max_loss),
    }


def _compute_drawdown(equity_points):
    """Compute peak-to-trough drawdown from equity curve points.

    Returns dict with max_drawdown, max_drawdown_pct, current_drawdown.
    """
    if len(equity_points) < 2:
        return {"max_drawdown": 0.0, "max_drawdown_pct": 0.0, "current_drawdown": 0.0}

    peak = equity_points[0][1]
    max_dd = 0.0
    max_dd_pct = 0.0
    current_dd = 0.0

    for _, val in equity_points:
        if val > peak:
            peak = val
        dd = peak - val
        if dd > max_dd:
            max_dd = dd
            max_dd_pct = dd / peak if peak > 0 else 0.0
        current_dd = peak - val

    return {
        "max_drawdown": round(max_dd, 2),
        "max_drawdown_pct": round(max_dd_pct, 4),
        "current_drawdown": round(current_dd, 2),
    }


def _compute_monthly_pnl(journal_data):
    """Group closed trades by month, sum P&L per month.

    Returns list of (month_label, total_pnl) tuples sorted chronologically.
    """
    closed = [r for r in journal_data[1:] if r[12] is not None and r[14] is not None]
    if not closed:
        return []

    monthly = defaultdict(float)
    for r in closed:
        key = r[12].strftime("%Y-%m")
        monthly[key] += r[14]

    return [(k, round(v, 2)) for k, v in sorted(monthly.items())]


def _compute_equity_curve(journal_data):
    """Compute equity curve data from closed trades.

    Returns list of (date_label, cumulative_pnl) tuples with a $0 baseline.
    """
    daily_pnl = defaultdict(float)
    for row in journal_data[1:]:
        close_date, closing_pnl = row[12], row[14]
        if close_date is not None and closing_pnl is not None:
            daily_pnl[close_date] += closing_pnl

    if not daily_pnl:
        log.warning("No closed trades — equity chart will be empty")
        return []

    dates = sorted(daily_pnl.keys())
    baseline = dates[0] - timedelta(days=1)

    points = [(baseline.strftime("%Y-%m-%d"), 0.0)]
    cumulative = 0.0
    for dt in dates:
        cumulative += daily_pnl[dt]
        points.append((dt.strftime("%Y-%m-%d"), round(cumulative, 2)))

    log.info("Equity curve: %d points, final P&L: $%.2f", len(points), cumulative)
    return points


# ─── Cell Helpers ────────────────────────────────────────────────────────────

def _panel_header(ws, row, col, title, accent_color=COLOR_BLUE):
    """Write a merged two-column panel header with accent styling."""
    c1 = get_column_letter(col)
    c2 = get_column_letter(col + 1)
    ws.merge_cells(f"{c1}{row}:{c2}{row}")
    cell = ws.cell(row=row, column=col, value=title)
    cell.font = Font(name="Consolas", size=11, color=accent_color, bold=True)
    cell.fill = FILL_HEADER
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = THIN_BORDER
    ws.cell(row=row, column=col + 1).fill = FILL_HEADER
    ws.cell(row=row, column=col + 1).border = THIN_BORDER


def _metric_row(ws, row, col, label, value, num_fmt="$#,##0.00",
                bold_val=False, idx=0):
    """Write a label-value metric pair with alternating row fill."""
    fill = FILL_PRIMARY if idx % 2 == 0 else FILL_ALT
    lbl = ws.cell(row=row, column=col, value=label)
    lbl.font = Font(name="Consolas", size=10, color=TEXT_PRIMARY)
    lbl.fill = fill
    lbl.border = THIN_BORDER
    lbl.alignment = Alignment(horizontal="left", vertical="center")

    val = ws.cell(row=row, column=col + 1, value=value)
    val.font = Font(name="Consolas", size=10, color=TEXT_HEADER, bold=bold_val)
    val.fill = fill
    val.border = THIN_BORDER
    val.number_format = num_fmt
    val.alignment = Alignment(horizontal="right", vertical="center")


# ─── Band 1: Title + KPI Cards ──────────────────────────────────────────────

def _write_title(ws):
    """Write title bar (row 1) and timestamp subtitle (row 2)."""
    ws.merge_cells("A1:N1")
    title = ws.cell(row=1, column=1, value="TASTYTRADE LIVE JOURNAL")
    title.font = Font(name="Consolas", size=16, color=TEXT_HEADER, bold=True)
    title.fill = FILL_HEADER
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36
    for c in range(2, 15):
        ws.cell(row=1, column=c).fill = FILL_HEADER

    ws.merge_cells("A2:N2")
    sub = ws.cell(row=2, column=1,
                  value=f"Last Updated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    sub.font = Font(name="Consolas", size=9, color=COLOR_BLUE)
    sub.fill = FILL_PRIMARY
    sub.alignment = Alignment(horizontal="center")
    for c in range(2, 15):
        ws.cell(row=2, column=c).fill = FILL_PRIMARY

    ws.row_dimensions[3].height = 8  # spacer


def _write_kpi_cards(ws, kpi_values):
    """Write 4 KPI hero cards at rows 4-6, columns A-K.

    Each card: label (row 4), big number (row 5), subtitle (row 6).
    Cards separated by spacer columns C, F, I.
    """
    cards = [
        {
            "label": "TOTAL P&L",
            "value": kpi_values["total_pnl"],
            "fmt": "$#,##0.00",
            "subtitle": "Realized Closed P&L",
            "col": 1,   # A-B
            "accent": COLOR_GREEN,
            "pnl_color": True,
        },
        {
            "label": "WIN RATE",
            "value": kpi_values["win_rate"],
            "fmt": "0.0%",
            "subtitle": "Wins / Total Trades",
            "col": 4,   # D-E
            "accent": COLOR_BLUE,
            "pnl_color": False,
        },
        {
            "label": "PROFIT FACTOR",
            "value": kpi_values["profit_factor"],
            "fmt": "0.00",
            "subtitle": "Gross Profit / Gross Loss",
            "col": 7,   # G-H
            "accent": "CE9178",  # orange
            "pnl_color": False,
        },
        {
            "label": "TOTAL TRADES",
            "value": kpi_values["total_trades"],
            "fmt": "#,##0",
            "subtitle": "Closed Round-Trips",
            "col": 10,  # J-K
            "accent": TEXT_HEADER,
            "pnl_color": False,
        },
    ]

    for card in cards:
        col = card["col"]
        c1 = get_column_letter(col)
        c2 = get_column_letter(col + 1)
        accent = card["accent"]

        # Card background fill for all 3 rows
        for r in range(4, 7):
            for c in (col, col + 1):
                cell = ws.cell(row=r, column=c)
                cell.fill = FILL_HEADER
                cell.border = THIN_BORDER

        # Left accent border on all 3 rows
        accent_side = Side(style="medium", color=accent)
        for r in range(4, 7):
            cell = ws.cell(row=r, column=col)
            cell.border = Border(
                left=accent_side,
                right=Side("thin", BORDER_COLOR),
                top=Side("thin", BORDER_COLOR),
                bottom=Side("thin", BORDER_COLOR),
            )

        # Row 4: small label
        ws.merge_cells(f"{c1}4:{c2}4")
        lbl_cell = ws.cell(row=4, column=col, value=card["label"])
        lbl_cell.font = Font(name="Consolas", size=9, color=TEXT_PRIMARY)
        lbl_cell.alignment = Alignment(horizontal="center", vertical="bottom")

        # Row 5: BIG number
        ws.merge_cells(f"{c1}5:{c2}5")
        val_cell = ws.cell(row=5, column=col, value=card["value"])
        if card["pnl_color"]:
            pnl = card["value"]
            color = COLOR_GREEN if pnl >= 0 else COLOR_RED
        else:
            color = TEXT_HEADER
        val_cell.font = Font(name="Consolas", size=20, color=color, bold=True)
        val_cell.number_format = card["fmt"]
        val_cell.alignment = Alignment(horizontal="center", vertical="center")

        # Row 6: subtitle
        ws.merge_cells(f"{c1}6:{c2}6")
        sub_cell = ws.cell(row=6, column=col, value=card["subtitle"])
        sub_cell.font = Font(name="Consolas", size=8, color=TEXT_PRIMARY, italic=True)
        sub_cell.alignment = Alignment(horizontal="center", vertical="top")

    # Row heights for KPI band
    ws.row_dimensions[4].height = 20
    ws.row_dimensions[5].height = 36
    ws.row_dimensions[6].height = 18
    ws.row_dimensions[7].height = 8  # spacer


# ─── Band 2: Charts ─────────────────────────────────────────────────────────

def _write_section_header(ws, row, title):
    """Write a section divider: merged A-N, blue accent, bottom border."""
    ws.merge_cells(f"A{row}:N{row}")
    cell = ws.cell(row=row, column=1, value=f"── {title}")
    cell.font = Font(name="Consolas", size=11, color=COLOR_BLUE, bold=True)
    cell.fill = FILL_PRIMARY
    cell.alignment = Alignment(horizontal="left", vertical="center")
    cell.border = Border(
        bottom=Side("thin", COLOR_BLUE),
        left=Side("thin", BORDER_COLOR),
        right=Side("thin", BORDER_COLOR),
        top=Side("thin", BORDER_COLOR),
    )
    for c in range(2, 15):
        ws.cell(row=row, column=c).fill = FILL_PRIMARY
        ws.cell(row=row, column=c).border = Border(
            bottom=Side("thin", COLOR_BLUE),
        )
    ws.row_dimensions[row].height = 24


def _build_equity_chart(ws, equity_points):
    """Build equity curve line chart anchored at A9, ~18cm x 11cm."""
    if not equity_points:
        return

    eq = _EQ_COL
    num_pts = len(equity_points)
    last_row = 1 + num_pts

    # Write data to helper columns AA-AB
    ws.cell(row=1, column=eq, value="Date")
    ws.cell(row=1, column=eq + 1, value="Cumulative P&L")
    for i, (label, val) in enumerate(equity_points):
        r = 2 + i
        ws.cell(row=r, column=eq, value=label)
        ws.cell(row=r, column=eq + 1, value=val)
        ws.cell(row=r, column=eq + 1).number_format = "$#,##0.00"

    chart = LineChart()
    chart.style = 36
    chart.width = _EQUITY_WIDTH
    chart.height = _EQUITY_HEIGHT
    chart.legend = None
    chart.title = "EQUITY CURVE"

    data_ref = Reference(ws, min_col=eq + 1, min_row=1, max_row=last_row)
    chart.add_data(data_ref, titles_from_data=True)
    cat_ref = Reference(ws, min_col=eq, min_row=2, max_row=last_row)
    chart.set_categories(cat_ref)

    # Populate caches for immediate rendering
    series = chart.series[0]
    _populate_series_cache(series, equity_points)

    # Style the line
    series.graphicalProperties.line.solidFill = COLOR_BLUE
    series.graphicalProperties.line.width = 28000
    series.smooth = True

    # Axes
    chart.x_axis.title = None
    chart.x_axis.delete = False
    chart.x_axis.axPos = "b"
    chart.y_axis.title = None
    chart.y_axis.delete = False
    chart.y_axis.axPos = "l"
    chart.y_axis.numFmt = "$#,##0"

    ws.add_chart(chart, "A9")


def _build_monthly_pnl_chart(ws, monthly_data):
    """Build monthly P&L bar chart anchored at F9, ~12cm x 11cm."""
    if not monthly_data:
        return

    mc = _MONTHLY_COL
    num_pts = len(monthly_data)
    last_row = 1 + num_pts

    # Write data to helper columns AC-AD
    ws.cell(row=1, column=mc, value="Month")
    ws.cell(row=1, column=mc + 1, value="P&L")
    for i, (label, val) in enumerate(monthly_data):
        r = 2 + i
        ws.cell(row=r, column=mc, value=label)
        ws.cell(row=r, column=mc + 1, value=val)
        ws.cell(row=r, column=mc + 1).number_format = "$#,##0.00"

    chart = BarChart()
    chart.style = 36
    chart.width = _MONTHLY_WIDTH
    chart.height = _MONTHLY_HEIGHT
    chart.legend = None
    chart.title = "MONTHLY P&L"

    data_ref = Reference(ws, min_col=mc + 1, min_row=1, max_row=last_row)
    chart.add_data(data_ref, titles_from_data=True)
    cat_ref = Reference(ws, min_col=mc, min_row=2, max_row=last_row)
    chart.set_categories(cat_ref)

    # Color each bar green/red based on value
    series = chart.series[0]
    for i, (_, val) in enumerate(monthly_data):
        pt = DataPoint(idx=i)
        fill_color = COLOR_GREEN if val >= 0 else COLOR_RED
        pt.graphicalProperties.solidFill = fill_color
        series.data_points.append(pt)

    # Axes
    chart.x_axis.title = None
    chart.x_axis.delete = False
    chart.y_axis.title = None
    chart.y_axis.delete = False
    chart.y_axis.numFmt = "$#,##0"

    ws.add_chart(chart, "G9")


def _build_winloss_chart(ws, journal_data, n):
    """Build win/loss/break-even bar chart anchored at K9, ~10cm x 11cm."""
    closed = [r for r in journal_data[1:] if r[12] is not None and r[14] is not None]
    wins = sum(1 for r in closed if r[14] > 0)
    losses = sum(1 for r in closed if r[14] < 0)
    breakeven = sum(1 for r in closed if r[14] == 0)

    if wins == 0 and losses == 0 and breakeven == 0:
        return

    wc = _WINLOSS_COL

    # Write data to helper columns AE-AF
    ws.cell(row=1, column=wc, value="Category")
    ws.cell(row=1, column=wc + 1, value="Count")
    labels = ["Wins", "Losses", "Break Even"]
    values = [wins, losses, breakeven]
    colors = [COLOR_GREEN, COLOR_RED, COLOR_BLUE]
    for i, (lbl, val) in enumerate(zip(labels, values)):
        ws.cell(row=2 + i, column=wc, value=lbl)
        ws.cell(row=2 + i, column=wc + 1, value=val)

    chart = BarChart()
    chart.style = 36
    chart.width = _WINLOSS_WIDTH
    chart.height = _WINLOSS_HEIGHT
    chart.legend = None
    chart.title = "WIN / LOSS"

    data_ref = Reference(ws, min_col=wc + 1, min_row=1, max_row=4)
    chart.add_data(data_ref, titles_from_data=True)
    cat_ref = Reference(ws, min_col=wc, min_row=2, max_row=4)
    chart.set_categories(cat_ref)

    # Color each bar
    series = chart.series[0]
    for i, color in enumerate(colors):
        pt = DataPoint(idx=i)
        pt.graphicalProperties.solidFill = color
        series.data_points.append(pt)

    # Data labels showing count on each bar
    series.dLbls = DataLabelList()
    series.dLbls.showVal = True

    chart.x_axis.title = None
    chart.x_axis.delete = False
    chart.y_axis.title = None
    chart.y_axis.delete = False
    chart.y_axis.numFmt = "#,##0"

    ws.add_chart(chart, "L9")


def _populate_series_cache(series, equity_points):
    """Embed cached values in chart XML for immediate rendering."""
    from openpyxl.chart.data_source import NumData, NumVal, StrData, StrVal, StrRef

    num_pts = len(equity_points)

    val_cache = NumData(ptCount=num_pts)
    val_cache.pt = [
        NumVal(idx=i, v=str(val))
        for i, (_, val) in enumerate(equity_points)
    ]
    series.val.numRef.numCache = val_cache

    cat_cache = StrData(ptCount=num_pts)
    cat_cache.pt = [
        StrVal(idx=i, v=label)
        for i, (label, _) in enumerate(equity_points)
    ]
    col_letter = get_column_letter(_EQ_COL)
    series.cat.strRef = StrRef(
        f="'{ws_name}'!${col}$2:${col}${last}".format(
            ws_name="Dashboard",
            col=col_letter,
            last=1 + num_pts,
        ),
    )
    series.cat.strRef.strCache = cat_cache
    series.cat.numRef = None


# ─── Band 3: Detail Panels ──────────────────────────────────────────────────

_PANEL_ROW = 27  # First data row for detail panels (header at 26)


def _write_account_panel(ws, account_data):
    """Write Account Overview panel at A27:B33."""
    _panel_header(ws, _PANEL_ROW, 1, "ACCOUNT OVERVIEW")
    metrics = [
        ("Starting Capital", account_data["nlv"]),
        ("Current NLV",      account_data["current_nlv"]),
        ("Cash Balance",     account_data["cash"]),
        ("Realized P&L",     "=SUM(Trade_Log!R:R)"),
        ("Unrealized P&L",   '=SUMIF(Positions!A:A,"<>TOTAL",Positions!G:G)'),
        ("Total P&L",        f"=B{_PANEL_ROW + 4}+B{_PANEL_ROW + 5}"),
    ]
    for i, (label, val) in enumerate(metrics):
        _metric_row(ws, _PANEL_ROW + 1 + i, 1, label, val,
                    bold_val=(i == 5), idx=i)
    add_pnl_conditional_formatting(ws, "B", _PANEL_ROW + 4, _PANEL_ROW + 6)


def _write_stats_panel(ws, n):
    """Write Trade Statistics panel at D27:E33."""
    _panel_header(ws, _PANEL_ROW, 4, "TRADE STATISTICS", COLOR_GREEN)
    r = _PANEL_ROW
    stats = [
        ("Total Trades",    f'=COUNTIF(Trade_Log!O$2:O${n},"<>")',        "#,##0"),
        ("Win Rate",        f"=IF(E{r + 1}=0,0,E{r + 3}/E{r + 1})",     "0.0%"),
        ("Wins",            f'=COUNTIF(Trade_Log!T$2:T${n},"Win")',        "#,##0"),
        ("Losses",          f'=COUNTIF(Trade_Log!T$2:T${n},"Loss")',       "#,##0"),
        ("Break Even",      f'=COUNTIF(Trade_Log!T$2:T${n},"Break Even")', "#,##0"),
        ("Avg Hold (days)",
         f'=IFERROR(SUMPRODUCT((Trade_Log!O$2:O${n}<>"")*1*(Trade_Log!N$2:N${n}-Trade_Log!A$2:A${n}))/COUNTIF(Trade_Log!O$2:O${n},"<>"),0)',
         "0.0"),
    ]
    for i, (label, formula, fmt) in enumerate(stats):
        _metric_row(ws, r + 1 + i, 4, label, formula, num_fmt=fmt, idx=i)
    add_pnl_conditional_formatting(ws, "E", r + 2, r + 2)


def _write_performance_panel(ws, n):
    """Write Performance panel at G27:H33."""
    _panel_header(ws, _PANEL_ROW, 7, "PERFORMANCE", "CE9178")
    r = _PANEL_ROW
    perf = [
        ("Profit Factor",
         f'=IFERROR(SUMIF(Trade_Log!T$2:T${n},"Win",Trade_Log!R$2:R${n})/ABS(SUMIF(Trade_Log!T$2:T${n},"Loss",Trade_Log!R$2:R${n})),0)',
         "0.00"),
        ("Avg Win",
         f'=IFERROR(AVERAGEIF(Trade_Log!T$2:T${n},"Win",Trade_Log!R$2:R${n}),0)',
         "$#,##0.00"),
        ("Avg Loss",
         f'=IFERROR(AVERAGEIF(Trade_Log!T$2:T${n},"Loss",Trade_Log!R$2:R${n}),0)',
         "$#,##0.00"),
        ("Largest Win",
         f'=IFERROR(MAXIFS(Trade_Log!R$2:R${n},Trade_Log!T$2:T${n},"Win"),0)',
         "$#,##0.00"),
        ("Largest Loss",
         f'=IFERROR(MINIFS(Trade_Log!R$2:R${n},Trade_Log!T$2:T${n},"Loss"),0)',
         "$#,##0.00"),
        ("Expectancy",
         f"=IF(E{r + 1}=0,0,B{r + 6}/E{r + 1})",
         "$#,##0.00"),
    ]
    for i, (label, formula, fmt) in enumerate(perf):
        _metric_row(ws, r + 1 + i, 7, label, formula, num_fmt=fmt, idx=i)
    add_pnl_conditional_formatting(ws, "H", r + 2, r + 6)


def _write_streaks_panel(ws, streak_data, drawdown_data):
    """Write Streaks & Risk panel at J27:K33."""
    _panel_header(ws, _PANEL_ROW, 10, "STREAKS & RISK", "DCDCAA")
    r = _PANEL_ROW
    metrics = [
        ("Current Streak",   streak_data["current_streak"],   "+#,##0;-#,##0;0"),
        ("Max Win Streak",   streak_data["max_win_streak"],   "#,##0"),
        ("Max Loss Streak",  streak_data["max_loss_streak"],  "#,##0"),
        ("Max Drawdown",     drawdown_data["max_drawdown"],   "$#,##0.00"),
        ("Max DD %",         drawdown_data["max_drawdown_pct"], "0.0%"),
        ("Current DD",       drawdown_data["current_drawdown"], "$#,##0.00"),
    ]
    for i, (label, val, fmt) in enumerate(metrics):
        _metric_row(ws, r + 1 + i, 10, label, val, num_fmt=fmt, idx=i)


def _write_risk_panel(ws):
    """Write Risk Calculator panel at M27:N33 (compressed 2-column layout)."""
    r = _PANEL_ROW
    _panel_header(ws, r, 13, "RISK CALCULATOR", "DCDCAA")

    # Row 28: Entry Price input
    _metric_row(ws, r + 1, 13, "Entry Price", None, idx=0)
    _input_cell(ws, r + 1, 14)

    # Row 29: Stop Loss input
    _metric_row(ws, r + 2, 13, "Stop Loss", None, idx=1)
    _input_cell(ws, r + 2, 14)

    # Row 30: Risk / Share (computed)
    _metric_row(ws, r + 3, 13, "Risk / Share",
                f"=IF(N{r + 1}>N{r + 2},N{r + 1}-N{r + 2},0)", idx=2)

    # Rows 31-33: 1%/2%/3% risk = NLV * pct (NLV is in Account panel B28)
    nlv_ref = f"B{_PANEL_ROW + 2}"
    risks = [("1% Risk", 0.01), ("2% Risk", 0.02), ("3% Risk", 0.03)]
    for i, (label, pct) in enumerate(risks):
        _metric_row(ws, r + 4 + i, 13, label, f"={nlv_ref}*{pct}",
                    num_fmt="$#,##0.00", idx=i + 1)


def _input_cell(ws, row, col, num_fmt="$#,##0.00"):
    """Style a user-editable input cell with gold font + alt background."""
    cell = ws.cell(row=row, column=col)
    cell.font = Font(name="Consolas", size=10, color="DCDCAA", bold=True)
    cell.fill = FILL_ALT
    cell.border = THIN_BORDER
    cell.number_format = num_fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    return cell


# ─── Layout ──────────────────────────────────────────────────────────────────

def _apply_layout(ws):
    """Apply column widths, row heights, dark fill, hide gridlines & helper cols."""
    ws.sheet_view.showGridLines = False

    # Column widths — main panels
    for letter, width in _COL_WIDTHS.items():
        ws.column_dimensions[letter].width = width
    # Filler columns — pad out to fill screen with dark background
    for col_num in range(15, _FILL_COLS + 1):
        ws.column_dimensions[get_column_letter(col_num)].width = 8

    # Detail panel row heights
    ws.row_dimensions[_PANEL_ROW].height = 28  # header row
    for r in range(_PANEL_ROW + 1, _PANEL_ROW + 7):
        ws.row_dimensions[r].height = 24

    # Section header rows
    ws.row_dimensions[25].height = 8  # spacer before Band 3

    # Dark background fill for visible area
    for r in range(1, _FILL_ROWS + 1):
        for c in range(1, _FILL_COLS + 1):
            cell = ws.cell(row=r, column=c)
            if cell.fill == PatternFill() or cell.fill is None:
                cell.fill = FILL_PRIMARY

    ws.freeze_panes = "A2"
    ws.sheet_properties.tabColor = COLOR_BLUE


# ─── Public Entry Point ─────────────────────────────────────────────────────

def build_dashboard_sheet(wb, journal_data: list[list], account_data: dict, n: int):
    """Build the Dashboard sheet with KPI cards, charts, and detail panels."""
    ws = wb.create_sheet("Dashboard")

    # ── Compute data ──
    kpi_values = _compute_kpi_values(journal_data, account_data, n)
    equity_points = _compute_equity_curve(journal_data)
    monthly_data = _compute_monthly_pnl(journal_data)
    streak_data = _compute_streaks(journal_data)
    drawdown_data = _compute_drawdown(equity_points)

    # ── Band 1: Title + KPI Cards (rows 1-7) ──
    _write_title(ws)
    _write_kpi_cards(ws, kpi_values)

    # ── Band 2: Charts (rows 8-24) ──
    _write_section_header(ws, 8, "ANALYTICS")
    _build_equity_chart(ws, equity_points)
    _build_monthly_pnl_chart(ws, monthly_data)
    _build_winloss_chart(ws, journal_data, n)

    # ── Band 3: Detail Panels (rows 25-35) ──
    _write_section_header(ws, 26, "DETAILED METRICS")
    _write_account_panel(ws, account_data)
    _write_stats_panel(ws, n)
    _write_performance_panel(ws, n)
    _write_streaks_panel(ws, streak_data, drawdown_data)
    _write_risk_panel(ws)

    # ── Layout & finishing touches ──
    _apply_layout(ws)

    # Hide helper columns AA-AF
    for col_letter in ("AA", "AB", "AC", "AD", "AE", "AF"):
        ws.column_dimensions[col_letter].hidden = True
