"""Dashboard sheet builder with equity curve chart."""

from datetime import datetime

from openpyxl.chart import LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from app.theme import (
    BG_PRIMARY, TEXT_PRIMARY, TEXT_HEADER,
    COLOR_BLUE, COLOR_GREEN, BORDER_COLOR,
    FILL_PRIMARY, FILL_ALT, FILL_HEADER, THIN_BORDER,
    add_pnl_conditional_formatting,
)

# ─── Layout Constants ────────────────────────────────────────────────────────
_EQ_COL = 27        # Column AA — equity curve data (off-screen, not hidden)
_FILL_ROWS = 60     # Rows of dark background
_FILL_COLS = 26     # Columns of dark background (A-Z)
_CHART_WIDTH = 28   # cm
_CHART_HEIGHT = 14  # cm
_CHART_ANCHOR = "A12"
_COL_WIDTHS = {
    "A": 22, "B": 18,   # Account Overview
    "C": 2,              # spacer
    "D": 20, "E": 16,   # Trade Statistics
    "F": 2,              # spacer
    "G": 18, "H": 16,   # Performance
}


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


# ─── Panel Writers ───────────────────────────────────────────────────────────

def _write_title(ws):
    """Write the title bar (row 1) and timestamp subtitle (row 2)."""
    ws.merge_cells("A1:H1")
    title = ws.cell(row=1, column=1, value="TASTYTRADE LIVE JOURNAL")
    title.font = Font(name="Consolas", size=16, color=TEXT_HEADER, bold=True)
    title.fill = FILL_HEADER
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36
    for c in range(2, 9):
        ws.cell(row=1, column=c).fill = FILL_HEADER

    ws.merge_cells("A2:H2")
    sub = ws.cell(row=2, column=1,
                  value=f"Last Updated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    sub.font = Font(name="Consolas", size=9, color=COLOR_BLUE)
    sub.fill = FILL_PRIMARY
    sub.alignment = Alignment(horizontal="center")
    for c in range(2, 9):
        ws.cell(row=2, column=c).fill = FILL_PRIMARY

    ws.row_dimensions[3].height = 8  # spacer


def _write_account_panel(ws, account_data):
    """Write Account Overview panel at A4:B10."""
    _panel_header(ws, 4, 1, "ACCOUNT OVERVIEW")
    metrics = [
        ("Starting Capital", account_data["nlv"]),
        ("Current NLV",      account_data["current_nlv"]),
        ("Cash Balance",     account_data["cash"]),
        ("Realized P&L",     "=SUM(Trade_Log!Q:Q)"),
        ("Unrealized P&L",   "=SUM(Positions!G:G)"),
        ("Total P&L",        "=B8+B9"),
    ]
    for i, (label, val) in enumerate(metrics):
        _metric_row(ws, 5 + i, 1, label, val, bold_val=(i == 5), idx=i)
    add_pnl_conditional_formatting(ws, "B", 8, 10)


def _write_stats_panel(ws, n):
    """Write Trade Statistics panel at D4:E10."""
    _panel_header(ws, 4, 4, "TRADE STATISTICS", COLOR_GREEN)
    stats = [
        ("Total Trades",    f'=COUNTIF(Trade_Log!N$2:N${n},"<>")',        "#,##0"),
        ("Win Rate",        "=IF(E5=0,0,E7/E5)",                          "0.0%"),
        ("Wins",            f'=COUNTIF(Trade_Log!S$2:S${n},"Win")',        "#,##0"),
        ("Losses",          f'=COUNTIF(Trade_Log!S$2:S${n},"Loss")',       "#,##0"),
        ("Break Even",      f'=COUNTIF(Trade_Log!S$2:S${n},"Break Even")', "#,##0"),
        ("Avg Hold (days)",
         f'=IFERROR(SUMPRODUCT((Trade_Log!N$2:N${n}<>"")*1*(Trade_Log!M$2:M${n}-Trade_Log!A$2:A${n}))/COUNTIF(Trade_Log!N$2:N${n},"<>"),0)',
         "0.0"),
    ]
    for i, (label, formula, fmt) in enumerate(stats):
        _metric_row(ws, 5 + i, 4, label, formula, num_fmt=fmt, idx=i)
    add_pnl_conditional_formatting(ws, "E", 6, 6)


def _write_performance_panel(ws, n):
    """Write Performance panel at G4:H10."""
    _panel_header(ws, 4, 7, "PERFORMANCE", "CE9178")
    perf = [
        ("Profit Factor",
         f'=IFERROR(SUMIF(Trade_Log!S$2:S${n},"Win",Trade_Log!Q$2:Q${n})/ABS(SUMIF(Trade_Log!S$2:S${n},"Loss",Trade_Log!Q$2:Q${n})),0)',
         "0.00"),
        ("Avg Win",
         f'=IFERROR(AVERAGEIF(Trade_Log!S$2:S${n},"Win",Trade_Log!Q$2:Q${n}),0)',
         "$#,##0.00"),
        ("Avg Loss",
         f'=IFERROR(AVERAGEIF(Trade_Log!S$2:S${n},"Loss",Trade_Log!Q$2:Q${n}),0)',
         "$#,##0.00"),
        ("Largest Win",
         f'=IFERROR(MAXIFS(Trade_Log!Q$2:Q${n},Trade_Log!S$2:S${n},"Win"),0)',
         "$#,##0.00"),
        ("Largest Loss",
         f'=IFERROR(MINIFS(Trade_Log!Q$2:Q${n},Trade_Log!S$2:S${n},"Loss"),0)',
         "$#,##0.00"),
        ("Expectancy",
         "=IF(E5=0,0,B10/E5)",
         "$#,##0.00"),
    ]
    for i, (label, formula, fmt) in enumerate(perf):
        _metric_row(ws, 5 + i, 7, label, formula, num_fmt=fmt, idx=i)
    add_pnl_conditional_formatting(ws, "H", 6, 10)


# ─── Equity Curve ────────────────────────────────────────────────────────────

def _compute_equity_curve(journal_data):
    """Compute equity curve data from closed trades.

    Returns a list of (date_label, cumulative_pnl) tuples including a $0
    baseline point before the first trade to guarantee a visible line.
    Returns empty list if no closed trades exist.
    """
    import logging
    from collections import defaultdict
    from datetime import timedelta

    log = logging.getLogger("journal")

    daily_pnl: dict = defaultdict(float)
    for row in journal_data[1:]:
        close_date, closing_pnl = row[12], row[14]
        if close_date is not None and closing_pnl is not None:
            daily_pnl[close_date] += closing_pnl

    if not daily_pnl:
        log.warning("No closed trades — equity chart will be empty")
        return []

    dates = sorted(daily_pnl.keys())
    baseline = dates[0] - timedelta(days=1)

    # Build (label, cumulative_value) pairs
    points = [(baseline.strftime("%Y-%m-%d"), 0.0)]
    cumulative = 0.0
    for dt in dates:
        cumulative += daily_pnl[dt]
        points.append((dt.strftime("%Y-%m-%d"), round(cumulative, 2)))

    log.info("Equity curve: %d points, final P&L: $%.2f", len(points), cumulative)
    return points


def _build_equity_chart(ws, equity_points):
    """Build equity curve chart with data embedded directly in the chart XML.

    Writes cell data AND populates the chart's numCache/strCache so Excel
    doesn't need to resolve cell references — the chart renders immediately.
    """
    if not equity_points:
        return

    eq = _EQ_COL
    num_pts = len(equity_points)
    last_row = 1 + num_pts

    # Write data to helper columns (AA-AB) as backup
    ws.cell(row=1, column=eq, value="Date")
    ws.cell(row=1, column=eq + 1, value="Cumulative P&L")
    for i, (label, val) in enumerate(equity_points):
        r = 2 + i
        ws.cell(row=r, column=eq, value=label)
        ws.cell(row=r, column=eq + 1, value=val)
        ws.cell(row=r, column=eq + 1).number_format = "$#,##0.00"

    # Build chart
    chart = LineChart()
    chart.style = 36
    chart.width = _CHART_WIDTH
    chart.height = _CHART_HEIGHT
    chart.legend = None
    chart.title = "EQUITY CURVE"

    # Add data via cell references
    data_ref = Reference(ws, min_col=eq + 1, min_row=1, max_row=last_row)
    chart.add_data(data_ref, titles_from_data=True)
    cat_ref = Reference(ws, min_col=eq, min_row=2, max_row=last_row)
    chart.set_categories(cat_ref)

    # Populate numCache on the series so chart renders without Excel
    # needing to resolve cell references (critical for openpyxl-generated files)
    series = chart.series[0]
    _populate_series_cache(series, equity_points)

    # Style the line
    series.graphicalProperties.line.solidFill = COLOR_BLUE
    series.graphicalProperties.line.width = 28000
    series.smooth = True
    series.marker = _make_marker()

    # Axes — explicitly set positions (bottom for x, left for y)
    chart.x_axis.title = None
    chart.x_axis.delete = False
    chart.x_axis.axPos = "b"
    chart.y_axis.title = None
    chart.y_axis.delete = False
    chart.y_axis.axPos = "l"
    chart.y_axis.numFmt = "$#,##0"

    ws.add_chart(chart, _CHART_ANCHOR)


def _populate_series_cache(series, equity_points):
    """Embed cached values directly in the chart XML.

    This ensures the chart line renders even if Excel doesn't immediately
    evaluate cell references (common with openpyxl-generated files).
    """
    from openpyxl.chart.data_source import NumData, NumVal, StrData, StrVal, StrRef

    num_pts = len(equity_points)

    # Value cache (cumulative P&L numbers)
    val_cache = NumData(ptCount=num_pts)
    val_cache.pt = [
        NumVal(idx=i, v=str(val))
        for i, (_, val) in enumerate(equity_points)
    ]
    series.val.numRef.numCache = val_cache

    # Category cache (date labels as strings)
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
    series.cat.numRef = None  # Clear numRef in favor of strRef


def _make_marker():
    """Create a visible circle marker for chart data points."""
    from openpyxl.chart.marker import Marker
    m = Marker(symbol="circle", size=8)
    m.graphicalProperties.solidFill = COLOR_BLUE
    m.graphicalProperties.line.solidFill = COLOR_BLUE
    return m


# ─── Layout ──────────────────────────────────────────────────────────────────

def _apply_layout(ws):
    """Apply column widths, row heights, dark fill, hide gridlines & helper cols."""
    # Hide Excel gridlines — entire sheet becomes a clean dark canvas
    ws.sheet_view.showGridLines = False

    # Panel row heights
    ws.row_dimensions[4].height = 28
    for r in range(5, 11):
        ws.row_dimensions[r].height = 24
    ws.row_dimensions[11].height = 8

    # Column widths — main panels
    for letter, width in _COL_WIDTHS.items():
        ws.column_dimensions[letter].width = width
    # Filler columns — pad out to fill the screen with dark background
    for col_num in range(9, _FILL_COLS + 1):
        ws.column_dimensions[get_column_letter(col_num)].width = 8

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
    """Build the Dashboard sheet with summary metrics, analytics, and chart."""
    ws = wb.create_sheet("Dashboard")

    _write_title(ws)
    _write_account_panel(ws, account_data)
    _write_stats_panel(ws, n)
    _write_performance_panel(ws, n)
    equity_points = _compute_equity_curve(journal_data)
    _build_equity_chart(ws, equity_points)
    _apply_layout(ws)
