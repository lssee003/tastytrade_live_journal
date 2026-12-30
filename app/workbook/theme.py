"""Bloomberg Terminal dark theme constants and styling helpers."""

from datetime import datetime

from openpyxl.chart.axis import ChartLines
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.drawing.text import (
    CharacterProperties, Font as DrawingFont, Paragraph, ParagraphProperties,
    RegularTextRun,
)
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ─── Colors ──────────────────────────────────────────────────────────────────
BG_PRIMARY = "1B1B1E"
BG_ALT = "2D2D30"
BG_HEADER = "3C3C3F"
TEXT_PRIMARY = "D4D4D4"
TEXT_HEADER = "FFFFFF"
COLOR_GREEN = "4EC9B0"
COLOR_RED = "F44747"
COLOR_BLUE = "569CD6"
COLOR_GOLD = "DCDCAA"
COLOR_ORANGE = "CE9178"
COLOR_PURPLE = "C586C0"
TEXT_MUTED = "8A8A8E"
GRID_COLOR = "2A2A2D"
BORDER_COLOR = "3C3C3F"

# ─── Fonts ───────────────────────────────────────────────────────────────────
FONT_BODY = Font(name="Consolas", size=11, color=TEXT_PRIMARY)
FONT_HEADER = Font(name="Consolas", size=12, color=TEXT_HEADER, bold=True)
FONT_TITLE = Font(name="Consolas", size=16, color=TEXT_HEADER, bold=True)

# ─── Row Heights ─────────────────────────────────────────────────────────────
ROW_HEIGHT_DATA = 22
ROW_HEIGHT_HEADER = 28

# ─── Fills & Borders ────────────────────────────────────────────────────────
FILL_PRIMARY = PatternFill("solid", fgColor=BG_PRIMARY)
FILL_ALT = PatternFill("solid", fgColor=BG_ALT)
FILL_HEADER = PatternFill("solid", fgColor=BG_HEADER)
THIN_BORDER = Border(
    left=Side("thin", BORDER_COLOR),
    right=Side("thin", BORDER_COLOR),
    top=Side("thin", BORDER_COLOR),
    bottom=Side("thin", BORDER_COLOR),
)


def cf_fill(hex_color: str) -> PatternFill:
    """Solid fill for conditional formats — Excel reads bgColor there, so set both."""
    return PatternFill("solid", fgColor=hex_color, bgColor=hex_color)


def format_as_of(fetched_at: str | None) -> str:
    """'2026-12-22T16:00:05' → 'Tue 22 Dec 2026  16:00' (raw text if unparseable)."""
    if not fetched_at:
        return "unknown"
    try:
        return datetime.fromisoformat(fetched_at).strftime("%a %d %b %Y  %H:%M")
    except ValueError:
        return fetched_at


def apply_dark_theme(ws, header_row=1, data_start=2, data_end=None, num_cols=None,
                     col_widths: dict[str, float] | None = None):
    """Apply Bloomberg Terminal dark styling to a worksheet."""
    if data_end is None:
        data_end = ws.max_row
    if num_cols is None:
        num_cols = ws.max_column

    # Header row
    ws.row_dimensions[header_row].height = ROW_HEIGHT_HEADER
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=header_row, column=col)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Data rows with alternating fills
    for row in range(data_start, data_end + 1):
        ws.row_dimensions[row].height = ROW_HEIGHT_DATA
        fill = FILL_PRIMARY if (row - data_start) % 2 == 0 else FILL_ALT
        for col in range(1, num_cols + 1):
            cell = ws.cell(row=row, column=col)
            cell.font = FONT_BODY
            cell.fill = fill
            cell.border = THIN_BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")

    # Column widths
    if col_widths:
        for letter, w in col_widths.items():
            ws.column_dimensions[letter].width = w
    else:
        for col in range(1, num_cols + 1):
            max_len = 0
            for row in range(1, data_end + 1):
                val = ws.cell(row=row, column=col).value
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[get_column_letter(col)].width = min(max(max_len + 3, 10), 30)

    # Hide gridlines, freeze top row & set tab color
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = f"A{data_start}"
    ws.sheet_properties.tabColor = COLOR_BLUE


def add_pnl_conditional_formatting(ws, col_letter: str, start_row: int, end_row: int):
    """Green font for positive values, red font for negative values."""
    green = Font(name="Consolas", size=11, color=COLOR_GREEN)
    red = Font(name="Consolas", size=11, color=COLOR_RED)
    rng = f"{col_letter}{start_row}:{col_letter}{end_row}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0"], font=green))
    ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], font=red))


# ─── Charts ──────────────────────────────────────────────────────────────────

def _char_props(color: str, size: int, bold: bool = False) -> CharacterProperties:
    """Drawing-layer font (size in 1/100 pt) used for chart text."""
    return CharacterProperties(sz=size, b=bold, solidFill=color,
                               latin=DrawingFont(typeface="Consolas"))


def chart_text(color: str = TEXT_MUTED, size: int = 900) -> RichText:
    """RichText block for axis / data-label text."""
    cp = _char_props(color, size)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def style_dark_chart(chart, title: str):
    """Restyle an openpyxl chart to sit seamlessly on the dark sheet."""
    chart.roundedCorners = False
    chart.legend = None
    chart.visible_cells_only = False   # helper columns are hidden
    chart.graphical_properties = GraphicalProperties(
        solidFill=BG_PRIMARY, ln=LineProperties(solidFill=BORDER_COLOR))
    chart.plot_area.graphicalProperties = GraphicalProperties(
        solidFill=BG_PRIMARY, ln=LineProperties(noFill=True))

    cp = _char_props(TEXT_HEADER, 1100, bold=True)
    chart.title = Title(
        tx=Text(rich=RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp),
                                           r=[RegularTextRun(rPr=cp, t=title)])])),
        overlay=False,
    )

    for axis in (chart.x_axis, chart.y_axis):
        axis.delete = False
        axis.title = None
        axis.txPr = chart_text()
        axis.spPr = GraphicalProperties(ln=LineProperties(solidFill=BORDER_COLOR))
    chart.x_axis.axPos = "b"          # openpyxl defaults to "l" → zero-width plot
    chart.y_axis.axPos = "l"
    chart.x_axis.tickLblPos = "low"   # keep labels at the bottom when values go negative
    chart.x_axis.majorGridlines = None
    chart.y_axis.majorGridlines = ChartLines(
        spPr=GraphicalProperties(ln=LineProperties(solidFill=GRID_COLOR)))


def place_chart(ws, chart, first_col: int, first_row: int, last_col: int, last_row: int):
    """Anchor a chart so it exactly fills a cell box (1-based, inclusive)."""
    chart.anchor = TwoCellAnchor(
        _from=AnchorMarker(col=first_col - 1, row=first_row - 1),
        to=AnchorMarker(col=last_col, row=last_row),
    )
    ws.add_chart(chart)


def fit_to_page(ws, landscape: bool = True, one_page: bool = False):
    """Print/PDF the sheet one page wide (optionally one page tall), landscape."""
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1 if one_page else 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.4
