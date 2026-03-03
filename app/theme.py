"""Bloomberg Terminal dark theme constants and styling helpers."""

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
