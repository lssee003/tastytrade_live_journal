"""Positions sheet builder."""

from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from app.workbook.theme import TEXT_HEADER, TEXT_MUTED, apply_dark_theme, add_pnl_conditional_formatting, format_as_of


def build_positions_sheet(wb, open_symbols: list[str], n: int, market_data: dict = None,
                          stop_orders: dict = None, prices_as_of: str | None = None):
    """Build the Positions sheet. n = last Trade_Log data row."""
    ws = wb.create_sheet("Positions")
    stop_orders = stop_orders or {}
    headers = [
        "Symbol", "Net Qty", "Avg Entry", "Current Price", "Market Value",
        "Cost Basis", "Unrealized P&L", "Unrealized %", "Realized P&L", "Total P&L",
        "Stop Loss", "$ At Risk",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)

    for i, sym in enumerate(open_symbols, 2):
        r = i
        ws.cell(row=r, column=1, value=sym)
        ws.cell(row=r, column=2,
                value=f'=SUMPRODUCT((Trade_Log!B$2:B${n}=A{r})*(Trade_Log!O$2:O${n}="")*Trade_Log!D$2:D${n})')
        ws.cell(row=r, column=3,
                value=(f'=IF(B{r}=0,0,SUMPRODUCT((Trade_Log!B$2:B${n}=A{r})'
                       f'*(Trade_Log!O$2:O${n}="")*Trade_Log!C$2:C${n}'
                       f'*Trade_Log!D$2:D${n})/B{r})'))
        price = market_data.get(sym, {}).get("price", 0) if market_data else 0
        ws.cell(row=r, column=4, value=price)
        ws.cell(row=r, column=5, value=f"=B{r}*D{r}")
        ws.cell(row=r, column=6, value=f"=B{r}*C{r}")
        ws.cell(row=r, column=7, value=f"=E{r}-F{r}")
        ws.cell(row=r, column=8, value=f"=IF(F{r}=0,0,G{r}/F{r})")
        ws.cell(row=r, column=8).number_format = "0.00%"
        ws.cell(row=r, column=9,
                value=f"=SUMPRODUCT((Trade_Log!B$2:B${n}=A{r})*Trade_Log!R$2:R${n})")
        ws.cell(row=r, column=10, value=f"=G{r}+I{r}")
        stop_price = stop_orders.get(sym)
        ws.cell(row=r, column=11, value=stop_price if stop_price else "—")
        # $ At Risk = (Stop - Current Price) × Qty  (negative = loss if stopped out)
        if stop_price:
            ws.cell(row=r, column=12, value=f"=(K{r}-D{r})*B{r}")
        else:
            ws.cell(row=r, column=12, value="—")

    last_data = 1 + len(open_symbols)

    for r in range(2, last_data + 1):
        for col in (3, 4, 5, 6, 7, 9, 10):
            ws.cell(row=r, column=col).number_format = "#,##0.00"
        if stop_orders.get(open_symbols[r - 2]):
            ws.cell(row=r, column=11).number_format = "#,##0.00"
            ws.cell(row=r, column=12).number_format = "#,##0.00"

    # Totals row
    tr = last_data + 1
    ws.cell(row=tr, column=1, value="TOTAL")
    ws.cell(row=tr, column=1).font = Font(name="Consolas", size=11, color=TEXT_HEADER, bold=True)
    for col in (5, 6, 7, 9, 10):
        cl = get_column_letter(col)
        ws.cell(row=tr, column=col, value=f"=SUM({cl}2:{cl}{last_data})")
        ws.cell(row=tr, column=col).number_format = "#,##0.00"

    col_widths = {
        "A": 10, "B": 10, "C": 14, "D": 16, "E": 16,
        "F": 14, "G": 18, "H": 14, "I": 14, "J": 14,
        "K": 12, "L": 14,
    }
    apply_dark_theme(ws, num_cols=12, data_end=tr, col_widths=col_widths)

    for col in range(1, 13):
        ws.cell(row=tr, column=col).font = Font(
            name="Consolas", size=11, color=TEXT_HEADER, bold=True
        )

    for cl in ("G", "I", "J", "L"):
        add_pnl_conditional_formatting(ws, cl, 2, tr)

    # Prices are a snapshot from the last full refresh, not live quotes
    stamp = ws.cell(row=tr + 2, column=1,
                    value=f"Prices as of {format_as_of(prices_as_of)}  ·  updated on fills, reconnects and 05:15 daily")
    stamp.font = Font(name="Consolas", size=9, color=TEXT_MUTED, italic=True)
