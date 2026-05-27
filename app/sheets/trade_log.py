"""Trade_Log sheet builder."""

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill

from app.theme import apply_dark_theme, add_pnl_conditional_formatting


def build_trade_log_sheet(wb, journal_data: list[list], manual_data: dict | None = None, stop_orders: dict | None = None) -> int:
    """Build the Trade_Log sheet. Returns last data row number (n)."""
    ws = wb.active
    ws.title = "Trade_Log"

    # Insert "Max Loss" column (I) between SL and Strategy
    original_headers = journal_data[0]
    headers = original_headers[:8] + ["Max Loss"] + original_headers[8:]
    extended = headers + ["Realized P&L", "Cumulative P&L", "Win/Loss", "% Return"]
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

        # Restore user-entered manual columns (SL H, Strategy J, Rationale K, Star L, Notes M)
        is_open = row_data[12] is None  # no closing date
        if manual_data:
            key = (row_data[0], row_data[1], row_data[2], row_data[4])  # Date, Ticker, Entry, Option
            saved = manual_data.get(key)
            if saved:
                for col, val in zip((8, 10, 11, 12, 13, 17), saved):
                    if col == 8 and not is_open:
                        continue  # never restore SL for closed positions
                    if val is not None:
                        ws.cell(row=r, column=col, value=val)

        # Auto-fill SL (col H) from live stop orders for open positions
        if is_open and stop_orders:
            ticker = row_data[1]
            stop_price = stop_orders.get(ticker)
            if stop_price is not None:
                ws.cell(row=r, column=8, value=stop_price)

        # R: Realized P&L (100x multiplier for options)
        ws.cell(row=r, column=18, value=f'=IF(O{r}="",0,(O{r}-C{r})*D{r}*IF(E{r}<>"",100,1))')
        # S: Cumulative P&L (sum all closed P&L up to and including this row's date)
        ws.cell(row=r, column=19, value=f"=SUMPRODUCT((A$2:A${n}<=A{r})*R$2:R${n})")
        # T: Win/Loss
        ws.cell(row=r, column=20,
                value=f'=IF(O{r}="","Open",IF(R{r}>0,"Win",IF(R{r}<0,"Loss","Break Even")))')
        # U: % Return
        ws.cell(row=r, column=21, value=f'=IF(O{r}="","",R{r}/ABS(C{r}*D{r}*IF(E{r}<>"",100,1)))')
        ws.cell(row=r, column=21).number_format = "0.00%"

    for r in range(2, n + 1):
        for col in (3, 8, 9, 15, 16, 18, 19):
            ws.cell(row=r, column=col).number_format = "#,##0.00"
        ws.cell(row=r, column=1).number_format = "YYYY-MM-DD"
        ws.cell(row=r, column=7).number_format = "YYYY-MM-DD"
        ws.cell(row=r, column=14).number_format = "YYYY-MM-DD"

    col_widths = {
        "A": 12, "B": 8, "C": 10, "D": 7, "E": 14, "F": 6, "G": 12,
        "H": 9, "I": 12, "J": 18, "K": 40, "L": 5, "M": 24, "N": 14, "O": 10,
        "P": 14, "Q": 24, "R": 14, "S": 16, "T": 12, "U": 10,
    }
    apply_dark_theme(ws, num_cols=21, data_end=n, col_widths=col_widths)

    if n >= 2:
        for col_letter in ("I", "P", "R", "S"):
            add_pnl_conditional_formatting(ws, col_letter, 2, n)

    # Red warning on empty SL cells for open positions (no closing date in N)
    if n >= 2:
        ws.conditional_formatting.add(
            f"H2:H{n}",
            FormulaRule(
                formula=['AND($H2="",$N2="")'],
                fill=PatternFill("solid", fgColor="8B0000"),
                font=Font(name="Consolas", size=11, color="FFFFFF", bold=True),
            ),
        )

    return n
