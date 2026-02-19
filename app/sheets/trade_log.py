"""Trade_Log sheet builder."""

from app.theme import apply_dark_theme, add_pnl_conditional_formatting


def build_trade_log_sheet(wb, journal_data: list[list]) -> int:
    """Build the Trade_Log sheet. Returns last data row number (n)."""
    ws = wb.active
    ws.title = "Trade_Log"

    original_headers = journal_data[0]
    extended = original_headers + ["Realized P&L", "Cumulative P&L", "Win/Loss", "% Return"]
    for c, h in enumerate(extended, 1):
        ws.cell(row=1, column=c, value=h)

    data_rows = journal_data[1:]
    n = 1 + len(data_rows)
    for i, row_data in enumerate(data_rows):
        r = i + 2

        for c, val in enumerate(row_data, 1):
            ws.cell(row=r, column=c, value=val)

        # Q: Realized P&L (100x multiplier for options)
        ws.cell(row=r, column=17, value=f'=IF(N{r}="",0,(N{r}-C{r})*D{r}*IF(E{r}<>"",100,1))')
        # R: Cumulative P&L
        ws.cell(row=r, column=18, value=f"=SUMPRODUCT((A$2:A${n}>=A{r})*Q$2:Q${n})")
        # S: Win/Loss
        ws.cell(row=r, column=19,
                value=f'=IF(N{r}="","Open",IF(Q{r}>0,"Win",IF(Q{r}<0,"Loss","Break Even")))')
        # T: % Return
        ws.cell(row=r, column=20, value=f'=IF(N{r}="","",Q{r}/ABS(C{r}*D{r}*IF(E{r}<>"",100,1)))')
        ws.cell(row=r, column=20).number_format = "0.00%"

    for r in range(2, n + 1):
        for col in (3, 8, 14, 15, 17, 18):
            ws.cell(row=r, column=col).number_format = "#,##0.00"
        ws.cell(row=r, column=1).number_format = "YYYY-MM-DD"
        ws.cell(row=r, column=7).number_format = "YYYY-MM-DD"
        ws.cell(row=r, column=13).number_format = "YYYY-MM-DD"

    col_widths = {
        "A": 12, "B": 8, "C": 10, "D": 7, "E": 14, "F": 6, "G": 12,
        "H": 9, "I": 18, "J": 24, "K": 5, "L": 24, "M": 14, "N": 10,
        "O": 14, "P": 24, "Q": 14, "R": 16, "S": 12, "T": 10,
    }
    apply_dark_theme(ws, num_cols=20, data_end=n, col_widths=col_widths)

    for col_letter in ("O", "Q", "R"):
        add_pnl_conditional_formatting(ws, col_letter, 2, n)

    return n
