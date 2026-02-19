"""Market_Data sheet builder."""

from datetime import datetime

from app.theme import apply_dark_theme


def build_market_data_sheet(wb, market_data: dict):
    """Build the Market_Data sheet with raw yfinance values."""
    ws = wb.create_sheet("Market_Data")
    headers = [
        "Symbol", "Company Name", "Current Price", "Volume",
        "Previous Close", "Day High", "Day Low", "Last Updated",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for i, sym in enumerate(sorted(market_data), 2):
        d = market_data[sym]
        ws.cell(row=i, column=1, value=sym)
        ws.cell(row=i, column=2, value=d["name"])
        ws.cell(row=i, column=3, value=d["price"])
        ws.cell(row=i, column=4, value=d["volume"])
        ws.cell(row=i, column=5, value=d["prev_close"])
        ws.cell(row=i, column=6, value=d["day_high"])
        ws.cell(row=i, column=7, value=d["day_low"])
        ws.cell(row=i, column=8, value=now_str)

    last = 1 + len(market_data)
    for r in range(2, last + 1):
        for col in (3, 5, 6, 7):
            ws.cell(row=r, column=col).number_format = "#,##0.00"
        ws.cell(row=r, column=4).number_format = "#,##0"

    col_widths = {
        "A": 10, "B": 22, "C": 14, "D": 14,
        "E": 14, "F": 12, "G": 12, "H": 20,
    }
    apply_dark_theme(ws, num_cols=8, data_end=last, col_widths=col_widths)
