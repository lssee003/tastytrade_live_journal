"""FIFO matching: the numbers a port to another language must reproduce exactly."""

import unittest
from datetime import datetime, timezone
from decimal import Decimal
from types import SimpleNamespace

from app.trades.journal import build_trades, extract_open_symbols

CEG_CALL = "CEG   260320C00370000"


def fill(sub, sym, qty, price, day, hour=10, occ=None):
    """A tastytrade Transaction as far as build_trades reads it."""
    when = datetime(2026, 3, day, hour, tzinfo=timezone.utc)
    return SimpleNamespace(
        transaction_date=when.date(), executed_at=when,
        instrument_type=SimpleNamespace(value="Equity Option" if occ else "Equity"),
        symbol=occ or sym, underlying_symbol=sym, transaction_sub_type=sub,
        quantity=Decimal(qty), price=None if price is None else Decimal(str(price)),
    )


class FifoTest(unittest.TestCase):
    def test_long_round_trip(self):
        [t] = build_trades([fill("Buy to Open", "AAPL", 100, 10, 2),
                            fill("Sell to Close", "AAPL", 100, 12, 5)])
        self.assertEqual((t.qty, t.entry_price, t.close_price, t.pnl), (100, 10, 12, 200))
        self.assertEqual((t.entry_date, t.close_date), (datetime(2026, 3, 2), datetime(2026, 3, 5)))
        self.assertEqual(t.key, "2026-03-02|AAPL")

    def test_partial_close_leaves_open_remainder_with_same_key(self):
        trades = build_trades([fill("Buy to Open", "AAPL", 100, 10, 2),
                               fill("Sell to Close", "AAPL", 40, 11, 3)])
        closed = next(t for t in trades if not t.is_open)
        still_open = next(t for t in trades if t.is_open)
        self.assertEqual((closed.qty, closed.pnl), (40, 40))
        self.assertEqual(still_open.qty, 60)
        self.assertEqual(closed.key, still_open.key)
        self.assertEqual(extract_open_symbols(trades), ["AAPL"])

    def test_same_day_fills_are_averaged(self):
        [t] = build_trades([fill("Buy to Open", "AAPL", 50, 10, 2, hour=10),
                            fill("Buy to Open", "AAPL", 50, 12, 2, hour=11)])
        self.assertEqual((t.qty, t.entry_price), (100, 11))

    def test_fifo_closes_oldest_entry_first(self):
        trades = build_trades([fill("Buy to Open", "AAPL", 10, 10, 2),
                               fill("Buy to Open", "AAPL", 10, 20, 3),
                               fill("Sell to Close", "AAPL", 10, 15, 4)])
        closed = next(t for t in trades if not t.is_open)
        self.assertEqual((closed.entry_price, closed.pnl), (10, 50))
        self.assertEqual(next(t for t in trades if t.is_open).entry_price, 20)

    def test_short_has_negative_qty(self):
        [t] = build_trades([fill("Sell to Open", "TSLA", 10, 50, 2),
                            fill("Buy to Close", "TSLA", 10, 45, 4)])
        self.assertEqual((t.qty, t.pnl), (-10, 50))

    def test_option_contract_fields_and_100x_multiplier(self):
        [t] = build_trades([fill("Buy to Open", "CEG", 2, 5, 2, occ=CEG_CALL),
                            fill("Sell to Close", "CEG", 2, 7.5, 6, occ=CEG_CALL)])
        self.assertEqual((t.ticker, t.option, t.dte), ("CEG", "Call $370.00", 18))
        self.assertEqual(t.expiry, datetime(2026, 3, 20))
        self.assertEqual(t.pnl, 500)
        self.assertEqual(t.key, "2026-03-02|CEG|Call $370.00")

    def test_open_options_are_not_priced_by_yfinance(self):
        trades = build_trades([fill("Buy to Open", "CEG", 1, 5, 2, occ=CEG_CALL)])
        self.assertEqual(extract_open_symbols(trades), [])

    def test_exercise_settles_long_option_at_zero(self):
        [t] = build_trades([fill("Buy to Open", "CEG", 1, 3, 2, occ=CEG_CALL),
                            fill("Exercise", "CEG", 1, None, 10, occ=CEG_CALL)])
        self.assertEqual((t.close_price, t.pnl, t.settlement), (0, -300, "exercised"))

    def test_assignment_settles_short_option_at_zero(self):
        [t] = build_trades([fill("Sell to Open", "CEG", 1, 2, 2, occ=CEG_CALL),
                            fill("Assignment", "CEG", 1, None, 10, occ=CEG_CALL)])
        self.assertEqual((t.qty, t.pnl, t.settlement), (-1, 200, "assigned"))

    def test_start_date_drops_earlier_fills(self):
        trades = build_trades([fill("Buy to Open", "AAPL", 10, 10, 1),
                               fill("Sell to Close", "AAPL", 10, 12, 3),
                               fill("Buy to Open", "MSFT", 5, 100, 3)],
                              start_date="2026-03-02")
        # AAPL's close has no opening fill left to match, so it vanishes
        self.assertEqual([t.ticker for t in trades], ["MSFT"])

    def test_newest_entry_first(self):
        trades = build_trades([fill("Buy to Open", "AAPL", 1, 10, 2),
                               fill("Buy to Open", "MSFT", 1, 10, 4),
                               fill("Buy to Open", "NVDA", 1, 10, 3)])
        self.assertEqual([t.ticker for t in trades], ["MSFT", "NVDA", "AAPL"])


if __name__ == "__main__":
    unittest.main()
