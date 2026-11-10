"""Performance math over Trades."""

import unittest
from datetime import date, datetime, timedelta

from app import metrics
from app.models import Trade


def closed(pnl, day, month=3):
    d = datetime(2026, month, day)
    return Trade(entry_date=d, ticker="X", entry_price=10, qty=1,
                 close_date=d, close_price=10, pnl=pnl)


class MetricsTest(unittest.TestCase):
    def test_kpis(self):
        k = metrics.kpis([closed(100, 2), closed(-50, 3), closed(200, 4), closed(0, 5),
                          Trade(entry_date=datetime(2026, 3, 6), ticker="OPEN", entry_price=1, qty=1)])
        self.assertEqual((k["total_pnl"], k["trades"], k["wins"], k["losses"], k["breakeven"]),
                         (250, 4, 2, 1, 1))
        self.assertEqual((k["win_rate"], k["profit_factor"], k["payoff"]), (0.5, 6, 3))

    def test_streaks_follow_closing_date(self):
        trades = [closed(p, d) for p, d in ((1, 2), (1, 3), (-1, 4), (-1, 5), (-1, 6), (1, 7))]
        self.assertEqual(metrics.streaks(trades[::-1]), {"current": 1, "max_win": 2, "max_loss": 3})

    def test_equity_curve_and_drawdown(self):
        points = metrics.equity_curve([closed(100, 2), closed(-300, 3), closed(50, 4)])
        self.assertEqual(points, [("01 Mar", 0.0), ("02 Mar", 100), ("03 Mar", -200), ("04 Mar", -150)])
        dd = metrics.drawdown(points, 1000)
        self.assertEqual((dd["max"], dd["current"]), (300, 250))
        self.assertAlmostEqual(dd["max_pct"], 300 / 1100)

    def test_monthly_pnl(self):
        self.assertEqual(metrics.monthly_pnl([closed(100, 2), closed(-30, 9), closed(5, 1, month=4)]),
                         [("Mar 26", 70), ("Apr 26", 5)])

    def test_ratios_wait_for_enough_days(self):
        start = (date.today() - timedelta(days=3)).isoformat()
        r = metrics.risk_adjusted([closed(100, 2)], 10_000, start)
        self.assertIsNone(r["sharpe"])


if __name__ == "__main__":
    unittest.main()
