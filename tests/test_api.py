"""Live stop detection from the raw orders/live response."""

import unittest
from types import SimpleNamespace as NS
from unittest import mock

from app.broker.api import fetch_stop_orders


def order(symbol, status="Live", kind="Stop", trigger="10.0", tif="GTC", price=None,
          action="Sell to Close"):
    return {"underlying-symbol": symbol, "status": status, "order-type": kind,
            "stop-trigger": trigger, "time-in-force": tif, "price": price,
            "legs": [{"action": action}]}


async def stops(*orders):
    session = NS(_get=mock.AsyncMock(return_value={"items": list(orders)}))
    return await fetch_stop_orders(session, NS(account_number="X"))


class FetchStopOrdersTest(unittest.IsolatedAsyncioTestCase):
    async def test_overnight_entry_does_not_hide_the_stop(self):
        found = await stops(
            order("XYZ", status="Filled", kind="Limit", trigger=None, tif="Ext Overnight"),
            order("XYZ", status="Received", trigger="95.5"))
        self.assertEqual(found, {"XYZ": 95.5})

    async def test_working_statuses_count(self):
        for status in ("Received", "Routed", "In Flight", "Live", "Replace Requested"):
            self.assertEqual(await stops(order("XYZ", status)), {"XYZ": 10.0}, status)

    async def test_dead_or_dormant_stops_do_not(self):
        for status in ("Rejected", "Cancelled", "Filled", "Expired", "Removed",
                       "Cancel Requested", "Contingent"):
            self.assertEqual(await stops(order("XYZ", status)), {}, status)

    async def test_only_stop_types_and_highest_wins(self):
        found = await stops(order("A", trigger="9"), order("A", kind="Stop Limit", trigger="11"),
                            order("B", kind="Limit", trigger=None, price="1000"))
        self.assertEqual(found, {"A": 11.0})

    async def test_stop_that_opens_a_position_is_not_a_stop_loss(self):
        found = await stops(
            order("A", trigger="9"), order("A", trigger="12", action="Buy to Open"),   # adding on a breakout
            order("B", trigger="20", action="Buy to Open"),                            # not held yet
            order("C", trigger="30", action="Sell to Open"),
            order("D", trigger="40", action="Buy to Close"))                           # covers a short
        self.assertEqual(found, {"A": 9.0, "D": 40.0})

    async def test_api_error_is_logged_not_raised(self):
        session = NS(_get=mock.AsyncMock(side_effect=RuntimeError("down")))
        with self.assertLogs("journal", "WARNING"):
            self.assertEqual(await fetch_stop_orders(session, NS(account_number="X")), {})


if __name__ == "__main__":
    unittest.main()
