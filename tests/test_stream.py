"""Streaming listener: which order events refresh, debouncing, sleep detection."""

import asyncio
import unittest
from types import SimpleNamespace as NS
from unittest import mock

from tastytrade.order import OrderStatus, OrderType

from app import stream
from app.stream import FULL, STOPS, Refresher, classify


def order(order_type=OrderType.LIMIT, status=OrderStatus.LIVE, fills=None):
    return NS(order_type=order_type, status=status, legs=[NS(fills=fills)])


class ClassifyTest(unittest.TestCase):
    def test_fill_is_full_refresh(self):
        self.assertEqual(classify(order(status=OrderStatus.FILLED, fills=[object()])), FULL)

    def test_partial_fill_still_live_is_full_refresh(self):
        self.assertEqual(classify(order(status=OrderStatus.LIVE, fills=[object()])), FULL)

    def test_triggered_stop_is_full_refresh(self):
        o = order(OrderType.STOP, OrderStatus.FILLED, fills=[object()])
        self.assertEqual(classify(o), FULL)

    def test_stop_placed_moved_or_removed(self):
        for status in (OrderStatus.LIVE, OrderStatus.CANCELLED, OrderStatus.REMOVED):
            for kind in (OrderType.STOP, OrderType.STOP_LIMIT):
                self.assertEqual(classify(order(kind, status)), STOPS, (kind, status))

    def test_interim_and_unfilled_events_ignored(self):
        self.assertIsNone(classify(order(OrderType.STOP, OrderStatus.RECEIVED)))
        self.assertIsNone(classify(order(OrderType.STOP, OrderStatus.ROUTED)))
        self.assertIsNone(classify(order(OrderType.LIMIT, OrderStatus.LIVE)))
        self.assertIsNone(classify(order(OrderType.LIMIT, OrderStatus.CANCELLED, fills=[])))


class RefresherTest(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self):
        self.calls = []

        async def full():
            self.calls.append(FULL)

        async def stops():
            self.calls.append(STOPS)

        self.refresher = Refresher(full, stops, debounce=0.05)
        self.task = asyncio.create_task(self.refresher.run())

    async def asyncTearDown(self):
        self.task.cancel()

    async def test_burst_collapses_into_one_refresh(self):
        for _ in range(5):
            self.refresher.request(FULL)
        await asyncio.sleep(0.15)
        self.assertEqual(self.calls, [FULL])

    async def test_fill_outranks_stop_change_in_same_burst(self):
        self.refresher.request(STOPS)
        self.refresher.request(FULL)
        self.refresher.request(STOPS)
        await asyncio.sleep(0.15)
        self.assertEqual(self.calls, [FULL])

    async def test_stop_change_alone_is_light(self):
        self.refresher.request(STOPS)
        await asyncio.sleep(0.15)
        self.assertEqual(self.calls, [STOPS])

    async def test_failed_refresh_does_not_stop_the_worker(self):
        async def boom():
            raise RuntimeError("API down")

        self.refresher._full_fn = boom
        with self.assertLogs("journal", "ERROR"):
            self.refresher.request(FULL)
            await asyncio.sleep(0.15)
        self.refresher.request(STOPS)
        await asyncio.sleep(0.15)
        self.assertEqual(self.calls, [STOPS])


class KeepaliveTest(unittest.IsolatedAsyncioTestCase):
    async def test_clock_jump_means_slept(self):
        streamer = mock.AsyncMock()
        clock = iter([1000.0, 1000.0 + stream.HEARTBEAT * (stream.SLEEP_GAP + 1)])
        with mock.patch.object(stream, "HEARTBEAT", 0), \
             mock.patch.object(stream.time, "time", lambda: next(clock)):
            with self.assertRaises(stream.SleptError):
                await stream._keepalive(streamer)
        streamer._subscribe.assert_not_called()

    async def test_on_time_heartbeat_is_sent(self):
        streamer = mock.AsyncMock()
        streamer._subscribe.side_effect = [None, asyncio.CancelledError()]
        clock = iter([0.0, 0.0, 0.0])
        with mock.patch.object(stream, "HEARTBEAT", 0), \
             mock.patch.object(stream.time, "time", lambda: next(clock)):
            with self.assertRaises(asyncio.CancelledError):
                await stream._keepalive(streamer)
        self.assertEqual(streamer._subscribe.await_count, 2)


class RootCauseTest(unittest.TestCase):
    def test_unwraps_nested_groups(self):
        leaf = ValueError("x")
        self.assertIs(stream.root_cause(ExceptionGroup("a", [ExceptionGroup("b", [leaf])])), leaf)
        self.assertIs(stream.root_cause(leaf), leaf)


if __name__ == "__main__":
    unittest.main()
