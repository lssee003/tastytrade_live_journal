"""Streaming listener: which order events refresh, debouncing, sleep detection."""

import asyncio
import json
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace as NS
from unittest import mock

from tastytrade.order import OrderStatus, OrderType

from app.broker import stream
from app.broker.stream import FULL, STOPS, Refresher, classify
from app.core import settings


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
        for status in (OrderStatus.RECEIVED, OrderStatus.LIVE,
                       OrderStatus.CANCELLED, OrderStatus.REMOVED):
            for kind in (OrderType.STOP, OrderType.STOP_LIMIT):
                self.assertEqual(classify(order(kind, status)), STOPS, (kind, status))

    def test_interim_and_unfilled_events_ignored(self):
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


class RetryTest(unittest.IsolatedAsyncioTestCase):
    async def test_failed_full_refresh_is_retried(self):
        calls = []

        async def full():
            calls.append(FULL)
            if len(calls) == 1:
                raise RuntimeError("API down")

        refresher = Refresher(full, None, debounce=0, retry=0.02)
        task = asyncio.create_task(refresher.run())
        with self.assertLogs("journal", "ERROR"):
            refresher.request(FULL)
            await asyncio.sleep(0.15)
        task.cancel()
        self.assertEqual(calls, [FULL, FULL])

    async def test_workbook_retries_back_off_until_it_is_updated(self):
        waits, pending = [], iter([True, True, True, False, True])

        async def sleep(s):
            waits.append(s)
            if len(waits) > 5:
                raise asyncio.CancelledError

        with mock.patch.object(stream.asyncio, "sleep", sleep), \
             mock.patch.object(stream, "retry_workbook", lambda: next(pending)):
            with self.assertRaises(asyncio.CancelledError):
                await stream._retry_workbook_forever()
        first = stream.WORKBOOK_RETRY[0]
        self.assertEqual(waits, [first, first * 2, first * 4, stream.WORKBOOK_RETRY[1], first, first * 2])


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


REVOKED = Exception("Couldn't parse response: {'error_code': 'invalid_grant'}")


class LoginAlertTest(unittest.TestCase):
    def setUp(self):
        patcher = mock.patch.object(stream, "notify")
        self.notify = patcher.start()
        self.addCleanup(patcher.stop)
        self.alert = stream.LoginAlert()

    def test_rejected_login_notifies_once_then_daily(self):
        self.alert.check(REVOKED, now=0)
        self.alert.check(REVOKED, now=300)
        self.assertEqual(self.notify.call_count, 1)
        self.alert.check(REVOKED, now=stream.ALERT_EVERY)
        self.assertEqual(self.notify.call_count, 2)

    def test_network_errors_do_not_notify(self):
        self.alert.check(ConnectionError("timed out"), now=0)
        self.notify.assert_not_called()

    def test_reset_allows_an_immediate_alert(self):
        self.alert.check(REVOKED, now=0)
        self.alert.reset()
        self.alert.check(REVOKED, now=10)
        self.assertEqual(self.notify.call_count, 2)


class ConfigReloadTest(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.file = Path(tmp.name) / "config.json"
        self.old = {"client_secret": "s", "refresh_token": "old", "account_number": "1"}
        self.new = {**self.old, "refresh_token": "new"}
        self.file.write_text(json.dumps(self.old))
        for target, name, value in ((stream, "CONFIG_FILE", self.file),
                                    (settings, "CONFIG_FILE", self.file),
                                    (stream, "CONFIG_POLL", 0.01)):
            patcher = mock.patch.object(target, name, value)
            patcher.start()
            self.addCleanup(patcher.stop)

    async def test_unchanged_config_waits_out_the_delay(self):
        self.assertIsNone(await stream._wait_for_retry(0.05, self.old))

    async def test_new_token_cuts_the_wait_short(self):
        asyncio.get_running_loop().call_later(
            0.03, lambda: self.file.write_text(json.dumps(self.new)))
        got = await asyncio.wait_for(stream._wait_for_retry(60, self.old), 2)
        self.assertEqual(got, self.new)

    async def test_half_written_or_missing_config_is_ignored(self):
        self.file.write_text('{"client_se')
        self.assertIsNone(stream._changed_config(self.old))
        self.file.unlink()
        self.assertIsNone(stream._changed_config(self.old))

    async def test_run_reconnects_and_refreshes_with_the_new_token(self):
        used, refreshed, done = [], [], asyncio.Event()

        async def connect(session, config, refresher, dry_run):
            used.append(session)
            if session == "old":
                self.file.write_text(json.dumps(self.new))
                raise REVOKED
            refresher.request(FULL)
            await done.wait()

        async def fake_refresh(session, config):
            refreshed.append((session, config["refresh_token"]))
            done.set()

        with mock.patch.object(stream, "_connect_once", connect), \
             mock.patch.object(stream, "refresh", fake_refresh), \
             mock.patch.object(stream, "DEBOUNCE", 0), \
             mock.patch.object(stream, "notify") as notify, \
             mock.patch.object(stream, "create_session",
                               lambda c, is_sandbox: c["refresh_token"]):
            task = asyncio.create_task(stream.run())
            await asyncio.wait_for(done.wait(), 2)
            task.cancel()
        self.assertEqual(used[:2], ["old", "new"])
        self.assertEqual(refreshed, [("new", "new")])
        notify.assert_called_once()


class RootCauseTest(unittest.TestCase):
    def test_unwraps_nested_groups(self):
        leaf = ValueError("x")
        self.assertIs(stream.root_cause(ExceptionGroup("a", [ExceptionGroup("b", [leaf])])), leaf)
        self.assertIs(stream.root_cause(leaf), leaf)


if __name__ == "__main__":
    unittest.main()
