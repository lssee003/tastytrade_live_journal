"""Streaming listener: react to fills and stop changes as they happen.

Holds one WebSocket open to tastytrade's account streamer. Nothing is polled;
tastytrade pushes an order event whenever one of our orders changes:

    order with fills      → full refresh (trades, workbook, journaling card)
    stop order changed    → stop-only refresh
    anything else         → ignored

Events are only triggers. Transaction history stays the source of truth, so
bursts (partial fills, Received → Routed → Live) are debounced into one
refresh. On every (re)connect a catch-up refresh covers what happened while
we were offline, since the streamer never replays missed events.

If tastytrade rejects the login, a notification says so. A new token saved to
config.json (get_token.py) is picked up within seconds, no restart needed.

Run with `python main.py --stream` (launchd keeps it alive).
"""

import asyncio
import json
import logging
import time

from app.core.settings import CONFIG_FILE, create_session, load_config
from app.refresh import refresh, refresh_stops, retry_workbook
from app.system.notify import notify

log = logging.getLogger("journal")

DEBOUNCE = 10        # s to let a burst of order events settle before refreshing
HEARTBEAT = 30       # s between keep-alives (each also renews the auth token)
SLEEP_GAP = 3        # a heartbeat this many intervals late means the Mac slept
BACKOFF = (5, 300)   # reconnect delay: first try, cap (doubles in between)
REFRESH_RETRY = 60   # s before a failed refresh is tried again
WORKBOOK_RETRY = (120, 900)  # s between retries of a blocked workbook update: first, cap
CONFIG_POLL = 5      # s between checks for an edited config while disconnected
ALERT_EVERY = 86400  # s between reminders while the login stays rejected

FULL, STOPS = "full", "stops"


def classify(order) -> str | None:
    """What a PlacedOrder event calls for: FULL, STOPS or None."""
    from tastytrade.order import OrderStatus, OrderType

    if any(leg.fills for leg in order.legs):
        return FULL   # a fill, partial or complete (incl. a triggered stop)
    if order.order_type in (OrderType.STOP, OrderType.STOP_LIMIT) and order.status in (
        OrderStatus.RECEIVED,  # queued for the open; no Live event until then
        OrderStatus.LIVE, OrderStatus.CANCELLED, OrderStatus.EXPIRED,
        OrderStatus.REJECTED, OrderStatus.REMOVED,
    ):
        return STOPS  # placed, moved (cancel + new live order) or removed
    return None


class Refresher:
    """Collapses refresh requests into one run per burst; never raises."""

    def __init__(self, full, stops, debounce: float = DEBOUNCE,
                 retry: float = REFRESH_RETRY):
        self._full_fn, self._stops_fn = full, stops
        self._debounce, self._retry = debounce, retry
        self._wake = asyncio.Event()
        self._want_full = False

    def request(self, kind: str):
        self._want_full |= kind == FULL
        self._wake.set()

    async def run(self):
        while True:
            await self._wake.wait()
            await asyncio.sleep(self._debounce)
            self._wake.clear()
            full, self._want_full = self._want_full, False
            try:
                await (self._full_fn() if full else self._stops_fn())
            except Exception:
                log.exception("Refresh failed — retrying in %ds", self._retry)
                asyncio.get_running_loop().call_later(
                    self._retry, self.request, FULL if full else STOPS)


async def _retry_workbook_forever():
    """Finish workbook updates OneDrive blocked, whichever process they came from.

    Each try closes and reopens the workbook in Excel, hence the backoff.
    """
    delay = WORKBOOK_RETRY[0]
    while True:
        await asyncio.sleep(delay)
        try:
            pending = await asyncio.to_thread(retry_workbook)
        except Exception:
            log.exception("Workbook retry failed")
            pending = True
        delay = min(delay * 2, WORKBOOK_RETRY[1]) if pending else WORKBOOK_RETRY[0]


class SleptError(Exception):
    """The machine slept: the socket is probably dead and events were missed."""


async def _keepalive(streamer):
    """Heartbeat so idle connections aren't dropped, and to notice a sleep.

    The SDK has no public heartbeat for the account streamer, so this sends
    the protocol's own "heartbeat" action. Like every subscribe, it renews the
    session token first and carries the fresh one.
    """
    from tastytrade.streamer import SubscriptionType

    last = time.time()
    while True:
        await asyncio.sleep(HEARTBEAT)
        now = time.time()
        if now - last > HEARTBEAT * SLEEP_GAP:
            raise SleptError(f"{now - last:.0f}s since the last heartbeat")
        last = now
        await streamer._subscribe(SubscriptionType.HEARTBEAT)


async def _watch_orders(streamer, refresher: Refresher, dry_run: bool):
    from tastytrade.order import PlacedOrder

    async for order in streamer.listen(PlacedOrder):
        kind = classify(order)
        log.info("Order event: %s %s %s → %s", order.underlying_symbol,
                 order.order_type.value, order.status.value, kind or "ignored")
        if kind and not dry_run:
            refresher.request(kind)


async def _connect_once(session, config, refresher: Refresher, dry_run: bool):
    from tastytrade import Account, AlertStreamer

    async with AlertStreamer(session) as streamer:
        account = await Account.get(session, account_number=config["account_number"])
        await streamer.subscribe_accounts([account])
        log.info("Streaming connected — listening for order events")
        # Subscribed before catching up, so nothing slips between the two.
        if not dry_run:
            refresher.request(FULL)
        async with asyncio.TaskGroup() as tg:
            tg.create_task(_keepalive(streamer))
            tg.create_task(_watch_orders(streamer, refresher, dry_run))


class LoginAlert:
    """Notifies when tastytrade rejects the login: at once, then daily."""

    def __init__(self):
        self._last: float | None = None

    def reset(self):
        self._last = None

    def check(self, error: BaseException, now: float):
        if "invalid_grant" not in str(error):
            return   # network trouble and API outages sort themselves out
        if self._last is not None and now - self._last < ALERT_EVERY:
            return
        self._last = now
        log.error("tastytrade rejected the login — run get_token.py to log in again")
        notify("⚠️ Trade journal stopped syncing", "tastytrade login rejected",
               "New trades are not being logged. Run get_token.py to log in again.", "Basso")


def _changed_config(current: dict) -> dict | None:
    """config.json's contents if valid and different from `current`, else None."""
    try:
        if json.loads(CONFIG_FILE.read_text()) == current:
            return None
        return load_config()
    except (OSError, ValueError, SystemExit):  # mid-write, or load_config refused it
        return None


async def _wait_for_retry(delay: float, config: dict) -> dict | None:
    """Sleep `delay` seconds, or return the new config as soon as it changes."""
    deadline = time.monotonic() + delay
    while True:
        if new := _changed_config(config):
            return new
        left = deadline - time.monotonic()
        if left <= 0:
            return None
        await asyncio.sleep(min(CONFIG_POLL, left))


async def run(sandbox: bool = False, dry_run: bool = False):
    """Listen forever, reconnecting with backoff. dry_run logs events only."""
    config = load_config()
    session = create_session(config, is_sandbox=sandbox)
    # The lambdas read session/config when called, so they follow a reload below.
    refresher = Refresher(lambda: refresh(session, config),
                          lambda: refresh_stops(session, config), DEBOUNCE)
    alert = LoginAlert()
    worker = asyncio.create_task(refresher.run())  # outlives each connection
    retrier = None if dry_run else asyncio.create_task(_retry_workbook_forever())  # noqa: F841

    delay = BACKOFF[0]
    while True:
        started, cause = time.monotonic(), None
        try:
            await _connect_once(session, config, refresher, dry_run)
        except Exception as e:
            cause = root_cause(e)
            log.warning("Streaming disconnected (%s: %s)", type(cause).__name__, cause)
        if time.monotonic() - started > BACKOFF[1]:
            delay = BACKOFF[0]   # it had been up a while: a fresh drop, not a flap
            alert.reset()
        if cause and not dry_run:
            await asyncio.to_thread(alert.check, cause, time.time())
        log.info("Reconnecting in %ds", delay)
        if new_config := await _wait_for_retry(delay, config):
            log.info("Config changed — reconnecting with the new settings")
            config = new_config
            session = create_session(config, is_sandbox=sandbox)
            delay = BACKOFF[0]
            alert.reset()
        else:
            delay = min(delay * 2, BACKOFF[1])


def root_cause(e: BaseException) -> BaseException:
    """First leaf of a (nested) ExceptionGroup, as task groups wrap errors."""
    while isinstance(e, BaseExceptionGroup) and e.exceptions:
        e = e.exceptions[0]
    return e
