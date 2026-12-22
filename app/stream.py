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

Run with `python main.py --stream` (launchd keeps it alive).
"""

import asyncio
import logging
import time

from app.refresh import refresh, refresh_stops
from app.settings import create_session, load_config

log = logging.getLogger("journal")

DEBOUNCE = 10        # s to let a burst of order events settle before refreshing
HEARTBEAT = 30       # s between keep-alives (each also renews the auth token)
SLEEP_GAP = 3        # a heartbeat this many intervals late means the Mac slept
BACKOFF = (5, 300)   # reconnect delay: first try, cap (doubles in between)

FULL, STOPS = "full", "stops"


def classify(order) -> str | None:
    """What a PlacedOrder event calls for: FULL, STOPS or None."""
    from tastytrade.order import OrderStatus, OrderType

    if any(leg.fills for leg in order.legs):
        return FULL   # a fill, partial or complete (incl. a triggered stop)
    if order.order_type in (OrderType.STOP, OrderType.STOP_LIMIT) and order.status in (
        OrderStatus.LIVE, OrderStatus.CANCELLED, OrderStatus.EXPIRED,
        OrderStatus.REJECTED, OrderStatus.REMOVED,
    ):
        return STOPS  # placed, moved (cancel + new live order) or removed
    return None


class Refresher:
    """Collapses refresh requests into one run per burst; never raises."""

    def __init__(self, full, stops, debounce: float = DEBOUNCE):
        self._full_fn, self._stops_fn, self._debounce = full, stops, debounce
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
                log.exception("Refresh failed — will retry on the next event or reconnect")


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


async def run(sandbox: bool = False, dry_run: bool = False):
    """Listen forever, reconnecting with backoff. dry_run logs events only."""
    config = load_config()
    session = create_session(config, is_sandbox=sandbox)
    refresher = Refresher(lambda: refresh(session, config),
                          lambda: refresh_stops(session, config))
    worker = asyncio.create_task(refresher.run())  # outlives each connection

    delay = BACKOFF[0]
    while True:
        started = time.monotonic()
        try:
            await _connect_once(session, config, refresher, dry_run)
        except Exception as e:
            cause = root_cause(e)
            log.warning("Streaming disconnected (%s: %s)", type(cause).__name__, cause)
        if time.monotonic() - started > BACKOFF[1]:
            delay = BACKOFF[0]   # it had been up a while: a fresh drop, not a flap
        log.info("Reconnecting in %ds", delay)
        await asyncio.sleep(delay)
        delay = min(delay * 2, BACKOFF[1])


def root_cause(e: BaseException) -> BaseException:
    """First leaf of a (nested) ExceptionGroup, as task groups wrap errors."""
    while isinstance(e, BaseExceptionGroup) and e.exceptions:
        e = e.exceptions[0]
    return e
