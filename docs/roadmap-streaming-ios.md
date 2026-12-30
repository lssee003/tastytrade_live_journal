# Roadmap: Streaming, SQLite, and the iOS App

_Written 2026-12-22. **Phase 1 done 2026-12-22** (`app/broker/stream.py`, `app/refresh.py`, `main.py --stream`); Phases 2–4 not started._

Goal: go from a scheduled poll + Excel workbook to a real-time journal you can
use from your phone. A fill comes in, your phone buzzes, and you journal it in
20 seconds.

---

## Polling vs streaming

- **Polling (what we have now):** launchd runs `main.py` on a schedule. Each run
  asks tastytrade "anything new?", and most runs find nothing.
- **Streaming:** open **one** WebSocket connection to tastytrade and keep it
  open. tastytrade pushes a message **only when something happens** (fill, order
  change, balance change). When nothing is happening, nothing is sent except a
  keep-alive.

**Rate limits** apply to REST requests, not to an open WebSocket. Streaming
makes *fewer* REST calls than polling: one history fetch per fill plus a daily
safety-net check. tastytrade doesn't publish exact limits, but this is about as
light as a client can be.

The SDK supports both streams (tastytrade 12.0.2):

| Streamer | Carries | Use |
|---|---|---|
| `AlertStreamer` | `PlacedOrder`, `CurrentPosition`, `AccountBalance`, … | fills, stop changes |
| `DXLinkStreamer` | `Quote`, `Trade`, `Candle`, `Greeks`, … | live prices (replaces yfinance) |

---

## Phase 1: Streaming on the Mac (replaces the launchd schedule) ✅

> Verified live: connect + heartbeat `ok`, and the same WebSocket session survived a
> token renewal (900 s tokens) in a 17-min dry run. The heartbeat answers the token
> and keep-alive questions below: it sends the protocol's `heartbeat` action, which
> renews the token first.

**New `app/broker/stream.py`, a service that's always running:**

1. `create_session()` as today → `AlertStreamer(session)` → `subscribe_accounts()`.
2. Listen for `PlacedOrder`:
   - **Order filled** → debounce ~10 s (partial fills arrive in bursts) → run the
     existing `refresh()` pipeline (history → `build_trades` → snapshot → Excel →
     journal card). The event is only a *trigger*. Transaction history stays the
     source of truth for FIFO, so `journal.py` is unchanged.
   - **Closing fill** → the AAR card opens immediately.
   - **Stop order placed / moved / cancelled** → update live stops without a full
     rebuild.
3. **Reconnect** with backoff on drop, then run one **catch-up refresh**. Events
   missed while disconnected are not resent.
4. **Token expiry:** OAuth access tokens are short-lived. Re-subscribe after each
   token refresh. ⚠️ Test this early, because the long-lived connection is the
   risky part.
5. **Keep-alive:** `DXLinkStreamer` sends heartbeats, but `AlertStreamer` doesn't
   appear to. Add one if idle connections get dropped.

**Running it:**

- launchd plist with `KeepAlive=true`, so macOS restarts it if it crashes.
- Keep one daily safety-net refresh after the US close.
- **Limitation:** while the Mac sleeps, the service is offline. It catches up on
  wake, but there are no instant alerts. Phase 3 fixes this.

**Result:** place a trade, and the journal card appears within seconds. Fixes the
"0 AARs written" problem because the AAR prompt appears as soon as the trade
closes.

---

## Phase 2: SQLite + an API layer

- **`app/db.py`:** one SQLite file replaces `journal.json`, `snapshot.json`,
  `written.json`, `snoozes.json`, `journal_stats.json`. One-off migration
  script from the JSON files, with tests confirming the numbers match.
- **Excel becomes an export** (`main.py --export`). Edits made in Excel stop
  syncing back, so the 3-way merge in `store.py` and `written.json` go away
  (along with most of the OneDrive "Save Again" workarounds).
- **`app/server.py` (FastAPI):**
  - `GET /queue`: cards waiting to be journaled (today's `prompt.py` logic)
  - `POST /entries/{key}`: save a journal entry
  - `GET /trades`, `/positions`, `/dashboard`: data `metrics.py` already computes
- **Live prices:** `DXLinkStreamer` streams prices for open positions only,
  giving live open P&L and distance to stop. Replaces yfinance polling.

---

## Phase 3: Always-on host + phone alerts

Move the Phase 1–2 service off the laptop:

| Option | Cost | Token location | Phone access |
|---|---|---|---|
| **Mac mini / spare Mac at home** _(recommended)_ | free | stays at home | Tailscale (private network, no open ports) |
| VPS (Hetzner, Fly.io) | ~$5/mo | cloud server | Tailscale or HTTPS + API key |

- **Alerts:** ntfy (free) or Pushover ($5 one-time), e.g.
  _"AAPL filled 100 @ 182.50, tap to journal"_. Neither needs the $99 Apple
  Developer Program.
- **Security:** refresh token in an env var or the Keychain on the host. API
  reachable only over Tailscale. Use read-only OAuth scope if tastytrade offers
  it, since the journal never needs to place trades.

---

## Phase 4: SwiftUI app (iPhone + Mac)

A client of the Phase 2 API, so no trading logic gets rewritten in Swift.

1. **Inbox:** journal and AAR cards. This is most of the phone use, so build it first.
2. **Positions:** live price, open R, distance to stop.
3. **Trade detail:** fills, R columns, notes.
4. **Dashboard:** equity curve, R distribution, Setup Edge (Swift Charts).

The Mac build of the same app eventually replaces the tkinter window, and Excel
stays an optional export. Signing: start with a free Apple ID (the iPhone app
has to be re-signed every 7 days) and pay $99 only if that gets annoying.

> Supersedes the earlier "on-device only" idea (each device calls tastytrade
> REST itself, sync via iCloud Drive). That approach is free and keeps
> credentials local, but iOS can't hold a WebSocket open in the background, so it
> can't alert on fills, and all logic would need porting to Swift.

---

## Architecture

```
tastytrade ──WebSocket──▶ Python service (AlertStreamer + daily poll)
                           ├─ SQLite (trades, entries, stats)
                           ├─ FastAPI ◀── SwiftUI app (iPhone + Mac)
                           ├─ push (ntfy/Pushover) ──▶ phone
                           └─ Excel export (optional)
```

---

## Open decisions

1. **Where it runs (Phase 3):** spare Mac at home, or a VPS?
2. **Excel editing:** OK with Excel becoming view-only (export, no sync-back)?
3. **Token on a server:** acceptable, or must it stay on your own devices?
   (If it must stay local, see the "on-device only" note under Phase 4.)

## Feature ideas to fold in along the way

1. AAR card shown when a trade closes, with set answers (exit reason, followed plan?, lesson).
2. MAE / MFE in R + "R left on table" column.
3. Mistake tags + "cost of mistakes" Dashboard panel / rule adherence %.
4. Total open risk across positions (total R at risk, % of account, "risk-free" flag).
5. Automatic market conditions at entry (SPY vs 20/50 MA, VIX, gap %, volume vs average) → Setup Edge split by conditions.
