# Tastytrade Live Trade Journal

A Python app that connects to your tastytrade account, fetches your trades and positions via the API, pulls live market data from yfinance, and generates a fully-formatted Excel workbook with Bloomberg Terminal dark styling. Everything you journal is kept in `data/journal.json`, so the workbook can be regenerated at any time without losing a note.

![30-second intro: journaling a new trade while it's still open](assets/intro.webp)

*A new entry is journaled while it's still open, then lands in the Trade_Log. All trades shown are made up. [Download the video with sound](https://github.com/lssee003/tastytrade_live_journal/raw/main/assets/intro.mp4) (9 MB).*

New here? Start with [GETTING_STARTED.md](GETTING_STARTED.md).

## What You Get

The generated Excel file has 4 sheets:

- **Trade_Log** — All your trades (open + closed) with formulas for Realized P&L, Win/Loss, % Return, and **R Multiple**. Editable columns for SL, Strategy, Rationale, Star rating, Notes, AAR and **Init SL** (the first stop seen for a trade — frozen so trailing a stop never shrinks 1R after the fact).
- **Positions** — Open positions with live prices, unrealized/realized P&L, stop loss and $ at risk.
- **Dashboard** — KPI cards (Net P&L, Win Rate, Avg R, Profit Factor, Sharpe), equity curve, R-multiple distribution, monthly P&L, and panels for account, risk-adjusted ratios (Sharpe, Sortino, Calmar, volatility, drawdown), R-multiples, trade stats, discipline (journal completion, stops, overtrading, XP level) and per-setup edge. A trade you scale out of counts once in win rate, profit factor, streaks and R stats, as soon as its last share is closed; P&L and Total R include every partial exit.
- **Risk_Calc** — Position sizer: shares by risk, an order ticket, reward/risk, R ladder, three-stop exit plan and portfolio heat. Gold cells are the only editable cells (Tab jumps between them) and their values survive refreshes.

## Prerequisites

- Python 3.12+
- A [tastytrade](https://tastytrade.com) brokerage account
- A tastytrade API application (for OAuth credentials)

## Setup

### 1. Clone and install dependencies

```bash
git clone https://github.com/lssee003/tastytrade_live_journal.git
cd tastytrade_live_journal
python -m venv .venv
source .venv/bin/activate    # macOS/Linux
# .venv\Scripts\activate     # Windows
pip install -r requirements.txt
```

### 2. Create your config file

```bash
cp config/config.example.json config/config.json
```

Then fill in your tastytrade API credentials:

| Field | Where to find it |
|-------|-----------------|
| `client_id` | From your tastytrade API application (developer portal) |
| `client_secret` | From your tastytrade API application (developer portal) |
| `refresh_token` | Generated in step 3 below |
| `account_number` | Your tastytrade account number (e.g. `5WX00000`) |
| `start_date` | Only include trades from this date forward (optional, `""` to include all) |
| `journal_file` | Where to write the workbook (optional, defaults to `live_journal.xlsx` in the project root) |

> **This file contains secrets.** It is already in `.gitignore` and will never be committed.

### 3. Get your refresh token

Run the OAuth helper — it opens your browser, you log in to tastytrade, and it saves the refresh token to your config:

```bash
python get_token.py
```

This will:
1. Open your browser to the tastytrade login page
2. After you log in, redirect to `localhost:8000`
3. Exchange the auth code for a refresh token
4. Save it to `config/config.json`

### 4. Generate your journal

```bash
python main.py
```

This fetches your trades from the API, pulls market data from yfinance, and writes the workbook to `journal_file`. Open it in Excel.

## Usage

### Normal run (always re-fetches from API)

```bash
python main.py
```

Every run pulls the latest trades from tastytrade, fetches prices for open positions, saves a snapshot to `data/snapshot.json`, and regenerates the workbook.

### Full rebuild

```bash
python main.py --rebuild
```

Deletes the existing workbook first, then regenerates it from scratch. Journal entries live in `data/`, so nothing is lost. Use this if anything looks off.

### Live streaming (macOS, launchd)

```bash
python main.py --stream            # stay connected; refresh as orders fill
python main.py --stream --dry-run  # just log order events, never refresh
```

The listener holds one WebSocket open to tastytrade's account streamer, so nothing is polled. tastytrade pushes an event when one of your orders changes:

- **an order fills** (partly or fully, including a triggered stop): full refresh, then the journaling card for the trade. A burst of events is collapsed into one refresh after 10 s.
- **a stop order is placed, moved or removed**: live stops are re-read and the workbook is rebuilt only if a stop actually changed.

Every connect and reconnect runs a catch-up refresh, since missed events aren't replayed. A heartbeat every 30 s keeps the connection open, renews the login token, and notices when the Mac has slept so it reconnects straight away. Drops are retried with backoff (5 s doubling to 5 min).

If tastytrade rejects the login (token revoked), a notification appears straight away and then once a day until it's fixed. Run `python get_token.py`; the listener picks up the new token within seconds, no restart needed.

Two launchd jobs, installed with `sh scripts/install_launchd.sh` (it fills in your project path; add `uninstall` to remove them):

- `launchd/com.tastytrade.journal-stream.plist`: runs `main.py --stream` at login and restarts it if it exits.
- `launchd/com.tastytrade.journal-refresh.plist`: one daily safety-net refresh at 05:15 local time. That is after the US close in Singapore; change the hour for your timezone.

Re-run the script after changing a plist. While the Mac sleeps there are no live updates; it catches up on wake.

### Journal your trades

After every refresh, trades missing a Strategy or Rationale pop up in a journaling window, one card per trade. Each field earns XP (losing trades earn double), cards are graded D→S, and every trade journaled without skipping extends a streak (quiet days never break it), alongside levels and badges (stored in `data/journal_stats.json`). Skipping snoozes a trade until tomorrow — it comes back. Saving rebuilds the workbook from the last snapshot, so entries show up in Excel straight away.

```bash
python main.py --journal
```

Opens the window for the whole backlog on demand, ignoring snoozes.

### Sandbox mode

```bash
python main.py --sandbox
```

Uses the tastytrade sandbox/certification environment instead of production.

## Project Structure

```
tastytrade_live_journal/
├── main.py                     # Start here: refresh, stream or journal
├── get_token.py                # One-time tastytrade login
├── app/
│   ├── refresh.py              # The pipeline: API → snapshot → workbook → prompt
│   ├── core/                   # Shared foundations
│   │   ├── settings.py         #   config, paths, logging, session
│   │   ├── models.py           #   Trade and Snapshot, trade keys
│   │   └── store.py            #   journal + snapshot as JSON, Excel-edit sync
│   ├── broker/                 # tastytrade
│   │   ├── api.py              #   account, trades, stops, yfinance prices
│   │   └── stream.py           #   live listener: refresh on fills / stop changes
│   ├── trades/                 # Pure logic, no I/O
│   │   ├── journal.py          #   FIFO matching of fills into Trades
│   │   └── metrics.py          #   Sharpe, Sortino, drawdown, streaks…
│   ├── workbook/               # Excel output
│   │   ├── excel.py            #   assembly, save, reopen
│   │   ├── theme.py            #   dark theme, chart styling
│   │   └── sheets/             #   Trade_Log, Positions, Dashboard, Risk_Calc
│   ├── journaling/             # The journaling window
│   │   ├── prompt.py           #   queues unjournaled trades, saves cards
│   │   ├── prompt_ui.py        #   the tkinter window
│   │   ├── meter_fx.py         #   its animated quality meter
│   │   └── gamify.py           #   XP, levels, badges, streak
│   └── system/                 # macOS
│       ├── notify.py           #   notification banners
│       └── platform.py         #   Excel and OneDrive control
├── config/config.example.json  # Template: copy to config.json (git-ignored)
├── launchd/                    # Background job definitions
├── scripts/                    # Install jobs, build notifier, render artwork
├── assets/                     # Icon and playbook artwork
├── docs/                       # Roadmap
├── tests/                      # python -m unittest discover -s tests -t .
├── data/                       # Journal entries, snapshot, XP stats (git-ignored)
└── logs/                       # journal.log, rotated at 1 MB (git-ignored)
```

## Editing Your Trades

Journal columns in Trade_Log can be filled in the journaling window or typed straight into Excel. Either way they're saved to `data/journal.json` on the next refresh and survive every rebuild:

| Column | Purpose |
|--------|---------|
| H — SL | Current stop (follows your live stop order while the trade is open) |
| J — Strategy | Setup, from the dropdown |
| K — Rationale | Comma-separated tags, shown as pills |
| L — ⭐ | Conviction, 1–5 |
| M — Notes | Execution, emotions, market context |
| Q — AAR | After-action review (closed trades) |
| U — Init SL | First stop seen; defines 1R and the R multiple |

The R columns after it are computed:

| Column | Meaning |
|--------|---------|
| V — 1R $ | Risk on the whole entry at Init SL (partial closes share it) |
| W — R Multiple | Hidden. This row's realized P&L ÷ 1R — what the piece added to the account; feeds Trade R and Total R |
| X — Exit R | (exit − entry) ÷ (entry − Init SL) — how far price ran, regardless of size sold |
| Y — Trade R | Whole trade's R (sum of W), on its first row once fully closed — the Dashboard's per-trade R stats use this, Total R uses W |

## Tests

```bash
python -m unittest discover -s tests -t .
```

## Troubleshooting

| Problem | Solution |
|---------|----------|
| `Config file not found` | Create `config/config.json` per step 2 |
| `Tastytrade API failed` | Check `logs/journal.log`; if it's an auth error, re-run `python get_token.py` |
| `PermissionError` on save | Close the workbook in Excel before running |
| Formulas show `#VALUE!` | Open in desktop Excel (Google Sheets doesn't support all formulas) |
