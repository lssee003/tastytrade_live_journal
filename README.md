# Tastytrade Live Trade Journal

A Python app that connects to your tastytrade account, fetches your trades and positions via the API, pulls live market data from yfinance, and generates a fully-formatted Excel workbook (`live_journal.xlsx`) with Bloomberg Terminal dark styling.

## What You Get

The generated Excel file has 4 sheets:

- **Trade_Log** — All your trades (open + closed) with formulas for Realized P&L, Win/Loss, % Return, and **R Multiple**. Editable columns for SL, Strategy, Rationale, Star rating, Notes, AAR and **Init SL** (the first stop seen for a trade — frozen so trailing a stop never shrinks 1R after the fact).
- **Positions** — Open positions with live prices, unrealized/realized P&L, stop loss and $ at risk.
- **Dashboard** — KPI cards (Net P&L, Win Rate, Avg R, Profit Factor, Sharpe), equity curve, R-multiple distribution, monthly P&L, and panels for account, risk-adjusted ratios (Sharpe, Sortino, Calmar, volatility, drawdown), R-multiples, trade stats, discipline (journal completion, stops, overtrading, XP level) and per-setup edge.
- **Risk_Calc** — Position sizer: shares by risk and by max-size cap, an order ticket, R ladder, risk tiers and portfolio heat. Gold cells are the only editable cells (Tab jumps between them) and their values survive refreshes.

## Prerequisites

- Python 3.12+
- A [tastytrade](https://tastytrade.com) brokerage account
- A tastytrade API application (for OAuth credentials)

## Setup

### 1. Clone and install dependencies

```bash
git clone <your-repo-url>
cd tastytrade_live_journal
python -m venv .venv
source .venv/bin/activate    # macOS/Linux
# .venv\Scripts\activate     # Windows
pip install -r requirements.txt
```

### 2. Create your config file

```bash
mkdir -p config
```

Create `config/config.json` with your tastytrade API credentials:

```json
{
  "client_id": "YOUR_CLIENT_ID",
  "client_secret": "YOUR_CLIENT_SECRET",
  "refresh_token": "",
  "account_number": "YOUR_ACCOUNT_NUMBER",
  "start_date": "2025-01-01"
}
```

| Field | Where to find it |
|-------|-----------------|
| `client_id` | From your tastytrade API application (developer portal) |
| `client_secret` | From your tastytrade API application (developer portal) |
| `refresh_token` | Generated in step 3 below |
| `account_number` | Your tastytrade account number (e.g. `5WX00000`) |
| `start_date` | Only include trades from this date forward (optional, omit to include all) |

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

This fetches your trades from the API, pulls market data from yfinance, and creates `live_journal.xlsx` in the project root. Open it in Excel.

## Usage

### Normal run (always re-fetches from API)

```bash
python main.py
```

Every run pulls the latest trades and positions from tastytrade, fetches current market data, and regenerates `live_journal.xlsx`.

### Full rebuild

```bash
python main.py --rebuild
```

Deletes the existing file first, then regenerates from scratch. Use this if anything looks off.

### Auto-refresh market data

```bash
python main.py --schedule
```

Runs a full refresh every 15 minutes during market hours (Mon-Fri 9:30-16:00 ET).

### Journal your trades

After every refresh, trades missing a Strategy or Rationale pop up in a journaling window, one card per trade. Each field earns XP (losing trades earn double), cards are graded D→S, and every trade journaled without skipping extends a streak (quiet days never break it), alongside levels and badges (stored in `logs/journal_stats.json`). Skipping snoozes a trade until tomorrow — it comes back.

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
├── main.py                 # CLI entry point, scheduling, orchestration
├── get_token.py            # One-time OAuth helper
├── app/
│   ├── settings.py         # Config loading, auth, paths
│   ├── api.py              # tastytrade API + yfinance fetching
│   ├── journal.py          # FIFO matching, manual-column persistence
│   ├── metrics.py          # Performance math (Sharpe, Sortino, drawdown, streaks…)
│   ├── gamify.py           # Journal XP, levels, badges, streak
│   ├── prompt.py           # Queues unjournaled trades, writes entries back
│   ├── prompt_ui.py        # The tkinter journaling window
│   ├── theme.py            # Dark theme constants, chart styling
│   ├── platform.py         # macOS Excel save/close/reopen
│   ├── excel.py            # Workbook assembly + atomic save
│   └── sheets/             # Trade_Log, Positions, Dashboard, Risk_Calc builders
├── config/config.json      # Your API credentials (git-ignored)
└── logs/                   # Refresh log, snoozes, journal stats (git-ignored)
```

## Editing Your Trades

The Trade_Log sheet has editable columns that won't be overwritten on re-runs:

| Column | Purpose |
|--------|---------|
| E — Option | Option contract details |
| F — DTE | Days to expiration |
| G — Expiry | Expiration date |
| H — SL | Stop loss level |
| I — Strategy | Your strategy name |
| J — Rationale | Why you entered the trade |
| K — Star | Rate the trade setup |
| L — Notes | Post-trade review notes |
| P — AAR | After-action review |

> **Note:** Since the app regenerates the file each run, any manual edits to these columns will be lost. A future update will preserve user-edited fields across runs.

## Troubleshooting

| Problem | Solution |
|---------|----------|
| `Config file not found` | Create `config/config.json` per step 2 |
| `Tastytrade API failed` | Re-run `python get_token.py` to refresh your token |
| `PermissionError` on save | Close `live_journal.xlsx` in Excel before running |
| Formulas show `#VALUE!` | Open in desktop Excel (Google Sheets doesn't support all formulas) |
