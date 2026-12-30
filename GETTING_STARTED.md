# Getting started

From a fresh clone to your own trade journal. For what each sheet and option does, see the [README](README.md).

## What you need

- macOS (the journaling window, notifications and background jobs are built for it)
- Python 3.12 or newer, with tkinter (Homebrew: `brew install python-tk`)
- Microsoft Excel, or another app that opens `.xlsx`
- A [tastytrade](https://tastytrade.com) account and an OAuth application from its developer portal, with `http://localhost:8000/` as the redirect URI

## 1. Install

```bash
git clone https://github.com/lssee003/tastytrade_live_journal.git
cd tastytrade_live_journal
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## 2. Add your details

```bash
cp config/config.example.json config/config.json
```

The repo ships only the template, with placeholders. Your copy, `config/config.json`, is ignored by git. Open it and replace these:

| Field | Put in | Required |
|---|---|---|
| `client_id` | Client ID of your tastytrade OAuth application | yes |
| `client_secret` | Its client secret | yes |
| `account_number` | Your tastytrade account number | yes |
| `refresh_token` | Leave empty; step 3 fills it in | filled for you |
| `start_date` | Ignore trades before this date (`YYYY-MM-DD`). Set to `""` to include everything | no |
| `journal_file` | Where the workbook goes, for example `~/Documents/live_journal.xlsx`. A bare name goes in the project folder | no |

The app won't start while a required field is empty or still says `YOUR_...`.

## 3. Log in to tastytrade

```bash
python get_token.py
```

Your browser opens. Log in and approve, and the refresh token is saved to `config/config.json`. The app asks for the `read` scope only and never places orders.

## 4. Build your journal

```bash
python main.py
```

Open the workbook at your `journal_file` path. Trades you haven't journaled yet appear in a small window: fill in a card, or skip it until tomorrow. To open that window yourself, run `python main.py --journal`.

## 5. Keep it running (optional)

```bash
python main.py --stream --dry-run   # try it: logs order events, changes nothing (Ctrl+C to stop)
sh scripts/install_launchd.sh       # run at login, plus one refresh a day
```

To stop and remove the background jobs: `sh scripts/install_launchd.sh uninstall`.

For notifications with the app's own icon (needs Google Chrome): `sh scripts/build_notifier.sh`.

## Where your private data lives

All of it stays on your machine, and git ignores all of it:

| Path | Holds |
|---|---|
| `config/config.json` | API credentials, account number, workbook path |
| `data/` | Your trades, journal entries and XP |
| `logs/` | Run logs, which can include balances and tickers |
| `*.xlsx` | The workbook |

Back up `config/config.json` and `data/` yourself, because they aren't in git. If you fork this repo, run `git status` before you commit and never use `git add -f` on these paths. If a credential ever leaks, revoke it in the tastytrade developer portal; deleting the file isn't enough.

## If something goes wrong

| Problem | Fix |
|---|---|
| `Config file not found` | Do step 2 |
| `Fill in config/config.json first` | Fill in the fields it names; if it's `refresh_token`, do step 3 |
| Login rejected or token revoked | Run `python get_token.py` again |
| `No module named '_tkinter'` | `brew install python-tk`, then recreate `.venv` |
| Anything else | Look in `logs/journal.log` |

Run the tests with `python -m unittest discover -s tests -t .`. They use made-up trades and don't need an account.
