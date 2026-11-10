"""Journal store: entries survive rebuilds, Excel edits are picked up, stale cells never win."""

import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest import mock

import openpyxl

from app import excel, gamify, prompt, store
from app.models import Snapshot, Trade, trade_key

D = datetime(2026, 3, 2)
OPEN = Trade(entry_date=D, ticker="AAPL", entry_price=100, qty=10)
CLOSED = Trade(entry_date=D, ticker="MSFT", entry_price=50, qty=5,
               close_date=datetime(2026, 3, 4), close_price=45, pnl=-25)


class StoreLogicTest(unittest.TestCase):
    def test_trade_key(self):
        self.assertEqual(trade_key(D, "AAPL", None), "2026-03-02|AAPL")
        self.assertEqual(trade_key(D, "CEG", "Call $370.00"), "2026-03-02|CEG|Call $370.00")

    def test_snapshot_json_round_trip(self):
        snap = Snapshot(trades=[OPEN, CLOSED], account={"nlv": 1}, stop_orders={"AAPL": 95.0},
                        market={}, fetched_at="now")
        self.assertEqual(Snapshot.from_json(snap.to_json()), snap)

    def test_excel_edit_wins_but_stale_cell_does_not(self):
        entries = {"k": {"strategy": "U&R", "notes": "old"}}   # strategy changed in the window
        written = {"k": {"strategy": "EP", "notes": "old"}}    # what the last build wrote
        sheet = {"k": {"strategy": "EP", "notes": None, "stars": 3}}  # notes cleared, stars typed
        self.assertEqual(store.merge_workbook_edits(entries, sheet, written), 2)
        self.assertEqual(entries["k"], {"strategy": "U&R", "stars": 3})

    def test_live_stop_trails_but_init_sl_is_frozen(self):
        entries = {}
        store.apply_live_stops(entries, [OPEN, CLOSED], {"AAPL": 95.0, "MSFT": 40.0})
        self.assertEqual(entries, {OPEN.key: {"sl": 95.0, "init_sl": 95.0}})
        store.apply_live_stops(entries, [OPEN], {"AAPL": 98.0})
        self.assertEqual(entries[OPEN.key], {"sl": 98.0, "init_sl": 95.0})

    def test_card_stop_sets_init_sl_and_open_sl(self):
        entries = {}
        store.apply_cards(entries, [
            (OPEN.key, {"is_open": True, "sl": 90.0, "strategy": "EP", "notes": None}),
            (CLOSED.key, {"is_open": False, "sl": 48.0, "aar": "cut too late"}),
        ])
        self.assertEqual(entries[OPEN.key], {"init_sl": 90.0, "sl": 90.0, "strategy": "EP"})
        self.assertEqual(entries[CLOSED.key], {"init_sl": 48.0, "aar": "cut too late"})


class RebuildTest(unittest.TestCase):
    """Full workbook builds against a temp data dir and workbook path."""

    def setUp(self):
        tmp = Path(tempfile.mkdtemp())
        self.book = tmp / "journal.xlsx"
        patches = [
            mock.patch.object(store, "DATA_DIR", tmp),
            mock.patch.object(store, "JOURNAL_FILE", tmp / "journal.json"),
            mock.patch.object(store, "WRITTEN_FILE", tmp / "written.json"),
            mock.patch.object(store, "SNAPSHOT_FILE", tmp / "snapshot.json"),
            mock.patch.object(gamify, "_STATS_FILE", tmp / "stats.json"),
            mock.patch.object(prompt, "_SNOOZE_FILE", tmp / "snoozes.json"),
            mock.patch.object(excel, "LIVE_JOURNAL_FILE", self.book),
            mock.patch.object(excel, "save_excel_workbook", lambda p: None),
            mock.patch.object(excel, "close_excel_workbook", lambda p: None),
            mock.patch.object(excel, "reopen_in_excel", lambda p: None),
            mock.patch.object(excel.time, "sleep", lambda s: None),
        ]
        for p in patches:
            p.start()
            self.addCleanup(p.stop)

    def build(self, trades, stops=None):
        snap = Snapshot(trades=trades, stop_orders=stops or {}, market={}, fetched_at="now",
                        account={"nlv": 10_000, "current_nlv": 10_000, "cash": 10_000, "start_date": None})
        store.save_snapshot(snap)
        with self.assertNoLogs("journal", level="WARNING"):
            excel.create_live_journal(snap)

    def cells(self, key):
        from app.sheets.trade_log import read_entries
        return read_entries(openpyxl.load_workbook(self.book)["Trade_Log"])[key]

    def edit_in_excel(self, ticker, **cols):
        wb = openpyxl.load_workbook(self.book)
        ws = wb["Trade_Log"]
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, 2).value == ticker)
        for col, val in cols.items():
            ws[f"{col}{row}"] = val
        wb.save(self.book)

    def test_rebuild_is_stable(self):
        self.build([OPEN, CLOSED], stops={"AAPL": 95.0})
        first = store.load_entries()
        self.build([OPEN, CLOSED], stops={"AAPL": 95.0})
        self.assertEqual(store.load_entries(), first)
        self.assertEqual(self.cells(OPEN.key)["init_sl"], 95.0)

    def test_excel_edits_are_kept(self):
        self.build([OPEN, CLOSED])
        self.edit_in_excel("MSFT", J="EP", K="VCP, HIGH RS", M="faded at open")
        self.build([OPEN, CLOSED])
        self.assertEqual(store.load_entries()[CLOSED.key],
                         {"strategy": "EP", "rationale": "VCP, HIGH RS", "notes": "faded at open"})
        self.assertEqual(self.cells(CLOSED.key)["rationale"], "VCP, HIGH RS")

    def test_window_card_is_not_overwritten_by_stale_workbook(self):
        self.build([OPEN, CLOSED])
        self.edit_in_excel("AAPL", J="EP")
        self.build([OPEN, CLOSED])
        with store.locked():
            entries = store.load_entries()
            store.apply_cards(entries, [(OPEN.key, {"is_open": True, "strategy": "U&R"})])
            store.save_entries(entries)
        self.build([OPEN, CLOSED])
        self.assertEqual(self.cells(OPEN.key)["strategy"], "U&R")

    def test_entries_survive_trades_leaving_the_workbook(self):
        self.build([OPEN, CLOSED])
        self.edit_in_excel("MSFT", J="EP", K="TML")
        self.build([OPEN])               # e.g. start_date moved past MSFT
        self.build([OPEN, CLOSED])       # ...and back
        self.assertEqual(self.cells(CLOSED.key)["strategy"], "EP")

    def test_queue_skips_journaled_duplicate_and_snoozed_trades(self):
        partial = Trade(entry_date=D, ticker="AAPL", entry_price=100, qty=4,
                        close_date=datetime(2026, 3, 3), close_price=110, pnl=40)
        other = Trade(entry_date=D, ticker="NVDA", entry_price=10, qty=1)
        self.build([OPEN, partial, CLOSED, other])
        self.edit_in_excel("MSFT", J="EP", K="TML")
        self.build([OPEN, partial, CLOSED, other])
        prompt._snooze([other.key])
        cards, context = prompt._find_unjournaled()
        self.assertEqual([c["key"] for c in cards], [OPEN.key])
        self.assertTrue(cards[0]["is_open"])
        self.assertEqual(context["nlv"], 10_000)
        all_cards, _ = prompt._find_unjournaled(ignore_snooze=True)
        self.assertEqual([c["key"] for c in all_cards], [OPEN.key, other.key])


if __name__ == "__main__":
    unittest.main()
