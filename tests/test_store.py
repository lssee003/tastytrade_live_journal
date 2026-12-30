"""Journal store: entries survive rebuilds, Excel edits are picked up, stale cells never win."""

import fcntl
import tempfile
import unittest
from datetime import datetime, timezone
from pathlib import Path
from unittest import mock

import openpyxl

from app.core import store
from app.core.models import Snapshot, Trade, trade_key
from app.journaling import gamify, prompt
from app.refresh import retry_workbook
from app.system.platform import parse_sync_blocker
from app.workbook import excel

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


class SyncStateTest(unittest.TestCase):
    def test_parse_sync_blocker(self):
        ok = "            isSyncPaused = 0;\n            isMostRecentVersionDownloaded = 1;\n            isUploading = 0;\n"
        self.assertIsNone(parse_sync_blocker(ok))
        self.assertIsNone(parse_sync_blocker(""))   # unreadable state: carry on
        self.assertEqual(parse_sync_blocker(ok.replace("isSyncPaused = 0", "isSyncPaused = 1")),
                         "OneDrive sync is paused")
        self.assertIn("newer cloud version",
                      parse_sync_blocker(ok.replace("Downloaded = 1", "Downloaded = 0")))

    def test_leftover_download_error_for_the_file_on_disk_is_not_a_blocker(self):
        out = ('            downloadingError = "contentVersionMismatch(77@2:sz:500, expected: 66@2:sz:480)";\n'
               '            isMostRecentVersionDownloaded = 0;\n            isUploaded = 1;\n')
        self.assertIsNone(parse_sync_blocker(out, inode=77))      # that download landed
        self.assertIn("newer cloud version", parse_sync_blocker(out, inode=66))
        self.assertIn("hasn't uploaded", parse_sync_blocker(
            out.replace("isUploaded = 1", "isUploaded = 0"), inode=77))
        self.assertIn("newer cloud version", parse_sync_blocker(out))
        paused = out + "            isSyncPaused = 1;\n"
        self.assertEqual(parse_sync_blocker(paused, inode=77), "OneDrive sync is paused")

    def test_flags_from_before_a_write_do_not_count(self):
        ok = '            contentModificationDate = "2026-12-20 18:15:13 +0000";\n            isUploaded = 1;\n'
        written = datetime(2026, 12, 20, 18, 15, 13, tzinfo=timezone.utc).timestamp()
        self.assertIsNone(parse_sync_blocker(ok, written + 0.6))   # sub-second mtime
        self.assertIn("picked up", parse_sync_blocker(ok, written + 5))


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
            mock.patch.object(store, "PENDING_FILE", tmp / "workbook_pending", create=True),
            mock.patch.object(gamify, "_STATS_FILE", tmp / "stats.json"),
            mock.patch.object(prompt, "_SNOOZE_FILE", tmp / "snoozes.json"),
            mock.patch.object(excel, "DATA_DIR", tmp),
            mock.patch.object(excel, "LIVE_JOURNAL_FILE", self.book),
            mock.patch.object(excel, "save_excel_workbook", lambda p: None),
            mock.patch.object(excel, "close_excel_workbook", lambda p: None),
            mock.patch.object(excel, "excel_has_unsaved_changes", lambda p: False),
            mock.patch.object(excel, "reopen_in_excel", lambda p: None),
            mock.patch.object(excel.time, "sleep", lambda s: None),
            mock.patch.object(excel, "wait_for_cloud_sync", lambda p, t, w=None: None),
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
        from app.workbook.sheets.trade_log import read_entries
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

    def test_paused_sync_leaves_workbook_but_records_stops(self):
        self.build([OPEN, CLOSED])
        self.edit_in_excel("MSFT", J="EP")
        before = self.book.read_bytes()
        snap = store.load_snapshot()
        snap.stop_orders = {"AAPL": 95.0}
        with mock.patch.object(excel, "wait_for_cloud_sync", lambda p, t, w=None: "OneDrive sync is paused"), \
             self.assertLogs("journal", level="WARNING"):
            excel.create_live_journal(snap)
        self.assertEqual(self.book.read_bytes(), before)
        self.assertEqual(store.load_entries()[OPEN.key]["init_sl"], 95.0)
        self.build([OPEN, CLOSED], stops={"AAPL": 95.0})   # sync back: Excel edit merged
        self.assertEqual(self.cells(CLOSED.key)["strategy"], "EP")

    def test_blocked_workbook_is_retried_from_the_latest_snapshot(self):
        self.build([CLOSED])
        before = self.book.read_bytes()
        retry_workbook()                        # nothing pending: leaves it alone
        self.assertEqual(self.book.read_bytes(), before)
        snap = store.load_snapshot()
        with mock.patch.object(excel, "wait_for_cloud_sync", lambda p, t, w=None: "paused"), \
             self.assertLogs("journal", level="WARNING"):
            excel.create_live_journal(snap)
            self.assertTrue(store.workbook_pending())
            retry_workbook()                    # still blocked: stays pending
        self.assertTrue(store.workbook_pending())
        self.assertEqual(self.book.read_bytes(), before)
        snap.trades = [OPEN, CLOSED]            # a new trade arrives meanwhile
        store.save_snapshot(snap)
        retry_workbook()
        self.assertFalse(store.workbook_pending())
        self.assertIsNotNone(self.cells(OPEN.key))

    def test_cloud_copy_landing_on_rebuild_is_rebuilt_over(self):
        self.build([OPEN, CLOSED])
        self.edit_in_excel("MSFT", J="EP")      # Excel's save, still downloading
        cloud = self.book.read_bytes()
        with store.locked():                    # journal window saves a card meanwhile
            entries = store.load_entries()
            store.apply_cards(entries, [(OPEN.key, {"is_open": True, "strategy": "U&R"})])
            store.save_entries(entries)
        landed = []

        def wait(path, timeout, written_at=None):
            if written_at is not None and not landed:   # first post-write wait
                landed.append(True)
                path.write_bytes(cloud)
            return None

        with mock.patch.object(excel, "wait_for_cloud_sync", wait), \
             self.assertLogs("journal", level="WARNING") as logs:
            excel.create_live_journal(store.load_snapshot())
        self.assertEqual(len(logs.records), 1)  # second build stuck
        self.assertEqual(self.cells(CLOSED.key)["strategy"], "EP")
        # The cloud copy predates the card; its blank cell isn't an Excel edit.
        self.assertEqual(self.cells(OPEN.key)["strategy"], "U&R")

    def save_card(self, trade, **data):
        with store.locked():
            entries = store.load_entries()
            store.apply_cards(entries, [(trade.key, {"is_open": trade.is_open, **data})])
            store.save_entries(entries)

    def test_older_copy_coming_back_does_not_erase_a_card(self):
        self.build([OPEN, CLOSED], stops={"AAPL": 95.0})
        self.edit_in_excel("MSFT", J="EP")      # a real edit, made in the older copy
        old_copy = self.book.read_bytes()
        self.save_card(OPEN, sl=94.0, strategy="BREAKOUT", rationale="VCP", stars=4)
        self.build([OPEN, CLOSED], stops={"AAPL": 95.0})
        self.book.write_bytes(old_copy)         # OneDrive/Excel puts it back
        self.build([OPEN, CLOSED], stops={"AAPL": 95.0})
        got = self.cells(OPEN.key)
        self.assertEqual((got["strategy"], got["rationale"], got["stars"], got["init_sl"]),
                         ("BREAKOUT", "VCP", 4, 94.0))
        self.assertEqual(self.cells(CLOSED.key)["strategy"], "EP")

    def test_edit_already_picked_up_is_not_replayed_over_a_newer_card(self):
        self.build([OPEN, CLOSED])
        self.edit_in_excel("AAPL", J="EP")
        old_copy = self.book.read_bytes()
        self.build([OPEN, CLOSED])              # picks up EP
        self.save_card(OPEN, strategy="U&R")
        self.build([OPEN, CLOSED])
        self.book.write_bytes(old_copy)
        self.build([OPEN, CLOSED])
        self.assertEqual(self.cells(OPEN.key)["strategy"], "U&R")

    def test_workbook_from_an_unknown_build_never_changes_entries(self):
        self.build([OPEN, CLOSED])
        self.save_card(OPEN, strategy="U&R")
        store.WRITTEN_FILE.write_text('{"2026-03-02|AAPL": {"strategy": "U&R"}}')  # old format
        with self.assertLogs("journal", level="WARNING"):
            excel.create_live_journal(store.load_snapshot())
        self.assertEqual(self.cells(OPEN.key)["strategy"], "U&R")

    def test_card_can_be_saved_while_a_refresh_waits_on_onedrive(self):
        self.build([OPEN, CLOSED])
        free = []

        def wait(*_):
            with open(store.DATA_DIR / ".lock", "w") as f:
                try:
                    fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
                    free.append(True)
                except BlockingIOError:
                    free.append(False)
                    return
            self.save_card(OPEN, strategy="U&R")

        with mock.patch.object(excel, "wait_for_cloud_sync", wait), \
             mock.patch.object(excel.time, "sleep", wait):
            excel.create_live_journal(store.load_snapshot())
        self.assertEqual(free, [True] * 3)      # before the write, after it, settling
        self.build([OPEN, CLOSED])
        self.assertEqual(self.cells(OPEN.key)["strategy"], "U&R")

    def test_card_is_on_disk_before_the_window_closes(self):
        on_disk = []

        class Window:
            skipped = []

            def __init__(self, trades, context, on_save):
                self.on_save = on_save

            def run(self):
                self.on_save(OPEN.key, {"is_open": True, "strategy": "EP"})
                on_disk.append(store.load_entries()[OPEN.key]["strategy"])

        with mock.patch("app.journaling.prompt_ui.JournalWindow", Window), \
             mock.patch.object(prompt, "_spawn") as spawn:
            prompt._journal([{"key": OPEN.key}], {})
        self.assertEqual(on_disk, ["EP"])
        spawn.assert_called_once_with("--rebuild")

    def test_waits_for_excel_save_to_download_first(self):
        self.build([OPEN, CLOSED])
        waits = []
        with mock.patch.object(excel, "excel_has_unsaved_changes", lambda p: True), \
             mock.patch.object(excel, "wait_for_cloud_sync",
                               lambda p, t, w=None: waits.append(w)):
            excel.create_live_journal(store.load_snapshot())
        self.assertIsNotNone(waits[0])          # save time passed to the first wait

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
