"""config.json: the template must never pass for a filled-in one."""

import json
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from app.core import settings


class ConfigTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.file = Path(tmp.name) / "config.json"
        patch = mock.patch.object(settings, "CONFIG_FILE", self.file)
        patch.start()
        self.addCleanup(patch.stop)

    def test_shipped_template_holds_only_placeholders_and_is_rejected(self):
        template = settings.ROOT / "config" / "config.example.json"
        values = json.loads(template.read_text())
        for field in ("client_id", "client_secret", "account_number"):
            self.assertTrue(values[field].startswith("YOUR_"), field)
        self.assertEqual(values["refresh_token"], "")
        self.file.write_text(template.read_text())
        with self.assertLogs("journal", "ERROR"), self.assertRaises(SystemExit):
            settings.load_config()

    def test_blank_or_missing_journal_file_uses_project_folder(self):
        default = settings.ROOT / "live_journal.xlsx"
        self.assertEqual(settings._journal_file(), default)
        for config in ({}, {"journal_file": ""}):
            self.file.write_text(json.dumps(config))
            self.assertEqual(settings._journal_file(), default)

    def test_journal_file_expands_home(self):
        self.file.write_text(json.dumps({"journal_file": "~/j.xlsx"}))
        self.assertEqual(settings._journal_file(), Path.home() / "j.xlsx")
