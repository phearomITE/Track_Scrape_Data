import sqlite3
import tempfile
import unittest
from pathlib import Path
from warehouse.source_check import check_source


class SourceDateCheckTests(unittest.TestCase):
    def test_old_database_cannot_pass_requested_cutoff(self):
        with tempfile.TemporaryDirectory() as directory:
            path=Path(directory)/'tracker.db'
            with sqlite3.connect(path) as con:
                con.execute('CREATE TABLE banner_forms(submitted_at TEXT)')
                con.execute("INSERT INTO banner_forms VALUES('2026-10-10T19:04:31+07:00')")
            self.assertEqual(check_source(path,'2026-10-13')['status'],'FAIL')
            with sqlite3.connect(path) as con:
                con.execute("INSERT INTO banner_forms VALUES('2026-10-13T18:47:24+07:00')")
            self.assertEqual(check_source(path,'2026-10-13')['status'],'PASS')
