import sqlite3
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

from warehouse.etl.run import open_sqlite_source


class MissingSqliteSourceTests(unittest.TestCase):
    def test_missing_source_uses_empty_history_only_connection(self):
        with tempfile.TemporaryDirectory() as directory:
            config = SimpleNamespace(
                source_sqlite=Path(directory) / "missing.db",
                allow_missing_sqlite_source=True,
            )
            connection, mode = open_sqlite_source(config)
            try:
                self.assertEqual(mode, "HISTORY_ONLY_NO_SQLITE")
                tables = connection.execute(
                    "SELECT name FROM sqlite_master WHERE type='table'"
                ).fetchall()
                self.assertEqual(tables, [])
            finally:
                connection.close()

    def test_existing_source_is_opened(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "banner_tracking.db"
            with sqlite3.connect(path) as connection:
                connection.execute("CREATE TABLE banner_forms(id INTEGER)")
            config = SimpleNamespace(
                source_sqlite=path,
                allow_missing_sqlite_source=True,
            )
            connection, mode = open_sqlite_source(config)
            try:
                self.assertEqual(mode, "LIVE_SQLITE")
                self.assertIsNotNone(
                    connection.execute(
                        "SELECT name FROM sqlite_master WHERE name='banner_forms'"
                    ).fetchone()
                )
            finally:
                connection.close()


if __name__ == "__main__":
    unittest.main()
