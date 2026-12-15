import sqlite3
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from warehouse.sqlite_snapshot import snapshot_sqlite, _backup


class SQLiteSnapshotTests(unittest.TestCase):
    def test_backup_includes_live_uncheckpointed_rows(self):
        with tempfile.TemporaryDirectory() as directory:
            source=Path(directory)/'source.db'; output=Path(directory)/'output.db'
            writer=sqlite3.connect(source)
            try:
                writer.execute('PRAGMA journal_mode=WAL'); writer.execute('PRAGMA wal_autocheckpoint=0')
                writer.execute('CREATE TABLE reports(day TEXT,quantity INTEGER)'); writer.commit()
                writer.execute('PRAGMA wal_checkpoint(TRUNCATE)')
                writer.execute("INSERT INTO reports VALUES('2026-10-13',34)"); writer.commit()
                self.assertTrue(Path(str(source)+'-wal').exists())
                self.assertEqual(snapshot_sqlite(source,output),'SQLITE_BACKUP')
                with sqlite3.connect(output) as result:
                    self.assertEqual(result.execute('SELECT sum(quantity) FROM reports').fetchone()[0],34)
            finally:
                writer.close()

    def test_windows_fallback_copies_wal_instead_of_only_main_file(self):
        with tempfile.TemporaryDirectory() as directory:
            source=Path(directory)/'source.db'; output=Path(directory)/'output.db'
            writer=sqlite3.connect(source)
            try:
                writer.execute('PRAGMA journal_mode=WAL'); writer.execute('PRAGMA wal_autocheckpoint=0')
                writer.execute('CREATE TABLE reports(quantity INTEGER)'); writer.commit()
                writer.execute('PRAGMA wal_checkpoint(TRUNCATE)')
                writer.execute('INSERT INTO reports VALUES(21)'); writer.commit()
                calls=[]
                def simulated_mount(src,dst):
                    calls.append(src)
                    if len(calls)==1:raise sqlite3.OperationalError('read-only mount')
                    _backup(src,dst)
                with patch('warehouse.sqlite_snapshot._backup',side_effect=simulated_mount):
                    self.assertEqual(snapshot_sqlite(source,output),'STABLE_DB_WAL_COPY')
                with sqlite3.connect(output) as result:
                    self.assertEqual(result.execute('SELECT sum(quantity) FROM reports').fetchone()[0],21)
            finally:
                writer.close()
