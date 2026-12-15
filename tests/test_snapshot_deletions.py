import ast
import hashlib
import json
import sqlite3
import unittest
from pathlib import Path

from warehouse.etl.banner_snapshot import compare_banner_totals, source_banner_totals

ROOT = Path(__file__).resolve().parents[1]


class Result:
    def __init__(self, cursor):
        self.cursor = cursor
    def scalar(self):
        row = self.cursor.fetchone()
        return row[0] if row else None


class Target:
    """Execute snapshot loading against SQLite with PostgreSQL syntax adapted."""
    def __init__(self):
        self.db = sqlite3.connect(':memory:')
        self.db.create_function('now', 0, lambda: '2026-10-09')
        for schema in ('bronze', 'control'):
            self.db.execute(f"ATTACH DATABASE ':memory:' AS {schema}")
        self.db.executescript('''
            CREATE TABLE bronze.source_record(source_table,source_key,source_timestamp,payload,row_hash,batch_id,ingested_at,PRIMARY KEY(source_table,source_key));
            CREATE TABLE bronze.source_record_history(source_table,source_key,source_timestamp,payload,row_hash,batch_id,ingested_at,PRIMARY KEY(source_table,source_key,row_hash));
            CREATE TABLE control.etl_watermark(source_name PRIMARY KEY,watermark_value,updated_at,batch_id);
        ''')
    def begin(self):
        return self
    def __enter__(self):
        return self
    def __exit__(self, *args):
        self.db.commit()
    def execute(self, sql, params=()):
        sql = sql.replace('CAST(:payload AS jsonb)', ':payload').replace(' ON COMMIT DROP', '')
        sql = sql.replace('TRUNCATE etl_current_keys', 'DELETE FROM etl_current_keys')
        sql = sql.replace('DELETE FROM bronze.source_record r', 'DELETE FROM bronze.source_record AS r')
        cursor = self.db.executemany(sql, params) if isinstance(params, list) else self.db.execute(sql, params)
        return Result(cursor)


class SnapshotDeletionTests(unittest.TestCase):
    def test_incremental_load_removes_deleted_and_renamed_keys_but_keeps_audit(self):
        # Load the real loader functions without the unavailable PG driver.
        tree = ast.parse((ROOT / 'warehouse/etl/run.py').read_text())
        names = {'hash_row', 'source_key', 'source_rows', 'chunks', 'load_bronze'}
        nodes = [node for node in tree.body if isinstance(node, ast.FunctionDef) and node.name in names]
        specs = next(node for node in tree.body if isinstance(node, ast.Assign)
                     and any(isinstance(t, ast.Name) and t.id == 'SOURCE_SPECS' for t in node.targets))
        namespace = dict(hashlib=hashlib, json=json, text=lambda sql: sql,
                         has_meaningful_banner_text=lambda text: bool(text))
        exec(compile(ast.Module(body=[specs, *nodes], type_ignores=[]), '<loader>', 'exec'), namespace)
        source = sqlite3.connect(':memory:')
        source.row_factory = sqlite3.Row
        source.executescript('''
            CREATE TABLE banner_details(group_id,message_id,banner_name,quantity,status);
            INSERT INTO banner_details VALUES(1,1,'CB Wedding',1,'OK'),(1,2,'Dazz',2,'OK');
        ''')
        target = Target()
        namespace['load_bronze'](target, source, 'batch1', False, 2)
        source.execute("DELETE FROM banner_details")
        source.execute("INSERT INTO banner_details VALUES(1,1,'CB Lite',1,'OK')")
        namespace['load_bronze'](target, source, 'batch2', False, 2)
        rows = target.db.execute('SELECT source_key FROM bronze.source_record').fetchall()
        self.assertEqual(rows, [('1|1|CB Lite|OK',)])
        self.assertEqual(target.db.execute('SELECT count(*) FROM bronze.source_record_history').fetchone()[0], 3)
        source.close()
        target.db.close()

    def test_daily_reconciliation_rejects_offsetting_differences(self):
        expected = {('2026-10-01', 'CA1'): 67, ('2026-10-06', 'CA1'): 103}
        actual = {('2026-10-01', 'CA1'): 68, ('2026-10-06', 'CA1'): 102}
        result = compare_banner_totals(expected, actual)
        self.assertEqual(result['difference'], 0)
        self.assertEqual(result['status'], 'FAIL')
        self.assertEqual(len(result['mismatches']), 2)

    def test_uploaded_source_matches_workbook_by_day_and_dealer(self):
        import openpyxl
        from banner_tracker.exporter import DEPLOYED_BRAND_LABELS
        source_path = ROOT / 'data/banner_tracking.db'
        workbook_path = ROOT / "exports/All Banner Tracking in Oct'26.xlsx"
        if not source_path.exists() or not workbook_path.exists():
            self.skipTest('Uploaded snapshot not present')
        source = sqlite3.connect(source_path)
        source.row_factory = sqlite3.Row
        expected = {k: v for k, v in source_banner_totals(source).items() if k[0].startswith('2026-10')}
        source.close()
        wb = openpyxl.load_workbook(workbook_path)
        ws, support = wb['Deployed_Telegram'], wb['_Banner_Formula_Data']
        actual = {}
        for row in range(3, ws.max_row + 1):
            submitted = ws.cell(row, 13).value
            if submitted is None:
                continue
            key = (submitted.date().isoformat(), ws.cell(row, 3).value)
            quantity = sum(support.cell(row-1, column).value or 0 for column in range(4, support.max_column+1))
            actual[key] = actual.get(key, 0) + quantity
        wb.close()
        self.assertEqual(compare_banner_totals(expected, actual)['status'], 'PASS')

