from pathlib import Path
import tempfile
import unittest
from banner_tracker.database import Database
from banner_tracker.coverage_audit import audit_outlet_coverage
from main import parser


class PartialDayTests(unittest.TestCase):
    def test_morning_scan_is_not_full_day(self):
        with tempfile.TemporaryDirectory() as tmp:
            db=Database(Path(tmp)/'test.db')
            db.upsert_group(123,'R2-KSV5','R2','KSV5','EXECUTION')
            with db.connect() as con:
                con.execute("INSERT INTO scrape_coverage VALUES('OUTLET_VISIT',123,'2026-09-04','2026-09-04T03:04:02+00:00')")
            self.assertEqual(db.missing_track_ranges('OUTLET_VISIT','2026-09-04','2026-09-04'), [('2026-09-04','2026-09-04')])
            row=audit_outlet_coverage(db,'2026-09-04','2026-09-04')[0]
            self.assertEqual(row['scan_status'],'PARTIAL_DAY')
            self.assertEqual(row['saved_reports'],0)
            with db.connect() as con:
                con.execute("UPDATE scrape_coverage SET completed_at='2026-09-04T17:00:00+00:00'")
            self.assertEqual(db.missing_track_ranges('OUTLET_VISIT','2026-09-04','2026-09-04'), [])
            self.assertEqual(audit_outlet_coverage(db,'2026-09-04','2026-09-04')[0]['scan_status'],'SCANNED_AFTER_DAY_END')

    def test_new_commands(self):
        for command in ('scrape_outlet_visit','audit_outlet_visit'):
            args=parser().parse_args([command,'--from','2026-09-04','--to','2026-09-04'])
            self.assertEqual(args.command,command)
