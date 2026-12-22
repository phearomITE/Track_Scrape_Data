import unittest
from datetime import datetime
from zoneinfo import ZoneInfo
from pathlib import Path
from unittest.mock import patch
from openpyxl import load_workbook
import test_gp_daily_so as fixtures
from banner_tracker.gp_daily_export import export_report_gp_daily
from banner_tracker.gp_so_roster import require_report_coverage
PROJECT=fixtures.PROJECT
NOW=datetime(2026,11,3,20,45,tzinfo=ZoneInfo('Asia/Phnom_Penh'))

class ExactSelectedDatesTests(unittest.TestCase):
    def setUp(self):
        self.f=fixtures.GpDailySoTests('test_uploaded_master_counts');self.f.setUp()
        self.roster=self.f.roster([['R1','CA1','one',101,'Person One',None,'SO',1],['R1','CA1','two',102,'Person Two',None,'SS',1]])
        self.out=self.f.root/'exports';self.out.mkdir()
        with self.f.db.connect() as con:
            for day in ['2026-11-01','2026-11-02','2026-11-03']:
                con.executemany('INSERT INTO scrape_coverage VALUES (?,?,?,?)',[('OUTLET_VISIT',g['group_id'],day,day+'T20:30:00+07:00') for g in self.f.groups.values()])
        self.f.report(101,day='2026-11-03',message=3,gps=True)
        self.f.report(101,day='2026-11-02',message=2,gps=True)
        self.f.report(102,day='2026-11-02',message=22,gps=False)
        self.a=patch('banner_tracker.gp_so_roster.local_now',return_value=NOW);self.a.start()
        self.b=patch('banner_tracker.gp_scan_snapshot.local_now',return_value=NOW);self.b.start()
    def tearDown(self):self.a.stop();self.b.stop();self.f.tearDown()
    def export(self,start,end):
        return export_report_gp_daily(self.f.db,self.out,start,end,PROJECT/'templates/Simple-Report GP.xlsx',PROJECT/'templates/R1-R8-Master List.xlsx',so_master_path=self.f.path)
    def test_single_today_creates_only_one_workbook_and_al_is_filled(self):
        paths=self.export('2026-11-03','2026-11-03')
        self.assertEqual([p.name for p in self.out.iterdir()],['report_gp_2026-11-03.xlsx'])
        w=load_workbook(paths[0]);s=w['Report GP']
        self.assertEqual(s['F10'].value,s['D10'].value+s['E10'].value-1);self.assertEqual(s['G10'].value,'=D10+E10-F10')
        self.assertEqual(s['F18'].value,'=SUM(F10:F17)')
        self.assertEqual(s['B3'].value,'Date:03.11.2026');self.assertEqual(s.row_dimensions[3].height,22)
        self.assertNotIn('pending',s['B3'].value.lower())
        rows=[r for r in w['Pin Detail'].iter_rows(min_row=2,values_only=True) if r[16]=='Attendance']
        self.assertEqual({r[15] for r in rows},{'Active','AL'})
        self.assertTrue((self.f.root/'gp_export_audits'/'report_gp_2026-11-03_Scan_Coverage.csv').is_file())
        w.close()
    def test_range_creates_three_exact_daily_files_including_today(self):
        paths=self.export('2026-11-01','2026-11-03')
        self.assertEqual([p.name for p in paths],[f'report_gp_2026-11-{d:02}.xlsx' for d in [1,2,3]])
        self.assertEqual(sorted(p.name for p in self.out.iterdir()),sorted(p.name for p in paths))
        for day,p in enumerate(paths,1):
            w=load_workbook(p);self.assertEqual(w['Report GP']['F10'].value,w['Report GP']['D10'].value+w['Report GP']['E10'].value-[0,2,1][day-1])
            self.assertEqual(w['Report GP']['J10'].value,[0,1,1][day-1]);w.close()
    def test_selected_past_date_does_not_wait_for_post_midnight_scan(self):
        require_report_coverage(self.f.db,'2026-11-01','2026-11-03',selected_date_mode=True)
        with self.assertRaises(RuntimeError):require_report_coverage(self.f.db,'2026-11-01','2026-11-01')
    def test_future_and_missing_group_scans_are_not_fabricated(self):
        with self.assertRaises(RuntimeError):self.export('2026-11-04','2026-11-04')
        with self.f.db.connect() as con:con.execute("DELETE FROM scrape_coverage WHERE track='OUTLET_VISIT' AND report_date='2026-11-02' AND group_id=?",(self.f.groups['CA2']['group_id'],))
        with self.assertRaises(RuntimeError):self.export('2026-11-01','2026-11-03')
        self.assertEqual(list(self.out.iterdir()),[])
    def test_old_gp_audits_move_but_unrelated_reports_stay(self):
        old=self.out/'report_gp_2026-11-02_AL_Audit.csv';old.write_text('old audit')
        other=self.out/'other.csv';other.write_text('unrelated')
        self.export('2026-11-03','2026-11-03')
        self.assertFalse(old.exists());self.assertEqual((self.f.root/'gp_export_audits'/old.name).read_text(),'old audit')
        self.assertTrue(other.exists())
    def test_audit_collisions_preserve_both_versions(self):
        audit=self.f.root/'gp_export_audits';audit.mkdir()
        name='report_gp_2026-11-02_AL_Audit.csv';(audit/name).write_text('already archived');(self.out/name).write_text('older sidecar')
        self.export('2026-11-03','2026-11-03')
        self.assertEqual((audit/name).read_text(),'already archived')
        self.assertEqual(len(list(audit.glob('report_gp_2026-11-02_AL_Audit.previous-*.csv'))),1)
