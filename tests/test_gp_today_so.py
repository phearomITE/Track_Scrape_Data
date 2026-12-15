import csv
import unittest
from datetime import datetime
from zoneinfo import ZoneInfo
from unittest.mock import patch
from pathlib import Path
from openpyxl import load_workbook
import test_gp_daily_so as fixtures
PROJECT = fixtures.PROJECT
from banner_tracker.gp_so_roster import require_report_coverage, reconcile_so_attendance
from banner_tracker.gp_daily_export import export_report_gp_daily
from banner_tracker.report_gp_exporter import export_report_gp

NOW = datetime(2026,10,22,12,0,tzinfo=ZoneInfo('Asia/Phnom_Penh'))

class TodaySnapshotTests(unittest.TestCase):
    def setUp(self):
        self.f=fixtures.GpDailySoTests('test_uploaded_master_counts');self.f.setUp()
        self.p1=patch('banner_tracker.gp_so_roster.local_now',return_value=NOW);self.p1.start()
        self.p2=patch('banner_tracker.gp_scan_snapshot.local_now',return_value=NOW);self.p2.start()
        with self.f.db.connect() as con:
            con.execute("UPDATE scrape_coverage SET completed_at='2026-10-22T10:00:00+07:00'")
        self.roster=self.f.roster([['R1','CA1','one',101,'Person One',None,'SO',1],['R1','CA1','two',102,'Person Two',None,'SS',1]])
        self.f.report(101,gps=True)
    def tearDown(self):
        self.p1.stop();self.p2.stop();self.f.tearDown()
    def test_today_needs_opt_in_and_scan_of_all_groups(self):
        with self.assertRaises(RuntimeError):require_report_coverage(self.f.db,'2026-10-22','2026-10-22')
        require_report_coverage(self.f.db,'2026-10-22','2026-10-22',allow_current_day=True)
        with self.f.db.connect() as con:
            con.execute("UPDATE scrape_coverage SET completed_at='2026-10-21T23:00:00+07:00' WHERE report_date='2026-10-22' AND group_id=?",(self.f.groups['CA2']['group_id'],))
        with self.assertRaises(RuntimeError):require_report_coverage(self.f.db,'2026-10-22','2026-10-22',allow_current_day=True)
    def test_future_is_rejected_even_with_snapshot(self):
        with self.assertRaises(RuntimeError):require_report_coverage(self.f.db,'2026-10-23','2026-10-23',allow_current_day=True)
    def test_today_pending_is_not_inferred_al(self):
        results,details,rows,audit=reconcile_so_attendance(self.f.db,self.roster,'2026-10-22','2026-10-22',allow_current_day=True)
        self.assertIsNone(results['Region']['R1']);self.assertFalse(details)
        self.assertEqual({a['Status'] for a in audit},{'ACTIVE_REPORT','PENDING_NO_REPORT_YET'})
        row=next(r for r in rows if r['Scope']=='Region' and r['Key']=='R1')
        self.assertEqual((row['Total Sales'],row['Active Reports'],row['AL'],row['Pending']),(2,1,None,1))
    def test_today_workbook_active_pending_formulas_totals_and_labels(self):
        path=export_report_gp_daily(self.f.db,self.f.root,'2026-10-22','2026-10-22',PROJECT/'templates/Simple-Report GP.xlsx',PROJECT/'templates/R1-R8-Master List.xlsx',so_master_path=self.f.path,allow_current_day_snapshot=True,selected_date_mode=False)[0]
        self.assertEqual(path.name,'report_gp_2026-10-22.xlsx')
        w=load_workbook(path);r=w['Report GP'];d=w['Report with Dealer']
        self.assertIn('As of',r['B3'].value);self.assertIn('Provisional',r['B3'].value)
        self.assertIsNone(r['F10'].value);self.assertIsNone(r['F18'].value);self.assertIsNone(d['F75'].value)
        self.assertEqual(r['G10'].value,'=D10+E10-1');self.assertEqual(d['G10'].value,'=D10+E10-1')
        self.assertEqual(d['G75'].value,"='Report GP'!G18")
        self.assertIn('Pending: 1',r['AR10'].value)
        attendance=[v for v in w['Pin Detail'].iter_rows(min_row=2,values_only=True) if v[16]=='Attendance']
        self.assertEqual({v[15] for v in attendance},{'Active','Pending'})
        self.assertEqual(len(attendance),2);w.close()
        with path.with_name(path.stem+'_Attendance_Reconciliation.csv').open(encoding='utf-8-sig') as stream:
            row=next(r for r in csv.DictReader(stream) if r['Scope']=='Region' and r['Key']=='R1')
        self.assertEqual((row['Active Reports'],row['AL'],row['Pending']),('1','','1'))
    def test_day_finalizes_after_midnight_and_a_fresh_scan(self):
        later=datetime(2026,10,23,1,0,tzinfo=NOW.tzinfo)
        with patch('banner_tracker.gp_so_roster.local_now',return_value=later):
            with self.assertRaises(RuntimeError):require_report_coverage(self.f.db,'2026-10-22','2026-10-22',allow_current_day=True)
            with self.f.db.connect() as con:con.execute("UPDATE scrape_coverage SET completed_at='2026-10-23T00:30:00+07:00' WHERE report_date='2026-10-22'")
            results,details,rows,audit=reconcile_so_attendance(self.f.db,self.roster,'2026-10-22','2026-10-22',allow_current_day=True)
            self.assertEqual(results['Region']['R1'],1);self.assertEqual(len(details),1)
            self.assertNotIn('PENDING_NO_REPORT_YET',{x['Status'] for x in audit})
    def test_range_includes_both_closed_day_and_today(self):
        paths=export_report_gp_daily(self.f.db,self.f.root,'2026-10-21','2026-10-22',PROJECT/'templates/Simple-Report GP.xlsx',PROJECT/'templates/R1-R8-Master List.xlsx',so_master_path=self.f.path,allow_current_day_snapshot=True,selected_date_mode=False)
        self.assertEqual(len(paths),2)
        w=load_workbook(paths[0]);self.assertEqual(w['Report GP']['F10'].value,w['Report GP']['D10'].value+w['Report GP']['E10'].value);w.close()
        w=load_workbook(paths[1]);self.assertIsNone(w['Report GP']['F10'].value);w.close()
