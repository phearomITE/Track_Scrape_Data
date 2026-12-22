"""Report-based full-day GP attendance regression tests."""
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from banner_tracker.database import Database
from banner_tracker.groups import DEALER_TO_REGION
from banner_tracker.gp_daily_export import export_report_gp_daily
from banner_tracker.gp_so_roster import load_so_roster, headcounts, reconcile_so_attendance, require_report_coverage
from banner_tracker.report_gp_exporter import export_report_gp
from banner_tracker.team_talk import capture_team_talk

PROJECT=Path(__file__).resolve().parents[1]


class GpDailySoTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.root=Path(self.tmp.name)
        self.db=Database(self.root/'data.db');self.path=self.root/'SO_List.xlsx'
        self.groups={}
        with self.db.connect() as con:
            for i,(d,r) in enumerate(DEALER_TO_REGION.items(),1):
                gid=-100000-i;self.groups[d]={'group_id':gid,'dealer':d}
                con.execute('INSERT INTO telegram_groups VALUES (?,?,?,?,?,?,?)',(gid,d,r,d,'EXECUTION',1,'2026-10-23'))
                for day in range(1,23):
                    con.execute('INSERT INTO scrape_coverage VALUES (?,?,?,?)',('OUTLET_VISIT',gid,f'2026-10-{day:02}','2026-10-27T00:00:00+07:00'))

    def tearDown(self):self.tmp.cleanup()

    def roster(self,rows):
        w=Workbook();s=w.active;s.title='SO List'
        s.append(['Region','Dealer','Employee ID','Telegram ID','Real Name','Username','Position','Active'])
        for r in rows:s.append(r)
        w.save(self.path);w.close();return load_so_roster(self.path)

    def report(self,identity,*,day='2026-10-22',dealer='CA1',message=1,stamp=None,gps=False):
        with self.db.connect() as con:
            con.execute('''INSERT INTO outlet_visits (group_id,message_id,submitted_at,sender_id,sender_name,region,dealer,parse_status,latitude,longitude,gps_status)
                VALUES (?,?,?,?,?,?,?,'OK',?,?,?)''',(self.groups[dealer]['group_id'],message,stamp or day+'T08:00:00+07:00',identity,'Different Telegram Name',DEALER_TO_REGION[dealer],dealer,11.5 if gps else None,104.9 if gps else None,'GPS_MATCHED' if gps else 'GPS_MISSING'))

    def test_uploaded_master_counts(self):
        roster=load_so_roster(PROJECT/'templates/SO_List.xlsx');regions,_=headcounts(roster)
        self.assertEqual(sum(sum(c.values()) for c in regions.values()),249)
        self.assertNotIn(('CA8','993336444'),roster)
        self.assertIn(('CA8','1482523655'),roster)

    def test_report_overrides_team_talk_al_and_missing_yes_without_gps(self):
        roster=self.roster([['R1','CA1','one',101,'Person One',None,'SO',1],['R1','CA1','two',102,'Person Two',None,'SS',1]])
        capture_team_talk(self.db,self.groups['CA1'],1,datetime(2026,10,22),
            'Morning Talk\nDate:22.10.2026\n*Attain\n1.Person One AL\n2.Person Two Yes')
        self.report(101)
        result,absent,rows,audit=reconcile_so_attendance(self.db,roster,'2026-10-22','2026-10-22')
        self.assertEqual(result['Region']['R1'],1)
        self.assertNotIn(('2026-10-22','CA1','101'),absent)
        self.assertIn(('2026-10-22','CA1','102'),absent) # Yes without a report is AL.
        self.assertEqual(next(a for a in audit if a['Telegram ID']=='101')['Status'],'ACTIVE_REPORT')

    def test_other_dealer_and_timezone_boundary_are_active(self):
        roster=self.roster([['R1','CA1','one',101,'Person One',None,'SO',1]])
        self.report(101,dealer='CA2',stamp='2026-10-21T18:30:00+00:00') # 22-Oct Cambodia
        self.report(101,dealer='CA2',stamp='2026-10-22T23:30:00+00:00',message=2) # 23-Oct
        result,absent,_,_=reconcile_so_attendance(self.db,roster,'2026-10-22','2026-10-22')
        self.assertEqual(result['Dealer']['CA1'],0)
        self.assertFalse(absent)

    def test_233_minus_220_and_independent_days(self):
        roster=self.roster([['R1','CA1',str(i),10000+i,f'Person {i:03}',None,'SO',1] for i in range(1,234)])
        for i in range(1,221):self.report(10000+i,message=i)
        self.report(10001,message=999) # repeated reports do not inflate Active.
        results,absent,rows,_=reconcile_so_attendance(self.db,roster,'2026-10-21','2026-10-22')
        r21=next(r for r in rows if r['Scope']=='Region' and r['Key']=='R1' and r['Date']=='2026-10-21')
        r22=next(r for r in rows if r['Scope']=='Region' and r['Key']=='R1' and r['Date']=='2026-10-22')
        self.assertEqual((r21['Active Reports'],r21['AL']),(0,233))
        self.assertEqual((r22['Active Reports'],r22['AL']),(220,13))

    def test_shared_identity_unique_in_region(self):
        roster=self.roster([['R1',d,'one',101,'Person One',None,'SS',1] for d in ['CA1','CA2']])
        self.report(101,dealer='CA1')
        results,absent,_,_=reconcile_so_attendance(self.db,roster,'2026-10-22','2026-10-22')
        self.assertEqual(results['Region']['R1'],0)
        self.assertEqual(results['Dealer']['CA2'],0)
        self.assertFalse(absent)

    def test_full_day_coverage_required_and_team_talk_scan_cannot_substitute(self):
        require_report_coverage(self.db,'2026-10-22','2026-10-22')
        with self.db.connect() as con:
            con.execute("UPDATE scrape_coverage SET completed_at='2026-10-22T12:00:00+07:00' WHERE group_id=? AND report_date='2026-10-22'",(self.groups['CA1']['group_id'],))
        with self.assertRaises(RuntimeError):require_report_coverage(self.db,'2026-10-22','2026-10-22')
        with self.assertRaises(RuntimeError):require_report_coverage(self.db,'2099-01-01','2099-01-01')

    def test_ten_files_have_ten_single_day_calls(self):
        self.roster([['R1','CA1','one',101,'Person One',None,'SO',1]])
        def fake(db,path,start,end,*args,**kw):
            self.assertEqual(start,end);return path
        with patch('banner_tracker.gp_daily_export.export_report_gp',side_effect=fake) as export:
            paths=export_report_gp_daily(self.db,self.root,'2026-10-01','2026-10-10','x','x',so_master_path=self.path)
        self.assertEqual(len(paths),10);self.assertEqual(export.call_count,10)
        self.assertEqual(paths[-1].name,'report_gp_2026-10-10.xlsx')

    def test_export_never_marks_a_report_sender_al(self):
        self.roster([['R1','CA1','one',101,'Person One',None,'SO',1],['R1','CA1','two',102,'Person Two',None,'SS',1]])
        self.report(101,gps=True)
        out=self.root/'report_gp_2026-10-22.xlsx'
        export_report_gp(self.db,out,'2026-10-22','2026-10-22',PROJECT/'templates/Simple-Report GP.xlsx',PROJECT/'templates/R1-R8-Master List.xlsx',so_master_path=self.path)
        w=load_workbook(out);self.assertEqual(w['Report GP']['F10'].value,1)
        self.assertEqual(w['Pin Detail']['P2'].value, 'Active')
        self.assertEqual(w['Report with Dealer']['F75'].value,"='Report GP'!F18")
        w.close()
        self.assertIn('Active Reports',(self.root/'report_gp_2026-10-22_Attendance_Reconciliation.csv').read_text(encoding='utf-8-sig'))


    def test_234_roster_230_senders_gives_four_filterable_al_rows(self):
        self.roster([['R1','CA1',str(i),10000+i,f'Person {i:03}',None,'SO',1] for i in range(1,235)])
        for i in range(1,231):
            self.report(10000+i,message=i,gps=(i==1))
        self.report(10001,message=998,gps=True) # repeat visit is not another active SO
        self.report(999999,message=999,gps=True) # non-roster reporter is NOT auto-enrolled
        out=self.root/'234.xlsx'
        export_report_gp(self.db,out,'2026-10-22','2026-10-22',PROJECT/'templates/Simple-Report GP.xlsx',PROJECT/'templates/R1-R8-Master List.xlsx',so_master_path=self.path)
        w=load_workbook(out);pins=w['Pin Detail']
        self.assertEqual([pins.cell(1,c).value for c in (16,17,18)],['AL Status','Row Type','Employee ID'])
        all_rows=list(pins.iter_rows(min_row=2,values_only=True))
        attendance=[r for r in all_rows if r[16]=='Attendance']
        visits=[r for r in all_rows if r[16]=='Outlet Visit']
        self.assertEqual(len(attendance),234)
        self.assertEqual(sum(r[15]=='Active' for r in attendance),230)
        self.assertEqual(sum(r[15]=='AL' for r in attendance),4)
        self.assertEqual(len({r[4] for r in attendance}),234)
        self.assertTrue(all(all(r[c] is None for c in range(5,15)) for r in attendance))
        self.assertFalse(any(r[15]=='AL' for r in visits))
        self.assertEqual(sum(r[15]=='Not in SO List' for r in visits),1)
        self.assertEqual(w['Report GP']['D10'].value,234)
        self.assertEqual(w['Report GP']['F10'].value,4)
        self.assertEqual(w['Report GP']['J10'].value,len(visits))
        self.assertEqual(w['Report with Dealer']['J10'].value,len(visits))
        self.assertEqual(pins.auto_filter.ref,f'A1:R{pins.max_row}')
        self.assertEqual(w['Report with Dealer']['F75'].value,"='Report GP'!F18")
        self.assertEqual(w['Report with Dealer']['F10'].value,4)
        w.close()

    def test_daily_files_show_same_so_al_then_active_without_inflating_visits(self):
        self.roster([['R1','CA1','one',101,'Person One',None,'SO',1],['R1','CA1','two',102,'Person Two',None,'SS',1]])
        self.report(101,gps=True)
        paths=export_report_gp_daily(self.db,self.root/'exports','2026-10-21','2026-10-22',PROJECT/'templates/Simple-Report GP.xlsx',PROJECT/'templates/R1-R8-Master List.xlsx',so_master_path=self.path)
        self.assertEqual(len(paths),2)
        for index,path in enumerate(paths):
            w=load_workbook(path);rows=list(w['Pin Detail'].iter_rows(min_row=2,values_only=True))
            ledger=[r for r in rows if r[16]=='Attendance']
            self.assertEqual(len(ledger),2)
            self.assertTrue(all(r[0].date().isoformat()==f'2026-10-{21+index}' for r in ledger))
            person=next(r for r in ledger if r[4]=='101')
            self.assertEqual(person[15],'AL' if index==0 else 'Active')
            self.assertEqual(w['Report GP']['J10'].value,index)
            w.close()

    def test_shared_supervisor_attendance_is_unique_per_dealer_and_region(self):
        self.roster([['R1',d,'one',101,'Shared Person',None,'SS',1] for d in ['CA1','CA2']])
        self.report(101,dealer='CA3',gps=True)
        out=self.root/'shared.xlsx'
        export_report_gp(self.db,out,'2026-10-22','2026-10-22',PROJECT/'templates/Simple-Report GP.xlsx',PROJECT/'templates/R1-R8-Master List.xlsx',so_master_path=self.path)
        w=load_workbook(out);rows=[r for r in w['Pin Detail'].iter_rows(min_row=2,values_only=True) if r[16]=='Attendance']
        self.assertEqual({(r[2],r[4],r[15]) for r in rows},{('CA1','101','Active'),('CA2','101','Active')})
        self.assertEqual(w['Report GP']['E10'].value,1)
        self.assertEqual(w['Report GP']['F10'].value,0)
        w.close()

    def test_roster_audit_explains_inactive_and_duplicate_source_rows(self):
        self.roster([['R1','CA1','one',101,'Person One',None,'SO',1],['R1','CA1','one',101,'Person One',None,'SO',1],['R1','CA1','old',101,'Person One',None,'SO',0]])
        rows=[];roster=load_so_roster(self.path,audit=rows)
        self.assertEqual(len(roster),1)
        self.assertEqual([r['Eligibility'] for r in rows],['ELIGIBLE','DUPLICATE_ASSIGNMENT','EXCLUDED_INACTIVE'])


if __name__=='__main__':unittest.main()
