import csv
import json
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

from banner_tracker.database import Database
from banner_tracker.groups import EXPECTED_DEALERS
from banner_tracker.report_gp_exporter import export_report_gp
from banner_tracker.outlet_visit import parse_outlet_visit
from banner_tracker.team_talk import TEAM_TALK_TRACK, capture_team_talk, parse_team_talk

PROJECT = Path(__file__).resolve().parents[1]


class AttendanceReconciliationTests(unittest.TestCase):
    def test_yes_variants_and_split_status(self):
        for status in ('Yes', 'yes', '(YES)', ':yes', '\nYes'):
            talk = parse_team_talk(f'Morning Talk\nDate21.10.2026\n*Attain\n1.Person One {status}\n2.Person Two AL', 'CA1')
            self.assertEqual(talk.yes_names, ('Person One',))
            self.assertEqual(talk.names, ('Person Two',))

    def test_233_total_220_yes_is_13_al_with_no_double_count_and_repeat_safe(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            master = root / 'master.xlsx'
            wb = Workbook()
            ws = wb.active
            ws.title = 'Master Data'
            ws.append(['Region', 'Dealer', 'ID', 'Name', 'Position', 'Status'])
            ids = wb.create_sheet('List_Name_ID')
            ids.append(['ID', 'Name', 'Position', 'Telegram ID', 'Region'])
            for i in range(1,234):
                ws.append(['R1','CA1',i,f'Person {i:03}','Sales Officer','Active'])
                ids.append([i,f'Person {i:03}','Sales Officer',1000+i,'R1'])
            wb.save(master)
            wb.close()
            db = Database(root / 'test.db')
            groups = {}
            with db.connect() as con:
                for i, dealer in enumerate(EXPECTED_DEALERS['R1'], 1):
                    groups[dealer] = {'group_id': -100000-i, 'dealer': dealer}
                    con.execute("INSERT INTO telegram_groups VALUES (?,?,'R1',?,'EXECUTION',1,'2026-10-01')",
                                (-100000-i, dealer+' Execution', dealer))

            def save_day(day, yes_count):
                for dealer, group in groups.items():
                    names = '\n'.join(f'{i}.Person {i:03}: Yes' for i in range(1,yes_count+1)) if dealer=='CA1' else ''
                    if dealer == 'CA1':
                        names += '\n221.Person 221: AL\n234.Other Employee (ASS): Yes'
                    raw = f'Morning Talk\nDate:{day[8:]}.10.2026\n{dealer}:\n*Attain\n{names}\n1. Focus new product'
                    capture_team_talk(db, group, int(day[8:]), datetime.fromisoformat(day+'T08:00:00+07:00'), raw)
                    db.mark_track_range_complete(TEAM_TALK_TRACK, group['group_id'],
                        datetime.fromisoformat(day+'T00:00:00+07:00'),
                        datetime.fromisoformat('2026-10-'+str(int(day[8:])+1)+'T00:00:00+07:00'))
            save_day('2026-10-21',220)
            # Repeated Yes and conflicting evening Yes do not add active staff.
            capture_team_talk(db, groups['CA1'], 99, datetime.now(),
                'Evening Talk\nDate21.10.2026\n*Attain\n1.Person 001 Yes\n2.Person 221 Yes')
            raw = 'Dealer: CA1\nOutlet Name: Test\nPhone: 012345678\nOutlet Type: DS\nWater:1\nC-Cola:1\nKey Wholesale:1\n*Remark Issues: Test'
            db.save_outlet_visit(group_id=groups['CA1']['group_id'], message_id=200,
                submitted_at=datetime.fromisoformat('2026-10-21T15:00:00+07:00'),
                sender_id=1233, sender_name='Person 233', sender_username='',
                region='R1', dealer='CA1', visit=parse_outlet_visit(raw).visit, raw_text=raw)
            with db.connect() as con:
                con.execute("UPDATE outlet_visits SET latitude=11.5,longitude=104.9,gps_status='GPS_MATCHED'")
            output = root/'gp.xlsx'
            args = (db, output, '2026-10-21','2026-10-21',PROJECT/'templates/Simple-Report GP.xlsx',master)
            for _ in range(2):
                export_report_gp(*args)
                wb=load_workbook(output)
                region=wb['Report GP'];dealer=wb['Report with Dealer']
                self.assertEqual(region['D10'].value,233)
                self.assertEqual(region['F10'].value,13)
                self.assertEqual(dealer['F10'].value,13)
                self.assertEqual(region['G10'].value,'=D10+E10-F10')
                self.assertEqual(dealer['F75'].value,"='Report GP'!F18")
                self.assertEqual(wb['Pin Detail']['P2'].value,'AL (inferred)')
                self.assertEqual(wb['Remark Detail']['I2'].value,'AL (inferred)')
                metadata=json.loads(region['F10'].comment.text.splitlines()[0].split(' ',1)[1])
                self.assertEqual(metadata['al'],13)
                self.assertEqual(metadata['active'],220)
                self.assertEqual(233-metadata['active'],metadata['al'])
                wb.close()
            with (root/'gp_Attendance_Reconciliation.csv').open(encoding='utf-8-sig') as stream:
                rows=list(csv.DictReader(stream))
            row=next(r for r in rows if r['Scope']=='Region' and r['Key']=='R1')
            self.assertEqual((row['Total Sales'],row['Active Yes'],row['AL'],row['Status']),('233','220','13','APPLIED'))

            # Multi-day reports keep a headcount: (220 + 200) / 2 = 210 active.
            save_day('2026-10-20',200)
            export_report_gp(db,output,'2026-10-20','2026-10-21',args[-2],master)
            wb=load_workbook(output)
            self.assertEqual(wb['Report GP']['F10'].value,23)
            wb.close()

            # Unresolved Yes cannot silently be turned into inferred AL.
            capture_team_talk(db,groups['CA1'],100,datetime.now(),
                'Morning Talk\nDate21.10.2026\n*Attain\n1.Unknown SO Yes')
            export_report_gp(*args)
            wb=load_workbook(output)
            self.assertEqual(wb['Report GP']['F10'].value,1)  # explicit AL only
            self.assertIn('UNMATCHED_YES',wb['Report GP']['AR10'].value)
            self.assertIsNone(wb['Pin Detail']['P2'].value)
            wb.close()


if __name__=='__main__':
    unittest.main()
