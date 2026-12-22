import csv
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook

from banner_tracker.database import Database
from banner_tracker.groups import DEALER_TO_REGION
from banner_tracker.gp_scan_snapshot import missing_snapshot_ranges, scan_snapshot
from banner_tracker.report_gp_exporter import export_report_gp
from banner_tracker.team_talk import require_al_coverage, capture_team_talk

PROJECT = Path(__file__).resolve().parents[1]
NOW = datetime.fromisoformat('2026-10-22T20:49:00+07:00')


class CurrentDayGpTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.db = Database(self.root/'test.db')
        with self.db.connect() as con:
            for i, (dealer, region) in enumerate(DEALER_TO_REGION.items(), 1):
                con.execute('INSERT INTO telegram_groups VALUES (?,?,?,?,?,?,?)',
                    (-100000-i,dealer+' Execution',region,dealer,'EXECUTION',1,'2026-10-01'))
        self.clock = patch('banner_tracker.gp_scan_snapshot.local_now',return_value=NOW)
        self.clock.start()

    def tearDown(self):
        self.clock.stop()
        self.temp.cleanup()

    def cover(self, day='2026-10-22', stamp='2026-10-22T13:40:00+00:00'):
        with self.db.connect() as con:
            con.executemany('INSERT OR REPLACE INTO scrape_coverage VALUES (?,?,?,?)',
                [('TEAM_TALK_V2',g['group_id'],day,stamp) for g in self.db.groups()])

    def test_today_accepts_65_successful_scans_without_midnight(self):
        self.cover()
        self.assertEqual(missing_snapshot_ranges(self.db,'2026-10-22','2026-10-22'),[])
        rows = scan_snapshot(self.db,'2026-10-22','2026-10-22')
        self.assertEqual(len(rows),65)
        self.assertEqual({r['Status'] for r in rows},{'AS_OF_NOW'})
        require_al_coverage(self.db,'2026-10-22','2026-10-22')
        # Generic historical completeness keeps its existing full-day meaning.
        self.assertEqual(self.db.missing_track_ranges('TEAM_TALK_V2','2026-10-22','2026-10-22'),[('2026-10-22','2026-10-22')])

    def test_one_missing_group_is_still_blocked(self):
        self.cover()
        with self.db.connect() as con:
            con.execute('DELETE FROM scrape_coverage WHERE group_id=(SELECT min(group_id) FROM telegram_groups)')
        with self.assertRaisesRegex(RuntimeError,'AL scan incomplete'):
            require_al_coverage(self.db,'2026-10-22','2026-10-22')

    def test_today_snapshot_does_not_count_as_closed_day_tomorrow(self):
        self.cover()
        tomorrow=datetime.fromisoformat('2026-10-23T00:05:00+07:00')
        rows=scan_snapshot(self.db,'2026-10-22','2026-10-22',now=tomorrow)
        self.assertEqual({r['Status'] for r in rows},{'PARTIAL_PAST_DAY'})
        self.assertEqual(missing_snapshot_ranges(self.db,'2026-10-22','2026-10-22',now=tomorrow),[('2026-10-22','2026-10-22')])

    def test_past_day_requires_end_of_day_scan_and_future_is_not_complete(self):
        self.cover('2026-10-21','2026-10-21T23:59:00+07:00')
        self.assertEqual(missing_snapshot_ranges(self.db,'2026-10-21','2026-10-21'),[('2026-10-21','2026-10-21')])
        self.cover('2026-10-21','2026-10-22T00:01:00+07:00')
        self.assertEqual(missing_snapshot_ranges(self.db,'2026-10-21','2026-10-21'),[])
        self.cover('2026-10-23')
        self.assertEqual({r['Status'] for r in scan_snapshot(self.db,'2026-10-23','2026-10-23')},{'FUTURE_DATE'})

    def test_current_day_export_preserves_formulas_and_attendance_fallback(self):
        self.cover()
        group = next(dict(g) for g in self.db.groups() if g['dealer']=='CA2')
        raw = 'CA2:\nATTENDENT (of premises)\nDate22.10.2026\nCA2 Morning talk\n1.Long Mengtheang: yes\n2.Then Lida: yes\n3.OL Nan: yes\n4.Young Vanntha:AL\n1. Compititor Activity'
        capture_team_talk(self.db,group,1,NOW,raw)
        out=self.root/'gp.xlsx'
        export_report_gp(self.db,out,'2026-10-22','2026-10-22',
            PROJECT/'templates/Simple-Report GP.xlsx',PROJECT/'templates/R1-R8-Master List.xlsx',
            require_complete_al_scan=True)
        wb=load_workbook(out)
        for title in ('Report GP','Report with Dealer'):
            self.assertIn('As of 20:40',wb[title]['B3'].value)
            self.assertTrue(wb[title]['B3'].alignment.wrap_text)
        dealer=wb['Report with Dealer']
        row=next(i for i in range(10,75) if dealer.cell(i,3).value=='CA2')
        self.assertEqual(dealer.cell(row,6).value,dealer.cell(row,4).value+dealer.cell(row,5).value-3)
        self.assertEqual(dealer.cell(row,7).value,f'=D{row}+E{row}-F{row}')
        self.assertEqual(wb.sheetnames,['Report GP','Report with Dealer','Remark Detail','Pin Detail','All_Sale_From_Telegram'])
        wb.close()
        with (self.root/'gp_Scan_Coverage.csv').open(encoding='utf-8-sig') as stream:
            rows=list(csv.DictReader(stream))
        self.assertEqual(len(rows),65)
        self.assertEqual({r['Status'] for r in rows},{'AS_OF_NOW'})


if __name__=='__main__':
    unittest.main()
