import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook, load_workbook
from banner_tracker.database import Database
from banner_tracker.team_talk import parse_team_talk, capture_team_talk, resolve_al
from banner_tracker.staff_directory import load_staff_directory
from banner_tracker.report_gp_exporter import export_report_gp
from banner_tracker.outlet_visit import parse_outlet_visit

PROJECT = Path(__file__).resolve().parents[1]


def form(status='AL', day='16.10.2026', dealer='CA3', name='CHHENG SOPHEAK'):
    return f'Morning Talk\nDate: {day}\n{dealer} :(SS=1,SO=2)\n*Attain\n1) Tun Lina Yes\n2) {name} {status}\n1. Compititor Activity\n2. Focus AL product'


class TeamTalkTests(unittest.TestCase):
    def test_forced_history_reads_team_talk_from_all_65_execution_groups(self):
        import asyncio
        from types import SimpleNamespace
        from unittest.mock import AsyncMock
        from banner_tracker.groups import DEALER_TO_REGION
        from banner_tracker.telegram_service import TelegramBannerTracker
        from banner_tracker.team_talk import TEAM_TALK_TRACK
        with tempfile.TemporaryDirectory() as folder:
            db = Database(Path(folder) / 'test.db')
            dealers = {}
            with db.connect() as con:
                for index, (dealer, region) in enumerate(DEALER_TO_REGION.items(), 1):
                    gid = -100000 - index
                    dealers[gid] = dealer
                    con.execute('INSERT INTO telegram_groups VALUES (?,?,?,?,?,?,?)',
                                (gid, dealer + ' Execution', region, dealer, 'EXECUTION', 1, '2026-10-01'))
            class Client:
                def iter_messages(self, gid, **kwargs):
                    async def messages():
                        yield SimpleNamespace(id=1, date=datetime.fromisoformat('2026-10-21T07:45:00+07:00'),
                            geo=None, raw_text=form(day='21.10.2026', dealer=dealers[gid]))
                    return messages()
            tracker = object.__new__(TelegramBannerTracker)
            tracker.db = db
            tracker.settings = SimpleNamespace(timezone='Asia/Phnom_Penh')
            tracker.client = Client()
            tracker._scrape_semaphore = asyncio.Semaphore(8)
            tracker._save_report_images = AsyncMock()
            result = asyncio.run(tracker.backfill(
                datetime.fromisoformat('2026-10-21T00:00:00+07:00'),
                datetime.fromisoformat('2026-10-22T00:00:00+07:00'),
                force=True, track='OUTLET_VISIT', update_checkpoint=False))
            self.assertEqual(result['groups'], 65)
            self.assertEqual(result['team_talks'], 65)
            self.assertEqual(result['errors'], 0)
            with db.connect() as con:
                self.assertEqual(con.execute('SELECT count(*) FROM team_talk_reports').fetchone()[0], 65)
            self.assertEqual(db.missing_track_ranges(TEAM_TALK_TRACK, '2026-10-21', '2026-10-21'), [])
            from banner_tracker.team_talk import require_al_coverage
            require_al_coverage(db, '2026-10-21', '2026-10-21')

    def test_strict_export_rejects_missing_al_scan_before_writing(self):
        with tempfile.TemporaryDirectory() as folder:
            db = Database(Path(folder) / 'test.db')
            output = Path(folder) / 'gp.xlsx'
            with self.assertRaisesRegex(RuntimeError, 'AL scan incomplete'):
                export_report_gp(db, output, '2026-10-21', '2026-10-21',
                    PROJECT / 'templates/Simple-Report GP.xlsx', PROJECT / 'templates/R1-R8-Master List.xlsx',
                    require_complete_al_scan=True)
            self.assertFalse(output.exists())

    def test_execution_scrape_captures_talk_before_ignoring_non_outlet(self):
        import asyncio
        from types import SimpleNamespace
        from banner_tracker.telegram_service import TelegramBannerTracker
        with tempfile.TemporaryDirectory() as folder:
            tracker = object.__new__(TelegramBannerTracker)
            tracker.db = Database(Path(folder) / 'test.db')
            tracker.settings = SimpleNamespace(timezone='Asia/Phnom_Penh')
            message = SimpleNamespace(id=7, date=datetime.fromisoformat('2026-10-17T10:00:00+07:00'), geo=None, raw_text=form())
            group = {'group_id': -100123, 'dealer': 'CA3', 'source_kind': 'EXECUTION'}
            for track in ('ALL', 'OUTLET_VISIT'):
                self.assertEqual(asyncio.run(tracker.process_message(message, group, track=track)), 'TEAM_TALK_SAVED')
            with tracker.db.connect() as con:
                rows = con.execute('SELECT * FROM team_talk_reports').fetchall()
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]['report_date'], '2026-10-16')
            counts = {'forms': 0, 'outlet_visits': 0, 'locations': 0, 'ignored': 0}
            tracker._count_message_status(counts, 'TEAM_TALK_SAVED')
            self.assertEqual(counts['team_talks'], 1)
            self.assertEqual(counts['ignored'], 0)

    def test_variants_and_written_dates(self):
        for status in ('AL', 'al', '(AL)', ': (al)', 'AL.', '\n(AL)'):
            with self.subTest(status=status):
                talk = parse_team_talk(form(status), 'CA3')
                self.assertEqual(talk.report_date, '2026-10-16')
                self.assertEqual(talk.names, ('CHHENG SOPHEAK',))
        for text in ('Morning Talk\nDate 16.10.2026\n*Attendent\n1. Nam 𝐊𝐮𝐧𝐝𝐚𝐫𝐚𝐭𝐡 (SL):yes\n2.Pech Meas (SO):Yes',
                     'Evening Talk\nDate:13.10.2026\nPTM6 :( ASM=1)\n*Attain\n1.Sean Routh (Sl): Yes'):
            self.assertEqual(parse_team_talk(text, 'PTM6' if 'PTM6' in text else 'KPT2').names, ())
        self.assertIsNone(parse_team_talk(form(dealer='CA4'), 'CA3'))
        self.assertIsNone(parse_team_talk(form(day='31.02.2026'), 'CA3'))
        self.assertEqual(parse_team_talk(form().replace('1) Tun Lina Yes\n2) ', ''), 'CA3').names, ('CHHENG SOPHEAK',))
        self.assertEqual(parse_team_talk(form().replace('*Attain', '*Attendent').replace('16.10.2026','14-10-2026'), 'CA3').report_date, '2026-10-14')

    def test_unique_active_roster_export_reruns_and_edits(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            db = Database(root / 'test.db')
            group = {'group_id': -100123, 'dealer': 'CA3'}
            with db.connect() as con:
                con.execute("INSERT INTO telegram_groups VALUES (?,?,'R1','CA3','EXECUTION',1,'2026-10-01')", (group['group_id'], 'CA3 Execution'))
            master = root / 'master.xlsx'
            w = Workbook(); s = w.active; s.title = 'Master Data'
            s.append(['Region','Dealer','ID','Name','Position','Status'])
            s.append(['R1','CA3',1,'CHHENG Sopheak','Sales Officer','Active'])
            s.append(['R1','CA4',2,'Other Person','Sales Officer','Active'])
            s.append(['R1','CA3',3,'Left User','Sales Officer','Goodbye'])
            s.append(['R1','CA3',4,'Same Name','Sales Officer','Active'])
            s.append(['R1','CA3',5,'Same Name','Sales Officer','Active'])
            s=w.create_sheet('List_Name_ID');s.append(['ID','Name','Position','Telegram ID','Region'])
            s.append([1,'CHHENG Sopheak','Sales Officer',101,'R1']); w.save(master); w.close()
            posted = datetime.fromisoformat('2026-10-17T10:00:00+07:00')
            capture_team_talk(db,group,1,posted,form())
            capture_team_talk(db,group,2,posted,form().replace('Morning','Evening'))
            for i,name in enumerate(('Same Name','Left User','Other Person'),3):
                capture_team_talk(db,group,i,posted,form(name=name))
            directory=load_staff_directory(master)
            self.assertEqual(len(resolve_al(db,master,directory,'2026-10-16','2026-10-16')),1)
            self.assertEqual(len(resolve_al(db,master,directory,'2026-10-17','2026-10-17')),0)
            raw='Dealer: CA3\nOutlet Name: Test\nPhone: 080000000\nOutlet Type: DS\nWater:1\nC-Cola:1\nKey Wholesale:1\n*Remark Issues: Test'
            db.save_outlet_visit(group_id=group['group_id'],message_id=9,submitted_at=datetime.fromisoformat('2026-10-16T18:00:00+07:00'), sender_id=101,sender_name='User',sender_username='',region='R1',dealer='CA3',visit=parse_outlet_visit(raw).visit,raw_text=raw)
            with db.connect() as con:
                con.execute("UPDATE outlet_visits SET latitude=11.5,longitude=104.9,gps_status='GPS_MATCHED'")
            out=root/'gp.xlsx'
            args=(db,out,'2026-10-16','2026-10-16',PROJECT/'templates/Simple-Report GP.xlsx',master)
            for run in range(2):
                export_report_gp(*args)
                w=load_workbook(out);self.assertEqual(w['Report GP']['F10'].value,1)
                dealer=w['Report with Dealer']; row=next(r for r in range(10,75) if dealer.cell(r,3).value=='CA3')
                self.assertEqual(dealer.cell(row,6).value,1)
                self.assertEqual(dealer['F75'].value,"='Report GP'!F18")
                self.assertEqual(w['Pin Detail']['P2'].value,'AL');self.assertEqual(w['Remark Detail']['I2'].value,'AL')
                self.assertEqual(w['Report GP']['G10'].value,'=D10+E10-F10');w.close()
            export_report_gp(db,out,'2026-10-16','2026-10-17',args[-2],master)
            w=load_workbook(out);self.assertEqual(w['Report GP']['F10'].value,0.5);w.close()
            capture_team_talk(db,group,1,posted,form('Yes'))
            capture_team_talk(db,group,2,posted,'Removed form')
            export_report_gp(*args)
            w=load_workbook(out);self.assertIsNone(w['Report GP']['F10'].value);self.assertIsNone(w['Pin Detail']['P2'].value);w.close()

    def test_day21_screenshot_unlisted_ca2_so_is_counted_and_audited(self):
        import csv
        from banner_tracker.team_talk import TEAM_TALK_TRACK
        text = """CA2:
ATTENDENT ( of premises )
Date21.10.2026
CA2 Morning talk
( SS: 1.SO :4.SA :10 )

1.Long Mengtheang : yes
2.Then Lida: yes
3.OL Nan: yes
4.Phan Phanit :
5.Young Vanntha:AL

6.Keo Punleu :
1. Compititor Activity
2. Focus new product Dazz Zero
Thanks.!!"""
        talk = parse_team_talk(text, 'CA2')
        self.assertEqual(talk.names, ('Young Vanntha',))
        master = PROJECT / 'templates/R1-R8-Master List.xlsx'
        with tempfile.TemporaryDirectory() as folder:
            db = Database(Path(folder) / 'test.db')
            group = {'group_id': -100123, 'dealer': 'CA2'}
            with db.connect() as con:
                con.execute("INSERT INTO telegram_groups VALUES (-100123,'CA2 Execution','R1','CA2','EXECUTION',1,'2026-10-01')")
            capture_team_talk(db, group, 1, datetime.fromisoformat('2026-10-21T07:45:00+07:00'), text)
            # A second unknown AL must be visible, not silently disappear.
            capture_team_talk(db, group, 2, datetime.now(), form(day='21.10.2026', dealer='CA2', name='Unlisted Person'))
            output = Path(folder) / 'gp.xlsx'
            args = (db, output, '2026-10-21', '2026-10-21', PROJECT / 'templates/Simple-Report GP.xlsx', master)
            for _ in range(2):
                export_report_gp(*args)
                wb = load_workbook(output)
                dealer = wb['Report with Dealer']
                row = next(r for r in range(10,75) if dealer.cell(r,3).value == 'CA2')
                self.assertEqual(dealer.cell(row,6).value, 1)
                self.assertEqual(wb['Report GP']['F10'].value, 1)
                self.assertIn('Unlisted Person', dealer.cell(row,44).value)
                self.assertIn('Unlisted Person', wb['Report GP'].cell(10,44).value)
                self.assertEqual(dealer.cell(row,7).value, f'=D{row}+E{row}-F{row}')
                wb.close()
            with output.with_name('gp_AL_Audit.csv').open(encoding='utf-8-sig') as stream:
                audit = list(csv.DictReader(stream))
            self.assertEqual(audit[0]['Name'], 'Young Vanntha')
            self.assertEqual(audit[0]['Telegram ID'], '8887000093')
            self.assertEqual(audit[0]['Status'], 'COUNTED')
            self.assertEqual(audit[1]['Status'], 'UNMATCHED')
            db.mark_track_range_complete('OUTLET_VISIT', -100123,
                datetime.fromisoformat('2026-10-21T00:00:00+07:00'), datetime.fromisoformat('2026-10-22T00:00:00+07:00'))
            self.assertEqual(db.missing_track_ranges(TEAM_TALK_TRACK, '2026-10-21', '2026-10-21'), [('2026-10-21','2026-10-21')])
            db.mark_track_range_complete(TEAM_TALK_TRACK, -100123,
                datetime.fromisoformat('2026-10-21T00:00:00+07:00'), datetime.fromisoformat('2026-10-22T00:00:00+07:00'))
            self.assertEqual(db.missing_track_ranges(TEAM_TALK_TRACK, '2026-10-21', '2026-10-21'), [])

    def test_real_uploaded_roster_example(self):
        master=PROJECT/'templates/R1-R8-Master List.xlsx'
        with tempfile.TemporaryDirectory() as folder:
            db=Database(Path(folder)/'test.db')
            with db.connect() as con:
                con.execute("INSERT INTO telegram_groups VALUES (-100123,'CA3 Execution','R1','CA3','EXECUTION',1,'2026-10-01')")
            capture_team_talk(db,{'group_id':-100123,'dealer':'CA3'},1,datetime.now(),form())
            leave=resolve_al(db,master,load_staff_directory(master),'2026-10-16','2026-10-16')
            self.assertEqual(len(leave),1)
            self.assertEqual(next(iter(leave.values())).employee_id,'90018975')

if __name__=='__main__': unittest.main()
