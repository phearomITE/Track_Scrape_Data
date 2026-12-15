import asyncio
import unittest
from datetime import datetime
from types import SimpleNamespace
from zoneinfo import ZoneInfo
from unittest.mock import patch
from openpyxl import load_workbook
import test_gp_daily_so as fixtures
from banner_tracker.gp_so_roster import sync_so_list, load_so_roster, reconcile_so_attendance
from banner_tracker.telegram_service import TelegramBannerTracker
from banner_tracker.settings import Settings
from banner_tracker.parser import BannerNormalizer

class SenderActivityTests(unittest.TestCase):
    def setUp(self):
        self.f=fixtures.GpDailySoTests('test_uploaded_master_counts');self.f.setUp()
        self.f.roster([['R1','CA1','A',636032685,'UN Cheat',None,'SS',1],['R1','CA1','B',102,'No Message',None,'SO',1],['R1','CA1','old',103,'Inactive',None,'SO',0]])
        self.now=datetime(2026,10,22,8,22,tzinfo=ZoneInfo('Asia/Phnom_Penh'))
    def tearDown(self):self.f.tearDown()
    def activity(self,i,kind='MESSAGE',message=1,group='CA1',name='New Reporter'):
        self.f.db.save_gp_activity(group_id=self.f.groups[group]['group_id'],message_id=message,
            submitted_at=self.now,sender_id=i,sender_name=name,kind=kind)
    def test_standalone_legacy_pin_makes_cheat_active(self):
        with self.f.db.connect() as c:c.execute('INSERT INTO locations VALUES(?,?,?,?,?,?,?,?)',(self.f.groups['CA1']['group_id'],10,self.now.isoformat(),636032685,11.6,104.8,None,None))
        roster=load_so_roster(self.f.path)
        _,absent,rows,audit=reconcile_so_attendance(self.f.db,roster,'2026-10-22','2026-10-22',selected_date_mode=True)
        self.assertEqual(next(a['Status'] for a in audit if a['Telegram ID']=='636032685'),'ACTIVE_REPORT')
        self.assertNotIn(('2026-10-22','CA1','636032685'),absent)
        self.assertIn(('2026-10-22','CA1','102'),absent)
    def test_new_so_not_auto_added_by_default_and_existing_inactive_untouched(self):
        self.activity(104,'REPORT',1);self.activity(104,'LOCATION',2)
        self.activity(103,'REPORT',3);self.activity(105,'MESSAGE',4)
        self.assertEqual(sync_so_list(self.f.db,self.f.path)['added'],0)
        w=load_workbook(self.f.path);s=w.active;h={c.value:c.column for c in s[1]}
        rows={str(s.cell(i,h['Telegram ID']).value):i for i in range(2,s.max_row+1)}
        self.assertNotIn('104',rows)
        self.assertNotIn('105',rows)
        self.assertEqual(s.cell(rows['103'],h['Active']).value,0)
        w.close()
    def test_any_message_by_existing_so_active_other_group_not_next_day(self):
        self.activity(636032685,'MESSAGE',group='CA2')
        self.f.db.save_gp_activity(group_id=self.f.groups['CA1']['group_id'],message_id=2,
            submitted_at=datetime(2026,10,22,18,tzinfo=ZoneInfo('UTC')),sender_id=102,kind='MESSAGE')
        _,_,_,audit=reconcile_so_attendance(self.f.db,load_so_roster(self.f.path),'2026-10-22','2026-10-22',selected_date_mode=True)
        self.assertEqual([a['Status'] for a in audit],['AL_NO_REPORT_AT_SCAN','ACTIVE_REPORT'])
    def test_scraper_captures_short_caption_and_pin_even_when_parser_ignores(self):
        tracker=object.__new__(TelegramBannerTracker);tracker.db=self.f.db
        tracker.settings=Settings.load(require_telegram=False);tracker._sender_cache={}
        tracker.normalizer=BannerNormalizer(tracker.settings.aliases_path)
        sender=SimpleNamespace(id=636032685,first_name='Cheat',last_name='Un',username='cheat')
        group=dict(self.f.groups['CA1'],region='R1')
        for mid,geo,raw in [(1,None,'Dealer: CA1\nOutlet Name: Mak Pisey\nPhone:077424038\nOutlet Type:DS'),(2,SimpleNamespace(lat=11.6,long=104.8),'')]:
            msg=SimpleNamespace(id=mid,date=self.now,geo=geo,raw_text=raw,sender_id=636032685,sender=sender,reply_to=None)
            asyncio.run(tracker.process_message(msg,group,track='OUTLET_VISIT'))
        with self.f.db.connect() as c:
            self.assertEqual(c.execute('select count(*) from outlet_visits').fetchone()[0],0)
            self.assertEqual({r[0] for r in c.execute('select kind from gp_sender_activity')},{'REPORT','LOCATION'})
        _,_,_,audit=reconcile_so_attendance(self.f.db,load_so_roster(self.f.path),'2026-10-22','2026-10-22',selected_date_mode=True)
        self.assertEqual(next(a['Status'] for a in audit if a['Telegram ID']=='636032685'),'ACTIVE_REPORT')
    def test_extra_columns_existing_status_and_formula_preserved(self):
        w=load_workbook(self.f.path);s=w.active;s.insert_cols(4)
        s.cell(1,4,'Telegram Name');s.cell(1,10,'Status');s.cell(2,10,'Manually verified')
        s.cell(1,11,'Custom');s.cell(2,11,'=1+1');w.save(self.f.path);w.close()
        self.activity(636032685,'REPORT',1,name='Cheat Un')
        self.activity(104,'LOCATION',2)
        sync_so_list(self.f.db,self.f.path)
        w=load_workbook(self.f.path);s=w.active
        self.assertEqual(s.cell(2,4).value,'Cheat Un')
        self.assertEqual(s.cell(2,10).value,'Manually verified')
        self.assertEqual(s.cell(2,11).value,'=1+1')
        self.assertEqual(s.cell(2,6).value,'UN Cheat');w.close()
    def test_group_membership_alone_does_not_enroll_and_nonexecution_ignored(self):
        with self.f.db.connect() as c:
            c.execute('INSERT INTO telegram_group_members VALUES(?,?,?,?,?)',(self.f.groups['CA1']['group_id'],555,'Member only','','2026-10-22'))
            c.execute('INSERT INTO telegram_groups VALUES(?,?,?,?,?,?,?)',(-999,'Other','OTHER','OTHER','BANNER_MAPPING',1,'2026-10-22'))
        self.f.db.save_gp_activity(group_id=-999,message_id=1,submitted_at=self.now,sender_id=556,sender_name='Other',kind='REPORT')
        self.assertEqual(sync_so_list(self.f.db,self.f.path)['added'],0)
