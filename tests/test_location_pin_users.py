import asyncio
import unittest
from datetime import datetime, timezone
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace as NS
from openpyxl import load_workbook
from banner_tracker.market_activities import (
    LOCATION_PIN_HEADERS, scrape_location_pin_users, export_location_pin_users,
    location_pin_rows,
)
from banner_tracker.telegram_service import local_day_range

GROUPS=[{'group_id':-1001,'group_name':'R1-CA1 Execution Excellent','dealer':'CA1','region':'R1','source_kind':'EXECUTION'},
        {'group_id':-1002,'group_name':'R1-CA2 Execution Excellent','dealer':'CA2','region':'R1','source_kind':'EXECUTION'}]
START,END=local_day_range('2026-10-01','2026-10-31','Asia/Phnom_Penh')

def msg(i,stamp,*,sid=101,geo=True,media=False,name='Cheat Un'):
    dt=datetime.fromisoformat(stamp)
    point=NS(lat=11.6,long=104.8) if geo else None
    async def get_sender():return NS(first_name=name,last_name='',username='cheat')
    return NS(id=i,date=dt,sender_id=sid,sender=None,geo=None if media else point,
        media=NS(geo=point) if media else None,get_sender=get_sender,raw_text='Dealer: CA1\nOutlet Name: A',
        fwd_from=NS(from_id=999),reply_to_msg_id=2)

class Client:
    def __init__(self, messages):self.messages=messages;self.calls=[]
    async def iter_messages(self,gid,**kwargs):
        self.calls.append((gid,kwargs))
        for m in self.messages.get(gid,[]):yield m

class LocationPinTests(unittest.TestCase):
    def scrape(self,messages,groups=GROUPS):
        self.client=Client(messages)
        return asyncio.run(scrape_location_pin_users(self.client,groups,START,END,progress=None))
    def test_only_real_pins_and_cambodia_full_month_boundaries(self):
        items=[msg(6,'2026-10-31T17:00:00+00:00'), # Nov 1, excluded
               msg(5,'2026-10-31T16:59:59+00:00',media=True), # Oct31 included
               msg(4,'2026-10-10T00:00:00+00:00',geo=False), # text/map URL excluded
               msg(3,'2026-09-30T17:00:00+00:00'), # Oct1 included
               msg(2,'2026-09-30T16:59:59+00:00')]
        rows=self.scrape({-1001:items})
        self.assertEqual([r.message_id for r in rows],[3,5])
        self.assertEqual([r.submitted_at.date().isoformat() for r in rows],['2026-10-01','2026-10-31'])
        self.assertEqual(rows[0].sender_id,101) # no forwarded/reply attribution
        self.assertEqual(self.client.calls[0][1]['offset_date'],END)
        self.assertEqual(len(self.client.calls),2) # even the zero-pin group scanned
    def test_every_pin_by_default_optional_unique_user_per_group_day(self):
        a=msg(2,'2026-10-03T02:00:00+00:00');b=msg(1,'2026-10-03T01:00:00+00:00')
        records=self.scrape({-1001:[a,a,b],-1002:[b]})
        self.assertEqual(len(records),3)
        self.assertEqual(len(location_pin_rows(records)),3)
        self.assertEqual(len(location_pin_rows(records,unique_users_per_day=True)),2)
        self.assertEqual({r.group_id for r in records},{-1001,-1002})
    def test_standalone_pin_does_not_require_form_and_missing_name_keeps_id(self):
        m=msg(1,'2026-10-01T01:00:00+00:00',sid=901)
        async def fail():raise RuntimeError('profile unavailable')
        m.get_sender=fail;m.reply_to_msg_id=None;m.raw_text=''
        records=self.scrape({-1001:[m]})
        self.assertEqual(len(records),1);self.assertEqual(records[0].sender_name,'')
        self.assertEqual(records[0].sender_id,901)
    def test_anonymous_and_invalid_coordinates_excluded(self):
        invalid=msg(4,'2026-10-03T04:00:00+00:00');invalid.geo.lat=float('nan')
        records=self.scrape({-1001:[invalid,msg(3,'2026-10-03T03:00:00+00:00',sid=-999),msg(2,'2026-10-03T02:00:00+00:00',sid=None)]})
        self.assertEqual(records,[])
    def test_excel_has_exact_columns_dates_text_ids_and_safe_names(self):
        records=self.scrape({-1001:[msg(1,'2026-10-01T01:00:00+00:00',sid=9999999999,name='=NotAFormula')]})
        with TemporaryDirectory() as tmp:
            p=export_location_pin_users(records,Path(tmp)/'pins.xlsx')
            w=load_workbook(p);s=w['Location Pin Users']
            self.assertEqual([c.value for c in s[1]],LOCATION_PIN_HEADERS)
            self.assertEqual(s.max_column,12);self.assertEqual(s.max_row,2)
            self.assertEqual(s['A2'].value,datetime(2026,10,1))
            self.assertEqual(s['E2'].data_type,'s');self.assertEqual(s['F2'].value,'9999999999')
            self.assertEqual(s['F2'].number_format,'@');self.assertEqual(s.auto_filter.ref,'A1:L2');w.close()
    def test_scan_error_and_bad_group_configuration_abort(self):
        class Broken(Client):
            async def iter_messages(self,*args,**kwargs):
                raise RuntimeError('network')
                yield
        with self.assertRaisesRegex(RuntimeError,'no new export'):
            asyncio.run(scrape_location_pin_users(Broken({}),GROUPS,START,END,progress=None))
        for groups in [[],[GROUPS[0],GROUPS[0]],[dict(GROUPS[0],source_kind='MARKET')]]:
            with self.assertRaises(ValueError):self.scrape({},groups)
    def test_empty_month_exports_headers_only(self):
        records=self.scrape({})
        with TemporaryDirectory() as tmp:
            p=export_location_pin_users(records,Path(tmp)/'empty.xlsx')
            w=load_workbook(p);self.assertEqual(w.active.max_row,1);self.assertEqual(w.active.auto_filter.ref,'A1:L1');w.close()
    def test_notebook_runs_top_to_bottom_with_mock_telegram_65_groups(self):
        import ast,inspect,json
        from unittest.mock import patch
        from banner_tracker.groups import DEALER_TO_REGION
        root=Path(__file__).resolve().parents[1]
        with TemporaryDirectory() as tmp:
            base=Path(tmp)
            settings=NS(database_path=base/'tracking.db',export_dir=base/'exports',timezone='Asia/Phnom_Penh',gps_window_minutes=15,ensure_directories=lambda:None)
            fake_client=Client({-10001:[msg(1,'2026-10-31T16:59:59+00:00')]})
            class FakeTracker:
                last=None
                def __init__(self,settings,db):self.db=db;self.client=fake_client;self.closed=False;FakeTracker.last=self
                async def start(self,**kwargs):pass
                async def disconnect(self):self.closed=True
                async def discover_groups(self):
                    found=[]
                    for i,(dealer,region) in enumerate(DEALER_TO_REGION.items(),1):
                        gid=-10000-i;name=f'{region}-{dealer} Execution Excellent'
                        self.db.upsert_group(gid,name,region,dealer)
                        found.append({'group_id':gid,'status':'OK'})
                    return found
            notebook=json.loads((root/'Market_Activities_Jupyter.ipynb').read_text())
            async def run():
                namespace={'__name__':'__main__'}
                for c in notebook['cells']:
                    if c['cell_type']!='code':continue
                    source=''.join(c['source'])
                    if source.lstrip().startswith('%pip'):continue
                    result=eval(compile(source,'Market_Activities_Jupyter.ipynb','exec',flags=ast.PyCF_ALLOW_TOP_LEVEL_AWAIT),namespace)
                    if inspect.isawaitable(result):await result
                return namespace
            with patch('banner_tracker.settings.Settings.load',return_value=settings),patch('banner_tracker.telegram_service.TelegramBannerTracker',FakeTracker):
                ns=asyncio.run(run())
            self.assertEqual((ns['SCRAPE_FROM'],ns['SCRAPE_TO']),('2026-10-01','2026-10-31'))
            self.assertEqual(len(fake_client.calls),65)
            self.assertEqual(len(ns['market_records']),1)
            self.assertTrue(FakeTracker.last.closed)
            self.assertEqual(ns['exported'].name,'Location_Pin_Users_2026-10-01_to_2026-10-31.xlsx')
