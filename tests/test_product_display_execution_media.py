import asyncio
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from datetime import datetime
from zoneinfo import ZoneInfo
from unittest.mock import AsyncMock, patch
from openpyxl import load_workbook
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from test_product_display_group_isolation import PRODUCT_REPORT
from banner_tracker.database import Database
from banner_tracker.groups import EXPECTED_REGION_DEALERS
from banner_tracker.parser import ParsedForm
from banner_tracker.product_display_exporter import export_product_display
from banner_tracker.outlet_visit import parse_outlet_visit
from banner_tracker.report_gp_exporter import export_report_gp
from banner_tracker.telegram_service import TelegramBannerTracker


class ExecutionMediaTests(unittest.TestCase):
    def test_routes_all_65_groups_and_rejects_incomplete_catalog(self):
        with tempfile.TemporaryDirectory() as tmp:
            db = Database(Path(tmp) / 'test.db')
            tracker = object.__new__(TelegramBannerTracker)
            tracker.db = db
            tracker._history_product_display_group = AsyncMock(return_value={'groups': 1})
            for i, (region, dealer) in enumerate(sorted(EXPECTED_REGION_DEALERS), 1):
                db.upsert_group(-1000000000000-i, dealer, region, dealer)
            db.upsert_group(-1009999999999, 'Display Product', 'PD', 'DISPLAY', source_kind='PRODUCT_DISPLAY')
            start = datetime(2026, 9, 17, tzinfo=ZoneInfo('Asia/Phnom_Penh'))
            stop = datetime(2026, 9, 18, tzinfo=start.tzinfo)
            result = asyncio.run(tracker.backfill_product_display(start, stop, force=True))
            self.assertEqual(result['groups'], 65)
            self.assertEqual(tracker._history_product_display_group.await_count, 65)
            self.assertTrue(all(c.args[0]['source_kind'] == 'EXECUTION'
                                for c in tracker._history_product_display_group.await_args_list))
            with db.connect() as con:
                con.execute("UPDATE telegram_groups SET is_active=0 WHERE dealer='CA1'")
            with self.assertRaisesRegex(RuntimeError, 'requires all 65'):
                asyncio.run(tracker.backfill_product_display(start, stop))

    def test_verified_photos_and_raw_text_export_without_unrelated_photos(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db = Database(root / 'test.db')
            gid = -1001234567890
            db.upsert_group(gid, 'CA1 Execution', 'R1', 'CA1')
            stamp = datetime(2026, 9, 17, 9, tzinfo=ZoneInfo('Asia/Phnom_Penh'))
            for mid in (10, 20, 30, 40):
                db.save_form(group_id=gid, message_id=mid, submitted_at=stamp,
                             sender_id=1, sender_name='Tester', sender_username='',
                             region='R1', dealer='CA1', form=ParsedForm(
                                 dealer='CA1', outlet_name=f'Outlet {mid}', phone='012345678',
                                 outlet_type='WS', banner_text='', product_display='Yes'),
                             items=[], raw_text=PRODUCT_REPORT.replace("Product Display : Yes", "Product Display : " + {10:"Yes",20:"No",30:"",40:"Other"}[mid]))
            with db.connect() as con:
                con.execute('UPDATE banner_forms SET latitude=11.55,longitude=104.92')
            def msg(mid, photo=False, album=None, reply=None):
                return SimpleNamespace(id=mid, photo=object() if photo else None,
                                       grouped_id=album, reply_to_msg_id=reply, reply_to=None)
            tracker = object.__new__(TelegramBannerTracker)
            tracker.db = db
            messages = [msg(10, photo=True), msg(20, album=5), msg(21, True, 5),
                        msg(30), msg(31, True, reply=30), msg(40), msg(41, True)]
            asyncio.run(tracker._save_product_display_images(gid, messages))
            asyncio.run(tracker._save_product_display_images(gid, messages))
            with db.connect() as con:
                self.assertEqual([tuple(r) for r in con.execute(
                    'SELECT form_message_id,image_message_id FROM product_display_media ORDER BY form_message_id')],
                    [(10, 10), (20, 21), (30, 31)])
            with patch.object(db, 'rebuild_product_display_gps_links', return_value={}):
                output = export_product_display(db, root/'unused.xlsx', root/'export.xlsx',
                                                '2026-09-17', '2026-09-17', root/'missing.xlsx')
            wb = load_workbook(output)
            ws = wb['Detail']
            self.assertEqual(ws['G1'].value, '* Product Display')
            self.assertEqual(ws['G2'].value, 'Yes')
            self.assertEqual(ws['F2'].value, 1)
            for row, image_id in ((2,10),):
                self.assertEqual(ws.cell(row,8).value, f'=HYPERLINK("https://t.me/c/1234567890/{image_id}","Open Image")')
                self.assertIsNone(ws.cell(row,8).hyperlink)
            self.assertEqual(ws.auto_filter.ref, 'A1:R2')
            for sheet in wb:
                self.assertFalse(any(str(row[0].value or '').startswith('TOTAL R') for row in sheet))
            wb.close()
            with ZipFile(output) as archive:
                for name in archive.namelist():
                    if name.startswith('xl/worksheets/') and name.endswith('.xml') and '/_rels/' not in name:
                        xml = ET.fromstring(archive.read(name))
                        self.assertIsNone(xml.find('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}hyperlinks'))

    def test_product_coverage_does_not_reuse_banner_checkpoint(self):
        with tempfile.TemporaryDirectory() as tmp:
            db = Database(Path(tmp)/'test.db')
            db.upsert_group(100, 'CA1', 'R1', 'CA1')
            start = datetime(2026,9,17,tzinfo=ZoneInfo('Asia/Phnom_Penh'))
            stop = datetime(2026,9,18,tzinfo=start.tzinfo)
            db.mark_track_range_complete('BANNER',100,start,stop)
            self.assertFalse(db.product_display_history_complete(100,start,stop))
            db.mark_track_range_complete('PRODUCT_DISPLAY',100,start,stop)
            self.assertTrue(db.product_display_history_complete(100,start,stop))

    def test_pin_detail_activity_and_image_columns_from_outlet_only_report(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp)
            db=Database(root/'test.db')
            gid=-1001234567890
            db.upsert_group(gid,'CA1 Execution','R1','CA1')
            raw="""Dealer: CA1
Outlet Name: Test
Phone: 012345678
Outlet Type: WS
Emergency Outlet: 1
Attacking Stock:
Tour Program: Yes
Key Wholesale: No
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
*Remark Issues:"""
            stamp=datetime(2026,9,17,9,tzinfo=ZoneInfo('Asia/Phnom_Penh'))
            visit=parse_outlet_visit(raw).visit
            db.save_outlet_visit(group_id=gid,message_id=10,submitted_at=stamp,
                sender_id=1,sender_name='Tester',sender_username='',region='R1',dealer='CA1',visit=visit,raw_text=raw)
            with db.connect() as con:
                con.execute("UPDATE outlet_visits SET latitude=11.55,longitude=104.92")
            tracker=object.__new__(TelegramBannerTracker)
            tracker.db=db
            form=SimpleNamespace(id=10,photo=None,grouped_id=99,reply_to=None)
            photo=SimpleNamespace(id=11,photo=object(),grouped_id=99,reply_to=None)
            asyncio.run(tracker._save_report_images(gid,[photo,form]))
            project=Path(__file__).resolve().parents[1]
            output=export_report_gp(db,root/'gp.xlsx','2026-09-17','2026-09-17',
                project/'templates/Simple-Report GP.xlsx',project/'templates/R1-R8-Master List.xlsx')
            wb=load_workbook(output)
            pins=wb['Pin Detail']
            self.assertEqual([pins.cell(1,c).value for c in (7,8,9)],
                ['Key Wholesale','Tour Program Outlet','Image'])
            self.assertEqual(pins['G2'].value,0)
            self.assertEqual(pins['H2'].value,1)
            self.assertEqual(pins['I2'].value,'=HYPERLINK("https://t.me/c/1234567890/11","Open Image")')
            self.assertEqual(pins['J2'].value,11.55)
            self.assertEqual(pins['K2'].value,104.92)
            self.assertEqual(pins['O2'].value,'=HYPERLINK("https://www.google.com/maps?q=11.55,104.92","Open Map")')
            self.assertEqual(pins['P1'].value, 'AL Status')
            self.assertEqual(pins.auto_filter.ref,'A1:P2')
            self.assertEqual(wb['Report GP']['J10'].value,pins.max_row-1)
            wb.close()
            with ZipFile(output) as archive:
                for name in archive.namelist():
                    if name.startswith('xl/worksheets/') and name.endswith('.xml') and '/_rels/' not in name:
                        xml = ET.fromstring(archive.read(name))
                        self.assertIsNone(xml.find('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}hyperlinks'))
