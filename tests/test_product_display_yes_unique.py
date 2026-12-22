from datetime import datetime
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
from zoneinfo import ZoneInfo
from openpyxl import load_workbook

from banner_tracker.database import Database
from banner_tracker.parser import ParsedForm, explicit_product_display_yes
from banner_tracker.product_display_exporter import export_product_display
from banner_tracker.product_display_identity import product_display_outlet_key, unique_product_display_outlets


class ProductDisplayYesUniqueTests(unittest.TestCase):
    def test_only_explicit_yes_is_eligible(self):
        for value in ('yes','YES','yEs',' Yes ', 'Yes.'):
            self.assertTrue(explicit_product_display_yes('* Product Display : '+value),value)
        for value in ('No','no','','Other','y','true','1','yesterday'):
            self.assertFalse(explicit_product_display_yes('* Product Display : '+value),value)
        self.assertFalse(explicit_product_display_yes('Remark Issues: Product Display : Yes'))

    def test_identity_normalizes_formatting_but_preserves_distinct_fields(self):
        first=dict(outlet_name=' Che  Kanha ',phone='012-345 678',latitude='11.5500',longitude='104.92000')
        same=dict(outlet_name='che kanha',phone='012345678',latitude=11.55,longitude=104.92)
        self.assertEqual(product_display_outlet_key(first),product_display_outlet_key(same))
        for field,value in [('outlet_name','Other'),('phone','099999999'),('latitude',11.55001),('longitude',104.92001)]:
            self.assertNotEqual(product_display_outlet_key(first),product_display_outlet_key(dict(same,**{field:value})))

    def test_duplicate_across_dates_senders_and_dealers_counts_once(self):
        row=dict(outlet_name='Outlet',phone='',latitude=11.55,longitude=104.92,submitted_at='2026-10-01',sender_id=1,dealer='CA1')
        duplicate=dict(row,submitted_at='2026-10-02',sender_id=2,dealer='CA2')
        self.assertEqual(unique_product_display_outlets([row,duplicate]),[row])

    def test_all_sheets_exclude_no_blank_and_duplicate_despite_stale_yes_flags(self):
        with tempfile.TemporaryDirectory() as directory:
            root=Path(directory); db=Database(root/'tracking.db')
            db.upsert_group(100,'R1-CA1 Execution Excellent','R1','CA1')
            # A No precedes the first Yes for the same outlet. It must neither
            # count nor consume that outlet's duplicate identity.
            cases=[(1,'No','Outlet',1),(2,'Yes','Outlet',1),(3,'yes','Outlet',2),
                   (4,'','Blank',1),(5,'Other','Other',1),(6,'YES','Different',2)]
            for mid,value,name,day in cases:
                db.save_form(group_id=100,message_id=mid,
                    submitted_at=datetime(2026,10,day,9,0,mid,tzinfo=ZoneInfo('Asia/Phnom_Penh')),
                    sender_id=mid,sender_name=f'Person {mid}',sender_username='',region='R1',dealer='CA1',
                    form=ParsedForm('CA1',name,'012345678','DS','',product_display='Yes'),items=[],
                    raw_text=f'Dealer: CA1\nOutlet Name: {name}\n* Product Display : {value}')
            with db.connect() as con:
                con.execute('UPDATE banner_forms SET latitude=11.55,longitude=104.92')
            with patch.object(db,'rebuild_product_display_gps_links',return_value={}):
                output=export_product_display(db,root/'unused.xlsx',root/'out.xlsx','2026-10-01','2026-10-02',root/'no-staff.xlsx')
            wb=load_workbook(output)
            detail=wb['Detail']
            self.assertEqual([detail.cell(r,15).value for r in (2,3)],[2,6])
            self.assertEqual([detail.cell(r,6).value for r in (2,3)],[1,1])
            self.assertEqual([detail.cell(r,7).value for r in (2,3)],['Yes','Yes'])
            self.assertEqual(detail.auto_filter.ref,'A1:R3')
            summary=wb['Summary']
            row=next(r for r in range(6,summary.max_row+1) if summary.cell(r,2).value=='CA1')
            self.assertEqual([summary.cell(row,c).value for c in (3,4,5)],[1,1,2])
            performance=wb['Performance']
            self.assertEqual([performance.cell(r,3).value for r in (6,7)],['Person 2','Person 6'])
            self.assertEqual(sum(performance.cell(r,performance.max_column).value for r in (6,7)),2)
            wb.close()
