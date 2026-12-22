import hashlib
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED

from openpyxl import Workbook, load_workbook
from banner_tracker.database import Database
from banner_tracker.excel_links import set_clickable_link
from banner_tracker.excel_link_repair import repair_workbook


class ExcelLinkRepairTests(unittest.TestCase):
    def test_removed_image_links_recover_from_cache_and_original_is_unchanged(self):
        with tempfile.TemporaryDirectory() as folder:
            root=Path(folder)
            db=Database(root/'cache.db')
            with db.connect() as con:
                con.execute('INSERT INTO product_display_media VALUES(?,?,?)',(-1001234567890,10,11))
            source=root/'repaired_by_excel.xlsx'
            wb=Workbook();ws=wb.active;ws.title='Detail'
            ws.append(['Date','Image','Telegram Group ID','Message ID','Product Display'])
            ws.append([datetime(2026,9,1),'Open Image','-1001234567890',10,1])
            ws.append([datetime(2026,9,1),'Open Image','-1001234567890',99,1])
            wb.save(source)
            before=hashlib.sha256(source.read_bytes()).hexdigest()
            output=root/'fixed.xlsx'
            result=repair_workbook(source,output,db.path)
            self.assertEqual(result['images_recovered_from_database'],1)
            self.assertEqual(result['unmatched_images_cleared'],1)
            check=load_workbook(output)
            self.assertEqual(check['Detail']['B2'].value,'=HYPERLINK("https://t.me/c/1234567890/11","Open Image")')
            self.assertIsNone(check['Detail']['B3'].value)
            self.assertEqual(check['Detail']['E2'].value,1)
            self.assertEqual(check.calculation.calcMode,'auto')
            check.close()
            self.assertEqual(hashlib.sha256(source.read_bytes()).hexdigest(),before)

    def test_broken_relationship_can_be_read_and_valid_link_is_converted(self):
        with tempfile.TemporaryDirectory() as folder:
            root=Path(folder)
            source=root/'original.xlsx';broken=root/'broken.xlsx';output=root/'fixed.xlsx'
            wb=Workbook();ws=wb.active;ws.title='Detail'
            ws.append(['Image','Link Map'])
            ws['A2']='Open Image';ws['A2'].hyperlink='https://t.me/c/1234567890/11'
            ws['B2']='Open Map';ws['B2'].hyperlink='https://www.google.com/maps?q=11.55,104.92'
            wb.save(source)
            # Simulate an invalid hyperlink relationship Excel removes on repair.
            with ZipFile(source) as src,ZipFile(broken,'w',ZIP_DEFLATED) as dst:
                for item in src.infolist():
                    data=src.read(item)
                    if item.filename=='xl/worksheets/_rels/sheet1.xml.rels':
                        xml=ET.fromstring(data);xml.remove(list(xml)[0]);data=ET.tostring(xml)
                    dst.writestr(item,data)
            result=repair_workbook(broken,output)
            self.assertEqual(result['links_converted'],1)
            self.assertEqual(result['unmatched_images_cleared'],1)
            check=load_workbook(output)
            self.assertEqual(check['Detail']['B2'].value,'=HYPERLINK("https://www.google.com/maps?q=11.55,104.92","Open Map")')
            self.assertIsNone(check['Detail']['B2'].hyperlink)
            check.close()
            with ZipFile(output) as archive:
                xml=ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
                self.assertIsNone(xml.find('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}hyperlinks'))

    def test_existing_links_become_formulas_and_invalid_urls_are_rejected(self):
        wb=Workbook();ws=wb.active
        ws['A1']='Open Image';ws['A1'].hyperlink='https://t.me/c/123/4'
        set_clickable_link(ws['A1'],'https://t.me/c/123/4','Open Image')
        self.assertIsNone(ws['A1'].hyperlink)
        self.assertEqual(ws['A1'].data_type,'f')
        with self.assertRaises(ValueError):set_clickable_link(ws['B1'],'javascript:alert(1)','Open')
        with self.assertRaises(ValueError):set_clickable_link(ws['B1'],'https://t.me/c/123/4\n','Open')
