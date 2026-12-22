import hashlib
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch
from xml.dom import minidom
from openpyxl import Workbook,load_workbook
from banner_tracker.excel_package_repair import repair_excel_package,MAIN,DRAWING
from banner_tracker.exporter import _new_workbook,_save_with_excel_lock_fallback
ROOT=Path(__file__).resolve().parents[1]

class ExcelPackageRepairTests(unittest.TestCase):
    def test_repair_preserves_all_sheets_media_and_valid_names(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'before.xlsx'
            w=_new_workbook(ROOT/"templates/All Banner Tracking in Nov'26.xlsx");w.save(p);w.close()
            with zipfile.ZipFile(p) as z:before={n:z.read(n) for n in z.namelist()}
            result=repair_excel_package(p)
            self.assertEqual(result,{'removed_orphan_names':1,'fixed_drawing_elements':1})
            with zipfile.ZipFile(p) as z:
                self.assertIsNone(z.testzip());self.assertEqual(set(z.namelist()),set(before))
                for name,data in before.items():
                    if name not in {'xl/workbook.xml','xl/drawings/drawing1.xml'}:self.assertEqual(z.read(name),data,name)
                doc=minidom.parseString(z.read('xl/workbook.xml'))
                names=[n.getAttribute('name') for n in doc.getElementsByTagNameNS(MAIN,'definedName')]
                self.assertNotIn('Yes',names);self.assertIn('_xlnm.Print_Area',names);self.assertIn('_xlnm.Print_Titles',names)
                drawing=minidom.parseString(z.read('xl/drawings/drawing1.xml'))
                self.assertTrue(drawing.getElementsByTagNameNS(DRAWING,'avLst'))
                self.assertFalse([n for n in drawing.getElementsByTagNameNS('*','avLst') if n.namespaceURI!=DRAWING])
            w=load_workbook(p);self.assertEqual(sum(len(s._images) for s in w),1);w.close()
            digest=hashlib.sha256(p.read_bytes()).hexdigest()
            self.assertEqual(repair_excel_package(p),{'removed_orphan_names':0,'fixed_drawing_elements':0})
            self.assertEqual(hashlib.sha256(p.read_bytes()).hexdigest(),digest)
    def test_export_save_repairs_automatically(self):
        with tempfile.TemporaryDirectory() as tmp:
            w=_new_workbook(ROOT/"templates/All Banner Tracking in Nov'26.xlsx")
            p=_save_with_excel_lock_fallback(w,Path(tmp)/'out.xlsx');w.close()
            self.assertEqual(repair_excel_package(p),{'removed_orphan_names':0,'fixed_drawing_elements':0})
            w=load_workbook(p);self.assertNotIn('Yes',w.defined_names);self.assertEqual(sum(len(s._images) for s in w),1);w.close()
    def test_fallback_when_excel_locks_target_is_also_repaired(self):
        with tempfile.TemporaryDirectory() as tmp:
            w=_new_workbook(ROOT/"templates/All Banner Tracking in Nov'26.xlsx");real_save=w.save;calls=[]
            def save(path):
                calls.append(path)
                if len(calls)==1:raise PermissionError('Excel lock')
                real_save(path)
            with patch.object(w,'save',side_effect=save):p=_save_with_excel_lock_fallback(w,Path(tmp)/'locked.xlsx')
            self.assertIn('_REFRESH_',p.name);self.assertEqual(repair_excel_package(p),{'removed_orphan_names':0,'fixed_drawing_elements':0});w.close()
    def test_valid_external_name_and_internal_names_are_preserved(self):
        xml=f'''<workbook xmlns="{MAIN}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalReferences><externalReference r:id="rId1"/></externalReferences><definedNames><definedName name="Good">'[1]Data'!$A$1</definedName><definedName name="Bad">'[2]Data'!$A$1</definedName><definedName name="Local">'Data'!$A$1</definedName><definedName name="Broken">#REF!</definedName><definedName name="Constant">"[2] #REF!"</definedName></definedNames></workbook>'''
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'names.xlsx'
            with zipfile.ZipFile(p,'w') as z:z.writestr('xl/workbook.xml',xml);z.writestr('untouched.txt','same')
            self.assertEqual(repair_excel_package(p)['removed_orphan_names'],2)
            with zipfile.ZipFile(p) as z:
                doc=minidom.parseString(z.read('xl/workbook.xml'));self.assertEqual([n.getAttribute('name') for n in doc.getElementsByTagNameNS(MAIN,'definedName')],['Good','Local','Constant'])
                self.assertEqual(z.read('untouched.txt'),b'same')
    def test_clean_workbook_is_byte_identical(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'clean.xlsx';w=Workbook();w.active['A1']='=SUM(1,2)';w.save(p);w.close();before=p.read_bytes()
            self.assertEqual(repair_excel_package(p),{'removed_orphan_names':0,'fixed_drawing_elements':0})
            self.assertEqual(p.read_bytes(),before)
