import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from openpyxl import Workbook
from warehouse.etl.excel_reconciliation import workbook_quantities, compare_quantities, warehouse_quantities


class ExcelReconciliationTests(unittest.TestCase):
    def test_formula_reference_survives_sorted_visible_rows(self):
        with tempfile.TemporaryDirectory() as directory:
            wb=Workbook(); ws=wb.active; ws.title='Deployed_Telegram'
            ws.append(['Dealer','Message ID','Message date','Dazz'])
            ws.append(['MDK2',100,datetime(2026,10,9),"=IFERROR('_Banner_Formula_Data'!$D$3,0)"])
            support=wb.create_sheet('_Banner_Formula_Data')
            support.append(['Key','Dealer','Message ID','Dazz']); support.append(['other','CA1',99,8])
            support.append(['MDK2|100','MDK2',100,1])
            path=Path(directory)/'out.xlsx'; wb.save(path)
            quantities, start, end=workbook_quantities(path)
            self.assertEqual(quantities,{('2026-10-09','MDK2',100,'Dazz'):1})
            self.assertEqual(str(start), '2026-10-09')
            self.assertEqual(start,end)

    def test_same_grand_total_does_not_hide_wrong_message_or_brand(self):
        a={('2026-10-09','MDK2',100,'Dazz'):1}
        b={('2026-10-09','CA1',200,'CBC'):1}
        result=compare_quantities(a,b)
        self.assertEqual(result['excel_total'],result['warehouse_total'])
        self.assertEqual(result['status'],'FAIL')
        self.assertEqual(len(result['differences']),2)

    def test_new_day_missing_from_warehouse_is_reported(self):
        a={('2026-10-09','CA1',1,'CBC'):612,('2026-10-13','CA1',2,'CBC'):34}
        b={('2026-10-09','CA1',1,'CBC'):612}
        result=compare_quantities(a,b)
        self.assertEqual((result['excel_total'],result['warehouse_total']),(646,612))
        self.assertEqual(result['differences'][0]['date'],'2026-10-13')

    def test_warehouse_rows_use_the_official_brand_quantities(self):
        actual=warehouse_quantities([{'Date':'2026-10-09','Dealer':'mdk2','Message ID':100,'Dazz':1,'CBC':0}])
        self.assertEqual(compare_quantities(actual,actual)['status'],'PASS')
