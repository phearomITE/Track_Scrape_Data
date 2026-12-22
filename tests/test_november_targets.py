import tempfile
import unittest
from pathlib import Path
from collections import defaultdict
from openpyxl import load_workbook
from banner_tracker.database import Database
from banner_tracker.exporter import _monthly_dealer_targets, export_excel
from banner_tracker.groups import DEALER_TO_REGION
from banner_tracker.settings import Settings
from warehouse.etl.targets import discover_target_workbooks, read_all_dealer_targets
ROOT=Path(__file__).resolve().parents[1]
TEMPLATE=ROOT/"templates/All Banner Tracking in Nov'26.xlsx"

class NovemberTargetsTests(unittest.TestCase):
    def test_uploaded_quantities_match_every_dealer_in_export_and_warehouse(self):
        w=load_workbook(TEMPLATE,data_only=True,read_only=True)
        expected=defaultdict(int)
        for row in w["Nov'26"].iter_rows(min_row=6,values_only=True):
            if row[2] in DEALER_TO_REGION:expected[row[2]]+=row[7]
        cached={row[2]:row[3] for row in w['Banner(R1-R8)'].iter_rows(min_row=7,values_only=True) if row[2] in DEALER_TO_REGION};w.close()
        self.assertEqual(expected,cached)
        self.assertEqual(_monthly_dealer_targets(None,'2026-11-03'),expected)
        self.assertEqual(_monthly_dealer_targets(None,'2026-11-30'),expected)
        rows=read_all_dealer_targets(discover_target_workbooks(ROOT/'reference/Target_Banner_By_Dealer.xlsx',ROOT/'reference/targets'))
        nov=[r for r in rows if r['target_month']=='2026-11-01']
        self.assertEqual({r['dealer_code']:r['banner_target'] for r in nov},expected)
        self.assertEqual(len(expected),65);self.assertEqual(sum(expected.values()),2115)
        totals=defaultdict(int)
        for row in nov:totals[row['region']]+=row['banner_target']
        self.assertEqual(totals,{'R1':390,'R2':375,'R3':290,'R4':260,'R5':290,'R6':165,'R7':220,'R8':125})
        self.assertEqual(expected['PTM6'],50)
        self.assertEqual(sum(_monthly_dealer_targets(None,'2026-10-31').values()),2185)
    def test_month_template_is_automatically_selected(self):
        settings=Settings.load(require_telegram=False)
        self.assertEqual(settings.banner_template_for_month('2026-11').resolve(),TEMPLATE.resolve())
    def test_real_november_export_keeps_formulas_and_repairs_old_month_filters(self):
        with tempfile.TemporaryDirectory() as tmp:
            root=Path(tmp);db=Database(root/'test.db')
            output=export_excel(db,TEMPLATE,root/'nov.xlsx','2026-11-01','2026-11-03')
            w=load_workbook(output,data_only=False);s=w['Banner(R1-R8)']
            headers={str(s.cell(6,c).value).strip():c for c in range(1,s.max_column+1)}
            dealers=[r for r in range(7,s.max_row+1) if s.cell(r,3).value in DEALER_TO_REGION]
            totals=[r for r in range(7,s.max_row+1) if str(s.cell(r,2).value or '').startswith(('TOTAL R','GRAND TOTAL'))]
            self.assertEqual(len(dealers),65);self.assertEqual(len(totals),9)
            for row in dealers:
                for col in [4,7,11,12,13,headers['CBC'],headers['Total'],*[headers[f'W{i}'] for i in range(1,6)]]:
                    self.assertEqual(s.cell(row,col).data_type,'f',s.cell(row,col).coordinate)
                formula=s.cell(row,13).value
                self.assertIn('DATE(2026,11,1)',formula)
                self.assertIn('DATE(2026,11,4)',formula)
                self.assertNotIn('DATE(2026,8',formula)
            for row in totals:
                for col in [4,7,13,headers['Total'],headers['W1']]:
                    self.assertEqual(s.cell(row,col).data_type,'f',s.cell(row,col).coordinate)
            approved={r[0]:r[1] for r in w['_Banner_Month_Targets'].iter_rows(min_row=2,values_only=True)}
            self.assertEqual(approved,_monthly_dealer_targets(None,'2026-11-03'))
            self.assertEqual(s['B3'].value,'All Banner Tracking in Nov 2026')
            self.assertEqual(w.calculation.calcMode,'auto');self.assertTrue(w.calculation.fullCalcOnLoad)
            self.assertIsNone(s['B1'].value)
            self.assertFalse(any(c.data_type=='f' and '#REF!' in c.value for row in s for c in row))
            w.close()
