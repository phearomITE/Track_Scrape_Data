import csv
import tempfile
import unittest
from pathlib import Path
from openpyxl import Workbook
from banner_tracker.exporter import _monthly_dealer_targets, _refresh_banner_summary_values, _repair_banner_summary_dealer_layout
from warehouse.etl.targets import read_dealer_targets

ROOT = Path(__file__).resolve().parents[1]


class OctoberTargetTests(unittest.TestCase):
    def test_export_and_warehouse_share_all_october_targets(self):
        rows = read_dealer_targets(ROOT / 'reference/targets/Target_10-2026.csv')
        expected = {r['dealer_code']: r['banner_target'] for r in rows}
        self.assertEqual(_monthly_dealer_targets(None, '2026-10-03'), expected)
        self.assertEqual(_monthly_dealer_targets(None, '2026-10-31'), expected)
        self.assertEqual(len(expected), 65)
        self.assertEqual(expected["PTM6"], 60)
        self.assertEqual(sum(expected.values()), 2185)
        totals = {}
        for row in rows:
            totals[row['region']] = totals.get(row['region'], 0) + row['banner_target']
        self.assertEqual(totals, {'R1':460,'R2':360,'R3':285,'R4':265,
                                 'R5':270,'R6':175,'R7':250,'R8':120})

    def test_unknown_month_does_not_use_august(self):
        with self.assertRaisesRegex(ValueError, 'No approved dealer targets'):
            _monthly_dealer_targets(None, '2026-12-01')
        self.assertEqual(sum(_monthly_dealer_targets(None, '2026-08-31').values()), 1560)
        self.assertEqual(sum(_monthly_dealer_targets(None, '2026-09-30').values()), 2240)

    def test_october_summary_preserves_target_formulas_and_approved_inputs(self):
        wb = Workbook()
        wb.active.title = 'Deployed_Telegram'
        wb.active.append(['Dealer', 'Message date', 'Total', 'Day', 'Month', 'CBC'])
        ws = wb.create_sheet('Banner(R1-R8)')
        ws.cell(6, 2, 'Region'); ws.cell(6, 3, 'Dealer'); ws.cell(6, 4, 'TG')
        for day in range(1, 32):
            ws.cell(6, 12 + day, day)
        ws.cell(6, 44, 'CBC'); ws.cell(6, 46, 'Total')
        from banner_tracker.groups import DEALER_TO_REGION
        for row, (dealer, region) in enumerate(DEALER_TO_REGION.items(), 7):
            ws.cell(row, 2, region); ws.cell(row, 3, dealer); ws.cell(row, 4, '=1/0')
        _repair_banner_summary_dealer_layout(wb)
        _refresh_banner_summary_values(wb, '2026-10-31')
        values = {ws.cell(r, 3).value: ws.cell(r, 4).value for r in range(7, ws.max_row+1)
                  if ws.cell(r, 3).value in _monthly_dealer_targets(None, '2026-10-31')}
        self.assertEqual(len(values), 65)
        self.assertTrue(all(value.startswith('=SUMIF(') for value in values.values()))
        approved = {r[0]: r[1] for r in wb['_Banner_Month_Targets'].iter_rows(min_row=2, values_only=True)}
        self.assertEqual(approved, _monthly_dealer_targets(None, '2026-10-31'))

    def test_csv_rejects_bad_allocations(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / 'targets.csv'
            for value in ('-1', '1.5', 'NaN', 'Infinity'):
                path.write_text('target_month,region,dealer_code,banner_target\n2026-10-01,R1,CA1,' + value + '\n')
                with self.assertRaisesRegex(ValueError, 'Invalid target'):
                    read_dealer_targets(path)
            path.write_text('target_month,region,dealer_code,banner_target\n2026-10-01,R1,CA1,45\n2026-10-01,R1,CA1,45\n')
            with self.assertRaisesRegex(ValueError, 'Duplicate target'):
                read_dealer_targets(path)
