import unittest
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook

from banner_tracker.exporter import (
    BannerNormalizer, _refresh_deployed_template_sheet, FORMULA_DATA_SHEET,
)


class ExecutionTemplateSourceTests(unittest.TestCase):
    def test_stale_quantities_duplicate_and_future_rows_do_not_survive_refresh(self):
        wb = Workbook()
        ws = wb.active
        ws.title = 'Deployed_Telegram'
        ws.append([])
        ws.append([
            'No', 'Region', 'Dealer', 'Outlet Name', 'Outlet Type', 'Phone',
            'Banner', 'POSM', 'PROGRAM', 'Latitude', 'Longitude', 'Has',
            'Message date', 'Message ID', 'Sender', 'Raw', 'Day', 'Month',
            'CBC', 'CB 4.4', 'CB Black', 'CB Lite', 'C-Cola', 'C-ED',
            'C-Sport', 'CB Wedding', 'Dazz', 'DAZZ ZERO', 'Exprez',
            'Wurkz Ice', 'Wurkz', 'Water', 'IZE', 'Total',
        ])
        for mid, day, quantity in [(1, 1, 8), (2, 1, 1), (3, 6, 2), (4, 9, 5)]:
            row = [None] * 34
            row[1:4] = ['R1', 'CA1', 'Outlet']
            row[6] = f'Dazz {quantity}'
            row[12:14] = [datetime(2026, 10, day, 9), mid]
            row[26] = quantity
            ws.append(row)
        # An earlier formula export must not retain its stale support values.
        support = wb.create_sheet(FORMULA_DATA_SHEET)
        support.append(['Key', 'Dealer', 'Message ID', 'Dazz'])
        support.append(['CA1|1', 'CA1', 1, 8])
        forms = [dict(group_id=100, message_id=1, dealer='CA1', region='R1',
                      submitted_at='2026-10-01T09:00:00+07:00',
                      original_banner_text='Dazz 1', outlet_name='Outlet',
                      phone='0123', latitude=11.5, longitude=104.9,
                      sender_id=123, sender_name='Person', raw_text='Banner Type: Dazz 1')]
        root = Path(__file__).resolve().parents[1]
        normalizer = BannerNormalizer(root / 'config/banner_aliases.json')
        _refresh_deployed_template_sheet(ws, forms, normalizer,
                                         report_start_date='2026-10-01',
                                         report_end_date='2026-10-08')
        self.assertEqual(ws.max_row, 3)
        self.assertEqual(ws.cell(3, 14).value, 1)
        support = wb[FORMULA_DATA_SHEET]
        headers = {c.value: c.column for c in support[1]}
        self.assertEqual(support.cell(2, headers['Dazz']).value, 1)
        self.assertEqual(ws.cell(3, 34).value, '=SUM(S3:AG3)')

