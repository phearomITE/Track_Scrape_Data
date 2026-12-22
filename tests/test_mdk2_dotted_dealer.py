import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook

from banner_tracker.database import Database
from banner_tracker.exporter import export_excel
from banner_tracker.parser import BannerNormalizer, parse_form, validate_report

ROOT = Path(__file__).resolve().parents[1]


def caption(banner, outlet='Che Kanha'):
    return (f'.Dealer: MDK2\nOutlet Name: {outlet}\nPhone :\nOutlet Type: DS\n'
            f'Banner Type : {banner}\nPROGRAM:\nEmergency Outlet:\nAttacking Stock:\n'
            'Tour Program:\nKey Wholesale:\nWater:1\nC-Cola:1\nIze PET 300mL:1\n'
            'Ize PET 1500mL:1\n* Product Display :\n*Remark Issues:')


class MDK2DottedDealerTests(unittest.TestCase):
    def test_all_nine_supplied_reports_map_to_sixteen_banners(self):
        normalizer = BannerNormalizer(ROOT / 'config/banner_aliases.json')
        cases = [
            ('CBL 2, Exprezz 1', {'CB Lite': 2, 'Exprez': 1}),
            ('ED1', {'C-ED': 1}), ('Dazz 1', {'Dazz': 1}),
            ('Exprezz 1', {'Exprez': 1}), ('Wurkz ice 1', {'Wurkz Ice': 1}),
            ('1Dazz, 1Wurkz Ice, 1 C Cola, 1 Wurkz', {'Dazz': 1, 'Wurkz Ice': 1, 'C-Cola': 1, 'Wurkz': 1}),
            ('Exprezz 1, Lite 2', {'Exprez': 1, 'CB Lite': 2}),
            ('Lite 1', {'CB Lite': 1}), ('Exprezz 1', {'Exprez': 1}),
        ]
        total = 0
        for banner, expected in cases:
            with self.subTest(banner=banner):
                raw = caption(banner)
                form = parse_form(raw)
                self.assertEqual(form.dealer, 'MDK2')
                self.assertEqual(form.phone, '')
                result = validate_report(raw, 'MDK2', normalizer)
                self.assertNotIn('DEALER_MISMATCH', result.error_codes)
                self.assertNotIn('Dealer', ';'.join(result.errors))
                actual = {item.official_name: item.quantity for item in result.items}
                self.assertEqual(actual, expected)  # Product stock fields are excluded.
                total += sum(actual.values())
        self.assertEqual(total, 16)

    def test_decimal_brand_comma_does_not_inflate_quantity(self):
        normalizer = BannerNormalizer(ROOT / 'config/banner_aliases.json')
        items = normalizer.parse('CB4,4:1 CB Spot :1')
        self.assertEqual({x.official_name: x.quantity for x in items}, {'CB 4.4': 1, 'C-Sport': 1})

    def test_export_recovers_previously_rejected_caption_and_is_idempotent(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            db = Database(root / 'tracker.db')
            db.upsert_group(100, 'R7-MDK2 Execution Excellent', 'R7', 'MDK2')
            db.save_invalid_report(group_id=100, message_id=137468,
                submitted_at=datetime(2026, 10, 9, 11, 44, tzinfo=ZoneInfo('Asia/Phnom_Penh')),
                sender_id=77, sender_name='Person', sender_username='', region='R7', dealer='MDK2',
                error_codes=['MISSING_LABEL'], error_message='Missing Dealer', raw_text=caption('Exprezz 1'))
            output = root / 'out.xlsx'
            for _ in range(2):
                export_excel(db, root / 'absent-template.xlsx', output, '2026-10-01', '2026-10-13')
            with db.connect() as con:
                self.assertEqual(con.execute('SELECT count(*) FROM banner_forms').fetchone()[0], 1)
                self.assertEqual(tuple(con.execute('SELECT banner_name,quantity FROM banner_details').fetchone()), ('Exprez', 1))
            wb = load_workbook(output)
            # Template-free export still contains the recovered caption.
            values = [v for ws in wb.worksheets for row in ws.iter_rows(values_only=True) for v in row]
            self.assertIn('Che Kanha', values)
            wb.close()

