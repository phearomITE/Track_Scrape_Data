import math
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook
from banner_tracker.outlet_gps import OutletGPSIndex, EARTH_RADIUS_M, coordinates, distance_m
from banner_tracker.exporter import _add_banner_people_metrics


class OutletGPSTests(unittest.TestCase):
    def test_multiple_candidates_one_contribution(self):
        point = (13.35624668, 105.1354649)
        index = OutletGPSIndex([('A', *point), ('B', point[0]+0.00005, point[1])])
        match = index.match(*point)
        self.assertEqual(match['matches'], 2)
        self.assertEqual(int(match['status'] == 'MATCHED'), 1)

    def test_radius_edge(self):
        index = OutletGPSIndex([('A', 10, 105)])
        for distance, count in [(19.99, 1), (20, 1), (20.01, 0), (100, 0)]:
            delta = math.degrees(distance/EARTH_RADIUS_M)
            self.assertEqual(index.match(10+delta, 105)['matches'], count)

    def test_invalid_coordinates(self):
        index = OutletGPSIndex([('A', 10, 105)])
        for lat, lon in [(None, 105), ('', ''), ('nan', 105), (91, 105), (0, 0)]:
            self.assertIsNone(coordinates(lat, lon))
            self.assertEqual(index.match(lat, lon)['status'], 'MISSING_OR_INVALID_GPS')

    def test_antimeridian(self):
        index = OutletGPSIndex([('A', 10, 179.99999)])
        self.assertEqual(index.match(10, -179.99999)['matches'], 1)

    def test_index_agrees_with_brute_force(self):
        import random
        random.seed(42)
        rows = [(str(i), 13+random.uniform(-.001, .001), 105+random.uniform(-.001, .001))
                for i in range(200)]
        index = OutletGPSIndex(rows)
        for _, lat, lon in rows[:30]:
            expected = sum(distance_m((lat, lon), (a, b)) <= 20 for _, a, b in rows)
            self.assertEqual(index.match(lat, lon)['matches'], expected)

    def test_export_counts_and_audit(self):
        wb = Workbook()
        wb.active.title = 'Deployed_Telegram'
        ws = wb.active
        ws.append(['Dealer', 'Message ID', 'Sender', 'Outlet Type', 'Latitude', 'Longitude', 'Message date'])
        ws.append(['CA1', 1, 'Test', '', 13, 105, '2026-09-04'])
        ws.append(['CA1', 1, 'Test', '', 13, 105, '2026-09-04'])
        ws.append(['CA1', 2, 'Test', '', 13, 105, '2026-09-04'])
        ws.append(['CA1', 3, 'Test', 'RT', None, None, '2026-09-04'])
        ws.append(['CA1', 4, 'Test', 'RT', 14, 105, '2026-09-04'])
        summary = wb.create_sheet('Banner(R1-R8)')
        summary.cell(7, 3, 'CA1')
        summary.cell(8, 2, 'TOTAL R1')
        summary.cell(9, 2, 'GRAND TOTAL')
        index = OutletGPSIndex([('A', 13, 105), ('B', 13.00001, 105)])
        details = [
            {'group_id': 1, 'message_id': message_id, 'dealer': 'CA1',
             'banner_name': 'CBC', 'quantity': 1, 'status': 'OK'}
            for message_id in (1, 2, 3, 4)
        ]
        with patch('banner_tracker.exporter.OutletGPSIndex.from_workbook', return_value=index):
            _add_banner_people_metrics(wb, [], details, None)
        self.assertEqual([summary.cell(r, 9).value for r in (7, 8, 9)], [3, 3, 3])
        audit = list(wb['Outlet_GPS_Audit'].values)
        self.assertEqual(sum(r[-1] for r in audit[1:]), 3)
        self.assertEqual(audit[2][-2], 'DUPLICATE_REPORT')
        self.assertEqual(audit[4][-2], 'MISSING_OR_INVALID_GPS')
        self.assertEqual(audit[5][-2], 'VALID_GPS_NO_BASE_MATCH')
        self.assertEqual(audit[5][-1], 1)

    def test_valid_gps_counts_even_when_outlet_master_has_no_nearby_row(self):
        wb = Workbook()
        wb.active.title = 'Deployed_Telegram'
        deployed = wb.active
        deployed.append([
            'Dealer', 'Message ID', 'Sender', 'Outlet Type',
            'Latitude', 'Longitude', 'Message date',
        ])
        deployed.append([
            'CKS1', 91796, 'R8 PVH Khy Chandea (SO)', 'RT',
            14.03605542681959, 104.6028890328825, '2026-09-08',
        ])
        summary = wb.create_sheet('Banner(R1-R8)')
        summary.cell(7, 3, 'CKS1')
        summary.cell(8, 2, 'TOTAL R8')
        summary.cell(9, 2, 'GRAND TOTAL')
        index = OutletGPSIndex([('OTHER', 11.5, 104.9)])
        details = [{'group_id': 1, 'message_id': 91796, 'dealer': 'CKS1',
                    'banner_name': 'CBC', 'quantity': 1, 'status': 'OK'}]
        with patch('banner_tracker.exporter.OutletGPSIndex.from_workbook', return_value=index):
            _add_banner_people_metrics(wb, [], details, None)
        self.assertEqual(summary.cell(7, 9).value, 1)
        audit = list(wb['Outlet_GPS_Audit'].values)
        self.assertEqual(audit[1][-2:], ('VALID_GPS_NO_BASE_MATCH', 1))

    def test_gps_without_valid_banner_does_not_count_outlet_or_sender(self):
        wb = Workbook()
        wb.active.title = 'Deployed_Telegram'
        ws = wb.active
        ws.append(['Dealer', 'Message ID', 'Sender', 'Outlet Type',
                   'Latitude', 'Longitude', 'Message date'])
        ws.append(['KSP3', 252064, 'Test', 'WS', 11.466226, 104.5322377, '2026-09-03'])
        ws.append(['KSP3', 252111, 'Test', 'WS', 11.461552, 104.518333, '2026-09-03'])
        summary = wb.create_sheet('Banner(R1-R8)')
        summary.cell(7, 3, 'KSP3')
        with patch('banner_tracker.exporter.OutletGPSIndex.from_workbook',
                   return_value=OutletGPSIndex([('OTHER', 10.0, 104.0)])):
            _add_banner_people_metrics(wb, [], [], None)
        self.assertEqual(summary.cell(7, 9).value, 0)
        self.assertEqual(summary.cell(7, 10).value, 0)
        audit = list(wb['Outlet_GPS_Audit'].values)
        self.assertEqual([row[-2:] for row in audit[1:]],
                         [('NO_VALID_BANNER', 0), ('NO_VALID_BANNER', 0)])

    def test_missing_base_fails_clearly(self):
        with self.assertRaises(FileNotFoundError):
            OutletGPSIndex.from_workbook(Path('no_such_outlet_base.xlsx'))


if __name__ == '__main__':
    unittest.main()
