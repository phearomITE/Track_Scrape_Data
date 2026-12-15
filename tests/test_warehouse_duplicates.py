import unittest

from banner_tracker.exporter import (
    _banner_duplicate_key, _banner_nearby_key, _nearby_duplicate_distance,
)


class WarehouseDuplicateRuleTests(unittest.TestCase):
    def setUp(self):
        self.signature = (("Water", 1, "OK"),)
        self.report = {
            "submitted_at": "2026-09-01T08:00:00",
            "dealer": "CA6",
            "outlet_name": "Kru vann",
            "phone": "096 440 7878",
            "latitude": 11.510652,
            "longitude": 105.0383608,
            "sender_id": 533808838,
            "sender_name": "Sean Rout",
        }

    def test_sender_is_excluded(self):
        second = dict(self.report, sender_id=679483012, sender_name="Lang Sokhak")
        self.assertEqual(_banner_duplicate_key(self.report, self.signature),
                         _banner_duplicate_key(second, self.signature))

    def test_coordinates_or_quantity_make_distinct_report(self):
        moved = dict(self.report, latitude=11.51070)
        self.assertNotEqual(_banner_duplicate_key(self.report, self.signature),
                            _banner_duplicate_key(moved, self.signature))
        self.assertNotEqual(_banner_duplicate_key(self.report, self.signature),
                            _banner_duplicate_key(self.report, (("Water", 2, "OK"),)))

    def test_same_outlet_and_banner_within_20m_is_duplicate_even_if_phone_differs(self):
        second = dict(
            self.report,
            phone="",
            longitude=105.038429,
            sender_id=679483012,
        )
        self.assertEqual(
            _banner_nearby_key(self.report, self.signature),
            _banner_nearby_key(second, self.signature),
        )
        self.assertIsNotNone(_nearby_duplicate_distance(second, self.report))

    def test_same_outlet_more_than_20m_away_is_not_nearby_duplicate(self):
        moved = dict(self.report, longitude=105.0390)
        self.assertIsNone(_nearby_duplicate_distance(moved, self.report))


if __name__ == "__main__":
    unittest.main()
