import unittest

from openpyxl import Workbook

from banner_tracker.exporter import _add_banner_people_metrics, _unique_sender_key


class UniqueSenderCountTests(unittest.TestCase):
    def test_same_sender_name_counts_once(self):
        forms = [
            {"sender_id": 1001, "sender_name": "An Tharin", "sender_username": ""},
            {"sender_id": 2002, "sender_name": " AN   THARIN ", "sender_username": "other"},
        ]
        self.assertEqual(len({_unique_sender_key(form) for form in forms}), 1)

    def test_summary_uses_only_deployed_rows(self):
        wb = Workbook()
        deployed = wb.active
        deployed.title = "Deployed_Telegram"
        deployed.append([])
        deployed.append([
            "Region", "Dealer", "Outlet Name", "Outlet Type", "Message ID",
            "Sender", "Username", "Telegram ID", "Latitude", "Longitude",
        ])
        deployed.append(["R2", "KHT3", "A", "Retail", 1, "An Tharin", "", 100])
        deployed.append(["R2", "KHT3", "B", "RT", 2, " AN  THARIN ", "", 200])
        summary = wb.create_sheet("Banner(R1-R8)")
        summary.cell(7, 3, "KHT3")
        extra = {"group_id": 9, "message_id": 99, "dealer": "KHT3", "region": "R2",
                 "outlet_type": "Retail", "sender_name": "Not Deployed",
                 "sender_username": "", "sender_id": 999}
        details = [
            {"group_id": 1, "message_id": message_id, "dealer": "KHT3",
             "banner_name": "CBC", "quantity": 1, "status": "OK"}
            for message_id in (1, 2)
        ]
        _add_banner_people_metrics(wb, [extra], details, None)
        self.assertEqual(summary.cell(7, 9).value, 0)  # neither report has GPS
        self.assertEqual(summary.cell(7, 10).value, 1)


if __name__ == "__main__":
    unittest.main()
