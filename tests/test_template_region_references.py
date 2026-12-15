import unittest

from openpyxl import Workbook

from banner_tracker.exporter import _repair_template_region_references


class TemplateRegionReferenceTests(unittest.TestCase):
    def test_ktl6_and_kcg4_are_repaired_in_retained_reference_sheets(self):
        workbook = Workbook()
        list_sales = workbook.active
        list_sales.title = "List Sales"
        list_sales.append([])
        list_sales.append(["No", "Region", "DEALER", "SALE NAME"])
        list_sales.append([1, "R3", "KCG4", "Person A"])

        index = workbook.create_sheet("Index")
        index.append([])
        index.append([None, "No.", "MATERIAL", None, None, None, None, None,
                      None, None, "REGION", "STORAGE"])
        index.append([None, 1, 4701, None, None, None, None, None, None, None,
                      "R3", "KTL6"])

        repaired = _repair_template_region_references(workbook)

        self.assertEqual(list_sales["B3"].value, "R4")
        self.assertEqual(index["K3"].value, "R4")
        self.assertEqual(repaired, {"List Sales": 1, "Index": 1})


if __name__ == "__main__":
    unittest.main()
