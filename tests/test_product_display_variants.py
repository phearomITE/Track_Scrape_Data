import json
import tempfile
import unittest
from pathlib import Path

from banner_tracker.parser import (
    BannerNormalizer,
    parse_form,
    parse_product_display,
    parse_product_display_form,
    product_display_count,
    product_display_status,
    validate_report,
)


SAMPLE = """Dealer: CKS1
Outlet Name:ជ័យ សារឿន
Phone=0978030424
Outlet Type:DS
Bunner:
Program:
POSM:
*Product display: Yes
Remake Iusse:No Cambodia Cola 250ml"""

BTY8_SAMPLE = """Dealer: BTY8
Outlet Name: មាស ស្រីមុំ
Phone:0972835727
Outlet Type: RT
Banner Type:
POSM:
PROGRAM:
*Product Display: Yes
*Remark issue"""

KTL6_AUG28_SAMPLE = """Dealer: KTL6
Outlet Name: បងគីកី
Phone : NA
Outlet Type: RT
Banner Type :
POSM:
PROGRAM:
Emergency Outlet:
Attacking Stock Outlet:
Tour Program:
Key Wholesale:
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues: CBL លក់ដាច់"""


class ProductDisplayVariantTests(unittest.TestCase):
    def test_ktl6_aug28_forwarded_form_is_detected(self):
        form = parse_product_display_form(KTL6_AUG28_SAMPLE)
        self.assertIsNotNone(form)
        self.assertEqual(form.dealer, "KTL6")
        self.assertEqual(form.outlet_name, "បងគីកី")
        self.assertEqual(form.product_display, "Yes")

    def test_requested_report_is_valid_and_counts_yes(self):
        with tempfile.TemporaryDirectory() as tmp:
            aliases = Path(tmp) / "aliases.json"
            aliases.write_text(json.dumps({"CBC": ["CBC"]}), encoding="utf-8")
            result = validate_report(SAMPLE, "CKS1", BannerNormalizer(aliases))

        self.assertTrue(result.is_report_candidate)
        self.assertTrue(result.is_valid, result.errors)
        self.assertEqual(result.errors, ())
        self.assertEqual(result.form.phone, "0978030424")
        self.assertEqual(result.form.banner_text, "")
        self.assertEqual(result.form.product_display, "Yes")
        self.assertEqual(result.form.remark_issues, "No Cambodia Cola 250ml")
        self.assertEqual(parse_product_display(SAMPLE), "Yes")

    def test_product_display_yes_is_case_insensitive(self):
        for line in (
            "*product display: Yes",
            "*Product Display: yes",
            "Product display=YES",
            "product Display Yes",
            "ProductDisplay:Yes",
            "product-display：YES",
            "* Product Dispaly : 1",
            "• PRODUCT DISPLAY ✔",
        ):
            with self.subTest(line=line):
                self.assertEqual(parse_product_display(line), "Yes")

    def test_every_product_display_field_counts_regardless_of_value(self):
        variants = (
            "* Product Display :No",
            "* Product Display :Yes",
            "* Product Display : no",
            "Product Display",
            "* product Display",
            r"* Product Display \:No",
            "ProductDisplay:0",
            "product-display = maybe",
            "* Product Dispaly :",
        )
        for line in variants:
            with self.subTest(line=line):
                self.assertEqual(parse_product_display(line), "Yes")

        self.assertEqual(product_display_status("* Product Display: No"), "No")
        self.assertEqual(product_display_status("* Product Display: Yes"), "Yes")
        self.assertEqual(product_display_status("* Product Display:"), "")

        for stored in ("Yes", "yes", 1, "1", True):
            with self.subTest(stored=stored):
                self.assertEqual(product_display_count(stored), 1)
        for stored in ("No", "no", 0, "0", ""):
            with self.subTest(stored=stored):
                self.assertEqual(product_display_count(stored), 0)

    def test_central_product_display_no_or_blank_is_still_a_counted_form(self):
        for field in ("*Product Display: No", "Product Display", "* product Display :"):
            with self.subTest(field=field):
                report = f"Dealer: KRG7\nOutlet Name: Central Display Outlet\n{field}"
                form = parse_product_display_form(report)
                self.assertIsNotNone(form)
                self.assertEqual(form.product_display, "Yes")

    def test_empty_remark_label_without_colon_is_valid(self):
        with tempfile.TemporaryDirectory() as tmp:
            aliases = Path(tmp) / "aliases.json"
            aliases.write_text(json.dumps({"CBC": ["CBC"]}), encoding="utf-8")
            result = validate_report(BTY8_SAMPLE, "BTY8", BannerNormalizer(aliases))

        self.assertTrue(result.is_valid, result.errors)
        self.assertEqual(result.error_codes, ())
        self.assertEqual(result.form.dealer, "BTY8")
        self.assertEqual(result.form.phone, "0972835727")
        self.assertEqual(result.form.banner_text, "")
        self.assertEqual(result.form.product_display, "Yes")
        self.assertEqual(result.form.remark_issues, "")

    def test_central_product_display_does_not_require_banner_label(self):
        report = """Dealer: KRG7
Outlet Name: Central Display Outlet
Phone: 012345678
Outlet Type: WS
*Product Display: Yes
*Remark Issues:"""
        form = parse_product_display_form(report)
        self.assertIsNotNone(form)
        self.assertEqual(form.dealer, "KRG7")
        self.assertEqual(form.product_display, "Yes")
        self.assertEqual(form.banner_text, "")


if __name__ == "__main__":
    unittest.main()
