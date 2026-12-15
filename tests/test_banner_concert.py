from pathlib import Path
from datetime import datetime
import openpyxl
import pytest

from banner_tracker.parser import parse_form, BannerNormalizer, BannerItem
from banner_tracker.exporter import OFFICIAL_BANNERS, DEPLOYED_BRAND_LABELS, export_excel
from banner_tracker.database import Database
from banner_tracker.settings import Settings

ROOT = Path(__file__).resolve().parent.parent


def test_banner_concert_parsing_variants():
    normalizer = BannerNormalizer(ROOT / "config" / "banner_aliases.json")

    variants = [
        ("Concert 1", 1),
        ("Concert:1", 1),
        ("Concert1", 1),
        ("Concert", 1),
        ("Concert: 1", 1),
        ("Concert=1", 1),
        ("Concert 1m", 1),
        ("Concert 1 m", 1),
        ("Banner Concert 1", 1),
        ("Banner Concert:1", 1),
        ("Banner Concert1", 1),
        ("Banner Concert", 1),
        ("Banner Concert: 1", 1),
        ("1 Concert", 1),
        ("1Concert", 1),
        ("Consert 1", 1),
        ("Banner Consert 1", 1),
        ("Concert 2", 2),
        ("Concert: 2", 2),
        ("Banner Concert: 2", 2),
    ]

    for text, expected_qty in variants:
        items = normalizer.parse(text)
        assert len(items) == 1, f"Failed for {text!r}: got {items}"
        assert items[0].official_name == "Banner Concert", f"Failed name for {text!r}: {items[0]}"
        assert items[0].quantity == expected_qty, f"Failed quantity for {text!r}: {items[0]}"
        assert items[0].status == "OK", f"Failed status for {text!r}: {items[0]}"


def test_banner_concert_in_composite():
    normalizer = BannerNormalizer(ROOT / "config" / "banner_aliases.json")
    text = "Concert 1, Water 1"
    items = normalizer.parse(text)
    assert len(items) == 2
    names = {item.official_name: item.quantity for item in items}
    assert names.get("Banner Concert") == 1
    assert names.get("Water") == 1


def test_user_sample_form():
    sample = """Dealer:KKG3
Outlet Name:លោកគ្រូ
Phone :
Outlet Type:Ds
Banner Type : Concert 1
POSM:
PROGRAM: 
Emergency Outlet: 
Attacking Stock Outlet:
Tour Program Outlet:
Key Wholesale:
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes 
*Remark Issues:"""

    form = parse_form(sample)
    assert form is not None
    assert form.dealer == "KKG3"
    assert form.outlet_name == "លោកគ្រូ"
    assert form.outlet_type == "DS"
    assert form.banner_text == "Concert 1"
    assert form.product_display == "Yes"

    normalizer = BannerNormalizer(ROOT / "config" / "banner_aliases.json")
    items = normalizer.parse(form.banner_text)
    assert len(items) == 1
    assert items[0].official_name == "Banner Concert"
    assert items[0].quantity == 1


def test_banner_concert_columns_in_template():
    tmpl_path = ROOT / "templates" / "All Banner Tracking in Nov'26.xlsx"
    wb = openpyxl.load_workbook(tmpl_path, data_only=False)

    ws_dep = wb["Deployed_Telegram"]
    headers = {
        str(ws_dep.cell(2, c).value).strip(): c
        for c in range(1, ws_dep.max_column + 1)
        if ws_dep.cell(2, c).value not in (None, "")
    }

    assert "IZE" in headers
    assert "Banner Concert" in headers
    assert "Total\nBanner" in headers or "Total Banner" in headers

    ize_col = headers["IZE"]
    concert_col = headers["Banner Concert"]
    total_col = headers.get("Total\nBanner") or headers.get("Total Banner")

    # Banner Concert must continue immediately after IZE
    assert concert_col == ize_col + 1
    # Total Banner must be immediately after Banner Concert
    assert total_col == concert_col + 1

    # Verify Summary Sheet Banner(R1-R8)
    ws_sum = wb["Banner(R1-R8)"]
    sum_headers = {
        str(ws_sum.cell(6, c).value).strip(): c
        for c in range(1, ws_sum.max_column + 1)
        if ws_sum.cell(6, c).value not in (None, "")
    }
    assert "IZE" in sum_headers
    assert "Banner Concert" in sum_headers
    sum_ize = sum_headers["IZE"]
    sum_concert = sum_headers["Banner Concert"]
    assert sum_concert == sum_ize + 1

    wb.close()
