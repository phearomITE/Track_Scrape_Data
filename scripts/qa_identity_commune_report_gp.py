from __future__ import annotations

import sys
import argparse
from collections import defaultdict
from pathlib import Path
from zipfile import ZipFile

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from banner_tracker.commune import (
    commune_identity, default_commune_resolver, district_identity,
)
from banner_tracker.database import Database
from banner_tracker.groups import DEALER_TO_REGION, EXPECTED_DEALERS, normalized_dealer
from banner_tracker.staff_directory import load_staff_directory, normalize_telegram_id
from banner_tracker.telegram_identity import is_excluded_telegram_name
from banner_tracker.report_gp_exporter import (
    _historical_region_by_telegram_id,
    _load_dealer_headcounts,
    _load_region_headcounts,
)


ERROR_TOKENS = ("#REF!", "#NAME?", "#VALUE!", "#DIV/0!")


def check_formula_errors(path: Path) -> None:
    # Search the XML directly; loading every cell in the 8 MB Outlet workbook
    # only to find four short error tokens adds minutes to QA.
    with ZipFile(path) as archive:
        for member in archive.namelist():
            if not member.endswith(".xml"):
                continue
            payload = archive.read(member)
            for token in ERROR_TOKENS:
                if token.encode() in payload:
                    raise AssertionError(f"{path.name} {member}: {token}")


def check_identity_sheet(
    workbook,
    file_name: str,
    sheet_name: str,
    header_row: int,
    first_data_row: int,
    expected_prefix: list[str],
) -> dict[str, int]:
    sheet = workbook[sheet_name]
    rows = sheet.iter_rows(min_row=header_row, values_only=True)
    header_values = next(rows, ())
    headers = list(header_values[:len(expected_prefix)])
    if headers != expected_prefix:
        raise AssertionError(f"{file_name}/{sheet_name} headers: {headers}")
    has_telegram_identity = all(
        column in expected_prefix for column in ("ID", "Telegram Name", "Name")
    )
    id_index = expected_prefix.index("ID") if has_telegram_identity else -1
    telegram_index = expected_prefix.index("Telegram Name") if has_telegram_identity else -1
    name_index = expected_prefix.index("Name") if has_telegram_identity else -1
    checked = mapped = 0
    for row_number, values in enumerate(rows, first_data_row):
        first = str(values[0] or "").strip()
        if not first or first.startswith("TOTAL") or first == "GRAND TOTAL":
            continue
        checked += 1
        if not has_telegram_identity:
            continue
        telegram_id = normalize_telegram_id(values[id_index])
        if not telegram_id:
            raise AssertionError(f"{file_name}/{sheet_name} row {row_number} has blank ID")
        if telegram_id == "636032685":
            if values[telegram_index] != "Cheat Un":
                raise AssertionError("Cheat Un Telegram profile was changed")
            if values[name_index] != "UN Cheat":
                raise AssertionError("Cheat Un was not mapped to UN Cheat by Telegram ID")
            mapped += 1
    return {"rows": checked, "cheat_un_rows": mapped}


def check_report_gp(
    db: Database, start_date: str, end_date: str, output: Path
) -> dict[str, int]:
    master_path = ROOT / "templates" / "R1-R8-Master List.xlsx"
    directory = load_staff_directory(master_path)
    region_headcounts = _load_region_headcounts(
        master_path, _historical_region_by_telegram_id(db)
    )
    dealer_headcounts = _load_dealer_headcounts(master_path)
    resolver = default_commune_resolver(ROOT)
    expected = {
        region: {"SO": set(), "SS": set(), "district": set(), "commune": set(), "reports": 0}
        for region in EXPECTED_DEALERS
    }
    expected_dealer = {
        dealer: {"SO": set(), "SS": set(), "district": set(), "commune": set(), "reports": 0}
        for dealer in DEALER_TO_REGION
    }
    global_districts: set[str] = set()
    global_communes: set[str] = set()
    with db.connect() as connection:
        rows = connection.execute(
            """SELECT v.* FROM outlet_visits v
               LEFT JOIN telegram_groups g ON g.group_id=v.group_id
               WHERE (g.group_id IS NULL OR g.source_kind='EXECUTION')
                 AND (g.group_id IS NULL OR g.is_active=1)
                 AND substr(v.submitted_at,1,10) BETWEEN ? AND ?""",
            (start_date, end_date),
        ).fetchall()
    for source in rows:
        row = dict(source)
        if is_excluded_telegram_name(row.get("sender_name") or ""):
            continue
        dealer = normalized_dealer(row.get("dealer"))
        region = DEALER_TO_REGION.get(dealer, "")
        if region not in expected or dealer not in expected_dealer:
            continue
        expected[region]["reports"] += 1
        expected_dealer[dealer]["reports"] += 1
        telegram_id = normalize_telegram_id(row.get("sender_id"))
        member = directory.get(telegram_id)
        if member and member.role in {"SO", "SS"}:
            expected[region][member.role].add(telegram_id)
            expected_dealer[dealer][member.role].add(telegram_id)
        commune = resolver.resolve(row.get("latitude"), row.get("longitude"))
        commune_key = commune_identity(commune)
        district_key = district_identity(commune)
        if district_key:
            expected[region]["district"].add(district_key)
            expected_dealer[dealer]["district"].add(district_key)
            global_districts.add(district_key)
        if commune_key:
            expected[region]["commune"].add(commune_key)
            expected_dealer[dealer]["commune"].add(commune_key)
            global_communes.add(commune_key)

    workbook = load_workbook(output, read_only=True, data_only=False)
    try:
        if workbook.sheetnames != [
            "Report GP", "Report with Dealer", "Remark Detail", "Pin Detail", "All_Sale_From_Telegram",
        ]:
            raise AssertionError(f"Report GP sheets: {workbook.sheetnames}")
        sheet = workbook["Report GP"]
        for row, region in enumerate(EXPECTED_DEALERS, 10):
            planned = region_headcounts.get(region, {})
            actual = (sheet.cell(row, 4).value, sheet.cell(row, 5).value,
                      sheet.cell(row, 8).value, sheet.cell(row, 9).value,
                      sheet.cell(row, 10).value, sheet.cell(row, 11).value)
            wanted = (planned.get("SO", len(expected[region]["SO"])),
                      planned.get("SS", len(expected[region]["SS"])),
                      len(expected[region]["district"]), len(expected[region]["commune"]),
                      expected[region]["reports"], f"=IFERROR(J{row}/G{row},0)")
            if actual != wanted:
                raise AssertionError(f"Report GP {region}: actual={actual}, expected={wanted}")
        global_expected = (len(global_districts), len(global_communes))
        global_actual = (sheet["H18"].value, sheet["I18"].value)
        if global_actual != global_expected:
            raise AssertionError(
                f"Report GP global locations: actual={global_actual}, "
                f"expected={global_expected}"
            )
        dealer_sheet = workbook["Report with Dealer"]
        row = 10
        for region, dealers in EXPECTED_DEALERS.items():
            for dealer in dealers:
                actual = (
                    dealer_sheet.cell(row, 2).value, dealer_sheet.cell(row, 3).value,
                    dealer_sheet.cell(row, 4).value, dealer_sheet.cell(row, 5).value,
                    dealer_sheet.cell(row, 8).value, dealer_sheet.cell(row, 9).value,
                    dealer_sheet.cell(row, 10).value, dealer_sheet.cell(row, 11).value,
                )
                dealer_expected = expected_dealer[dealer]
                planned = dealer_headcounts.get(dealer, {})
                wanted = (
                    region, dealer,
                    planned.get("SO", len(dealer_expected["SO"])),
                    planned.get("SS", len(dealer_expected["SS"])),
                    len(dealer_expected["district"]), len(dealer_expected["commune"]),
                    dealer_expected["reports"], f"=IFERROR(J{row}/G{row},0)",
                )
                if actual != wanted:
                    raise AssertionError(
                        f"Report with Dealer {dealer}: actual={actual}, expected={wanted}"
                    )
                row += 1
        if row != 75 or dealer_sheet["B75"].value != "Grand Total":
            raise AssertionError("Report with Dealer does not contain exactly 65 dealer rows")
        dealer_global_actual = (
            dealer_sheet["H75"].value, dealer_sheet["I75"].value,
        )
        if dealer_global_actual != global_expected:
            raise AssertionError(
                f"Report with Dealer global locations: actual={dealer_global_actual}, "
                f"expected={global_expected}"
            )
    finally:
        workbook.close()
    return {
        "source_rows": len(rows), "staff_ids": len(directory),
        "global_districts": len(global_districts),
        "global_communes": len(global_communes),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Validate one monthly export bundle.")
    parser.add_argument(
        "--month", default="2026-09",
        help="Reporting month in YYYY-MM format (default: 2026-09).",
    )
    args = parser.parse_args()
    from banner_tracker.reporting_period import monthly_filename

    exports = ROOT / "exports"
    for path in exports.glob("*.xlsx"):
        check_formula_errors(path)

    outlet = exports / monthly_filename("outlet_visit", args.month)
    outlet_workbook = load_workbook(outlet, read_only=True, data_only=False)
    product_path = exports / monthly_filename("product_display", args.month)
    product_workbook = load_workbook(product_path, read_only=True, data_only=False)
    try:
        if "Raw Data" in outlet_workbook.sheetnames:
            raise AssertionError("Outlet Visit still contains Raw Data")
        outlet_dates = [
            value for (value,) in outlet_workbook["Outlet_Visit"].iter_rows(
                min_row=2, max_col=1, values_only=True
            ) if value is not None
        ]
        if not outlet_dates:
            raise AssertionError("Outlet_Visit has no dates")
        start_date = min(outlet_dates).date().isoformat() if hasattr(min(outlet_dates), "date") else str(min(outlet_dates))[:10]
        end_date = max(outlet_dates).date().isoformat() if hasattr(max(outlet_dates), "date") else str(max(outlet_dates))[:10]
        results = {
        "outlet_daily": check_identity_sheet(
            outlet_workbook, outlet.name, "Daily Summary", 5, 6,
            ["Date", "Region", "Dealer", "Telegram Name", "Name", "ID", "District", "Commune"],
        ),
        "outlet_by_date": check_identity_sheet(
            outlet_workbook, outlet.name, "Summary By Date", 6, 7,
            ["Region", "Dealer", "Name", "District", "Commune"],
        ),
        "product_performance": check_identity_sheet(
            product_workbook, product_path.name, "Performance", 5, 6,
            ["Region", "Dealer", "Telegram Name", "Name", "ID", "Commune"],
        ),
        "report_gp": check_report_gp(
            Database(ROOT / "data" / "banner_tracking.db"), start_date, end_date,
            exports / monthly_filename("report_gp", args.month),
        ),
        }
    finally:
        outlet_workbook.close()
        product_workbook.close()
    print({"status": "OK", **results})


if __name__ == "__main__":
    main()
