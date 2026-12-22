"""Excel workbook exporter for CMFB POSM Support Critical Location.

Produces a styled, formula-driven Excel workbook matching the repo's
tracking conventions:
- ``Critical Location (R1-R8)``: Region/Dealer summary with union commune
  counts (``Total Commune Visit``, ``First Priority``, ``Second Priority``,
  ``Normal``) plus ``Total Reports``, ``With GPS``, ``No GPS``, and
  ``% First Priority`` computed live via Excel ``COUNTIFS``/``SUM`` formulas.
- ``Summary by Region``: Regional roll-up across R1–R8.
- ``Unique_Communes``: Deduplicated (Dealer, Commune) union table backing
  the summary formulas.
- ``Deployed_Telegram``: Full report-level table with POSM details, GPS,
  Commune, Com_code, Priority Status, Image link, Topic, and Telegram ID.
"""
from __future__ import annotations

import os
import shutil
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Sequence

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .commune_priority import (
    PRIORITY_FIRST,
    PRIORITY_NORMAL,
    PRIORITY_SECOND,
    CommunePriorityLookup,
    default_commune_priority,
    normalize_com_code,
    normalize_priority_status,
)
from .critical_location_parser import (
    CriticalLocationReport,
    deduplicate_critical_location_reports,
    infer_region_dealer,
)
from .groups import EXPECTED_DEALERS

SUMMARY_SHEET_NAME = "Critical Location (R1-R8)"
REGION_SHEET_NAME = "Summary by Region"
UNION_SHEET_NAME = "Unique_Communes"
DEPLOYED_SHEET_NAME = "Deployed_Telegram"

DEPLOYED_HEADERS = [
    "No",
    "Region",
    "Dealer",
    "Outlet Name",
    "Outlet Type",
    "Phone",
    "Banner Type",
    "POSM",
    "PROGRAM",
    "Emergency Outlet",
    "Attacking Stock",
    "Tour Program",
    "Key Wholesale",
    "Water",
    "C-Cola",
    "Ize PET 300mL",
    "Ize PET 1500mL",
    "Product Display",
    "Remark Issues",
    "Latitude",
    "Longitude",
    "Com_code",
    "Commune",
    "District",
    "Province",
    "Priority Status",
    "Grade",
    "Image",
    "Has",
    "Message date",
    "Message ID",
    "Sender",
    "Topic",
    "Raw",
    "Day",
    "Month",
    "Telegram ID",
]

UNION_HEADERS = [
    "No",
    "Dealer",
    "Region",
    "Com_code",
    "Commune",
    "District",
    "Province",
    "Priority Status",
    "Grade",
    "Total Visits",
    "First Visit",
    "Latest Visit",
    "POSM Summary",
]

# Corporate palette matching Banner/Cooler Box workbooks
NAVY_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
BLUE_HDR_FILL = PatternFill(start_color="0070C0", end_color="0070C0", fill_type="solid")
SUBTOTAL_FILL = PatternFill(start_color="0070C0", end_color="0070C0", fill_type="solid")
GRAND_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
YELLOW_ACCENT = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
SOFT_YELLOW_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
FIRST_HDR_FILL = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
SECOND_HDR_FILL = PatternFill(start_color="ED7D31", end_color="ED7D31", fill_type="solid")
NORMAL_HDR_FILL = PatternFill(start_color="548235", end_color="548235", fill_type="solid")
FIRST_CELL_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
SECOND_CELL_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
NORMAL_CELL_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
GREEN_HDR_FILL = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")
GRAY_HDR_FILL = PatternFill(start_color="8497B0", end_color="8497B0", fill_type="solid")
ZEBRA_FILL = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")
LINK_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="1F4E78")
SUBTITLE_FONT = Font(name="Calibri", size=11, bold=True, color="000000")
HDR_WHITE_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
HDR_DARK_FONT = Font(name="Calibri", size=10, bold=True, color="000000")
DATA_FONT = Font(name="Calibri", size=10, color="000000")
BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="000000")
WHITE_BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
LINK_FONT = Font(name="Calibri", size=10, color="0563C1", underline="single")

THIN_SIDE = Side(border_style="thin", color="BFBFBF")
MED_SIDE = Side(border_style="medium", color="1F4E78")
GRID_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
SUBTOTAL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=MED_SIDE, bottom=MED_SIDE)


def _save_with_excel_lock_fallback(wb: openpyxl.Workbook, output: Path) -> Path:
    output.parent.mkdir(parents=True, exist_ok=True)
    temp_target = output.with_name(
        f"{output.stem}.tmp_{os.getpid()}_{datetime.now().strftime('%H%M%S')}{output.suffix}"
    )
    wb.save(temp_target)

    try:
        if output.exists():
            try:
                os.replace(temp_target, output)
            except (PermissionError, OSError):
                shutil.copy2(temp_target, output)
                temp_target.unlink(missing_ok=True)
        else:
            temp_target.rename(output)
        return output
    except (PermissionError, OSError):
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback = output.with_name(f"{output.stem}_{timestamp}{output.suffix}")
        try:
            if temp_target.exists():
                shutil.copy2(temp_target, fallback)
                temp_target.unlink(missing_ok=True)
            else:
                wb.save(fallback)
        except Exception:
            pass
        print(
            f"WARNING: Target workbook is locked by Excel: {output.name}. Saved to fallback: {fallback.name}"
        )
        return fallback


def _extract_report_date(rep: CriticalLocationReport) -> date | None:
    if rep.report_date is not None:
        return rep.report_date
    return None


def _resolve_report_geography(
    rep: CriticalLocationReport,
    priority_lookup: CommunePriorityLookup,
) -> CriticalLocationReport:
    if (not rep.region or not rep.dealer):
        inf_r, inf_d = infer_region_dealer(
            rep.raw_text, topic_name=rep.topic_name, sender_name=rep.sender
        )
        if not rep.region and inf_r:
            rep.region = inf_r
        if not rep.dealer and inf_d:
            rep.dealer = inf_d

    if rep.priority_status:
        rep.priority_status = normalize_priority_status(rep.priority_status)
    if rep.com_code:
        rep.com_code = normalize_com_code(rep.com_code)

    if (not rep.commune or not rep.priority_status) and (
        rep.has_gps or rep.com_code or rep.raw_text
    ):
        if rep.com_code and not rep.priority_status:
            entry = priority_lookup.priority_for_code(rep.com_code)
            if entry is not None:
                rep.commune = rep.commune or entry.commune_name
                rep.district = rep.district or entry.district_name
                rep.province = rep.province or entry.province_name
                rep.grade_commune = rep.grade_commune or entry.grade
                rep.priority_status = entry.status
        elif rep.has_gps:
            resolved = priority_lookup.resolve_pin(
                rep.latitude,
                rep.longitude,
                dealer=rep.dealer,
                location_text=rep.raw_text,
            )
            if resolved.com_code or resolved.commune:
                rep.com_code = rep.com_code or resolved.com_code
                rep.commune = rep.commune or resolved.commune
                rep.district = rep.district or resolved.district
                rep.province = rep.province or resolved.province
                rep.grade_commune = rep.grade_commune or resolved.grade
                rep.priority_status = rep.priority_status or resolved.priority_status

    return rep


def load_critical_location_reports_from_workbook(
    xlsx_path: Path,
    *,
    priority_lookup: CommunePriorityLookup | None = None,
) -> list[CriticalLocationReport]:
    """Read existing rows from Deployed_Telegram for incremental MTD merging."""
    path = Path(xlsx_path)
    if not path.exists():
        return []

    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        if DEPLOYED_SHEET_NAME not in wb.sheetnames:
            return []
        ws = wb[DEPLOYED_SHEET_NAME]
        rows = list(ws.iter_rows(min_row=1, values_only=True))
    finally:
        wb.close()

    header_idx = None
    col_map: dict[str, int] = {}
    for idx, row in enumerate(rows[:10]):
        labels = [str(c or "").strip().lower() for c in row]
        if "region" in labels and "dealer" in labels and "outlet name" in labels:
            header_idx = idx
            for c_idx, lbl in enumerate(labels):
                col_map[lbl] = c_idx
            break

    if header_idx is None:
        return []

    def _get(row: tuple, header: str) -> str:
        idx = col_map.get(header.lower())
        if idx is None or idx >= len(row) or row[idx] is None:
            return ""
        val = row[idx]
        if isinstance(val, datetime):
            return val.strftime("%Y-%m-%d %H:%M:%S")
        return str(val).strip()

    def _float_or_none(val: str) -> float | None:
        if not val:
            return None
        try:
            return float(val)
        except ValueError:
            return None

    lookup = priority_lookup or default_commune_priority()
    out: list[CriticalLocationReport] = []
    for row in rows[header_idx + 1 :]:
        if not any(row):
            continue
        dealer = _get(row, "dealer")
        region = _get(row, "region")
        outlet = _get(row, "outlet name")
        msg_id_raw = _get(row, "message id")
        if not dealer and not outlet and not msg_id_raw:
            continue
        try:
            msg_id = int(float(msg_id_raw)) if msg_id_raw else 0
        except ValueError:
            msg_id = 0

        img_val = _get(row, "image")
        if img_val.upper() == "OPEN IMAGE":
            img_val = ""
        has_val = _get(row, "has") or ("Yes" if img_val else "No")

        rep = CriticalLocationReport(
            region=region,
            dealer=dealer,
            outlet_name=outlet,
            outlet_type=_get(row, "outlet type"),
            phone=_get(row, "phone"),
            banner_type=_get(row, "banner type"),
            posm=_get(row, "posm"),
            program=_get(row, "program"),
            emergency_outlet=_get(row, "emergency outlet"),
            attacking_stock=_get(row, "attacking stock"),
            tour_program=_get(row, "tour program"),
            key_wholesale=_get(row, "key wholesale"),
            water=_get(row, "water"),
            c_cola=_get(row, "c-cola"),
            ize_pet_300ml=_get(row, "ize pet 300ml"),
            ize_pet_1500ml=_get(row, "ize pet 1500ml"),
            product_display=_get(row, "product display"),
            remark=_get(row, "remark issues"),
            latitude=_float_or_none(_get(row, "latitude")),
            longitude=_float_or_none(_get(row, "longitude")),
            com_code=_get(row, "com_code"),
            commune=_get(row, "commune"),
            district=_get(row, "district"),
            province=_get(row, "province"),
            priority_status=_get(row, "priority status"),
            grade_commune=_get(row, "grade"),
            has_status=has_val,
            message_date=_get(row, "message date"),
            message_id=msg_id,
            sender=_get(row, "sender"),
            topic_name=_get(row, "topic"),
            image_url=img_val,
            raw_text=_get(row, "raw"),
            telegram_id=_get(row, "telegram id"),
        )
        _resolve_report_geography(rep, lookup)
        out.append(rep)
    return out


def build_union_commune_rows(
    reports: Sequence[CriticalLocationReport],
) -> list[dict[str, object]]:
    """Aggregate unique (dealer, commune_key) pairs for union commune counting."""
    grouped: dict[tuple[str, str], list[CriticalLocationReport]] = defaultdict(list)
    for rep in reports:
        ckey = rep.commune_key
        if not rep.dealer or not ckey:
            continue
        grouped[(rep.dealer.upper(), ckey)].append(rep)

    rows: list[dict[str, object]] = []
    for (dealer, _ckey), items in sorted(
        grouped.items(),
        key=lambda kv: (kv[1][0].region or "ZZ", kv[0][0], kv[1][0].commune or kv[0][1]),
    ):
        first = items[0]
        dates = sorted(d for d in (r.message_date for r in items) if d)
        posms = []
        seen_posm: set[str] = set()
        for r in items:
            p = (r.posm or "").strip()
            if p and p.lower() not in seen_posm:
                seen_posm.add(p.lower())
                posms.append(p)
        rows.append(
            {
                "dealer": dealer,
                "region": first.region,
                "com_code": first.com_code,
                "commune": first.commune,
                "district": first.district,
                "province": first.province,
                "priority_status": normalize_priority_status(first.priority_status)
                or PRIORITY_NORMAL,
                "grade": first.grade_commune,
                "total_visits": len(items),
                "first_visit": dates[0][:10] if dates else "",
                "latest_visit": dates[-1][:10] if dates else "",
                "posm_summary": "; ".join(posms),
            }
        )
    return rows


def _populate_deployed_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    reports: Sequence[CriticalLocationReport],
) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.sheet_properties.tabColor = "FF0000"

    last_col_letter = get_column_letter(len(DEPLOYED_HEADERS))
    end_data_row = max(3, len(reports) + 2)

    ws["A1"] = "Filtered Reports:"
    ws["A1"].font = BOLD_FONT
    ws["B1"] = f"=SUBTOTAL(103, B3:B{end_data_row})"
    ws["B1"].font = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    ws["C1"] = "With Commune / Priority:"
    ws["C1"].font = BOLD_FONT
    priority_col_ltr = get_column_letter(DEPLOYED_HEADERS.index("Priority Status") + 1)
    ws["D1"] = f"=SUBTOTAL(103, {priority_col_ltr}3:{priority_col_ltr}{end_data_row})"
    ws["D1"].font = Font(name="Calibri", size=11, bold=True, color="00B050")
    ws.row_dimensions[1].height = 22

    for col_idx, h_text in enumerate(DEPLOYED_HEADERS, start=1):
        cell = ws.cell(row=2, column=col_idx, value=h_text)
        cell.fill = NAVY_FILL
        cell.font = HDR_WHITE_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = GRID_BORDER
    ws.row_dimensions[2].height = 26

    col_index = {h: idx + 1 for idx, h in enumerate(DEPLOYED_HEADERS)}
    for row_idx, rep in enumerate(reports, start=3):
        rep_date = _extract_report_date(rep)
        day_num = rep_date.day if rep_date else None
        month_num = rep_date.month if rep_date else None

        values = {
            "No": row_idx - 2,
            "Region": rep.region,
            "Dealer": rep.dealer,
            "Outlet Name": rep.outlet_name,
            "Outlet Type": rep.outlet_type,
            "Phone": rep.phone,
            "Banner Type": rep.banner_type,
            "POSM": rep.posm,
            "PROGRAM": rep.program,
            "Emergency Outlet": rep.emergency_outlet,
            "Attacking Stock": rep.attacking_stock,
            "Tour Program": rep.tour_program,
            "Key Wholesale": rep.key_wholesale,
            "Water": rep.water,
            "C-Cola": rep.c_cola,
            "Ize PET 300mL": rep.ize_pet_300ml,
            "Ize PET 1500mL": rep.ize_pet_1500ml,
            "Product Display": rep.product_display,
            "Remark Issues": rep.remark,
            "Latitude": rep.latitude,
            "Longitude": rep.longitude,
            "Com_code": rep.com_code,
            "Commune": rep.commune,
            "District": rep.district,
            "Province": rep.province,
            "Priority Status": rep.priority_status,
            "Grade": rep.grade_commune,
            "Has": rep.has_status or ("Yes" if rep.image_url else "No"),
            "Message date": rep.message_date,
            "Message ID": rep.message_id or None,
            "Sender": rep.sender,
            "Topic": rep.topic_name,
            "Raw": rep.raw_text,
            "Day": day_num,
            "Month": month_num,
            "Telegram ID": rep.telegram_id,
        }
        for header, val in values.items():
            c = ws.cell(row=row_idx, column=col_index[header], value=val)
            c.font = DATA_FONT
            c.border = GRID_BORDER
            if header in {"No", "Region", "Dealer", "Outlet Type", "Com_code", "Day", "Month", "Has"}:
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif header in {"Latitude", "Longitude"} and val is not None:
                c.number_format = "0.000000"
                c.alignment = Alignment(horizontal="right", vertical="center")
            else:
                c.alignment = Alignment(vertical="center")

        # Style Priority badge
        p_cell = ws.cell(row=row_idx, column=col_index["Priority Status"])
        p_cell.alignment = Alignment(horizontal="center", vertical="center")
        if rep.priority_status == PRIORITY_FIRST:
            p_cell.fill = FIRST_CELL_FILL
            p_cell.font = BOLD_FONT
        elif rep.priority_status == PRIORITY_SECOND:
            p_cell.fill = SECOND_CELL_FILL
            p_cell.font = BOLD_FONT
        elif rep.priority_status == PRIORITY_NORMAL:
            p_cell.fill = NORMAL_CELL_FILL
            p_cell.font = BOLD_FONT

        img_cell = ws.cell(row=row_idx, column=col_index["Image"])
        img_cell.border = GRID_BORDER
        if rep.image_url:
            img_cell.value = "Open Image"
            img_cell.hyperlink = rep.image_url
            img_cell.font = LINK_FONT
            img_cell.fill = LINK_FILL
            img_cell.alignment = Alignment(horizontal="center", vertical="center")
        else:
            img_cell.value = ""

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{last_col_letter}{end_data_row}"

    widths = {
        "No": 6,
        "Region": 9,
        "Dealer": 10,
        "Outlet Name": 24,
        "Outlet Type": 12,
        "Phone": 15,
        "Banner Type": 16,
        "POSM": 24,
        "PROGRAM": 20,
        "Emergency Outlet": 16,
        "Attacking Stock": 16,
        "Tour Program": 16,
        "Key Wholesale": 16,
        "Water": 10,
        "C-Cola": 10,
        "Ize PET 300mL": 14,
        "Ize PET 1500mL": 14,
        "Product Display": 14,
        "Remark Issues": 26,
        "Latitude": 12,
        "Longitude": 12,
        "Com_code": 11,
        "Commune": 20,
        "District": 20,
        "Province": 18,
        "Priority Status": 16,
        "Grade": 10,
        "Image": 13,
        "Has": 8,
        "Message date": 20,
        "Message ID": 12,
        "Sender": 22,
        "Topic": 14,
        "Raw": 32,
        "Day": 7,
        "Month": 8,
        "Telegram ID": 15,
    }
    for header, width in widths.items():
        ws.column_dimensions[get_column_letter(col_index[header])].width = width


def _populate_union_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    union_rows: Sequence[dict[str, object]],
) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.sheet_properties.tabColor = "00B050"

    last_col = get_column_letter(len(UNION_HEADERS))
    end_row = max(3, len(union_rows) + 2)

    ws["A1"] = "Unique Communes Visited (Union by Dealer & Commune):"
    ws["A1"].font = TITLE_FONT
    ws["H1"] = f"=SUBTOTAL(103, D3:D{end_row})"
    ws["H1"].font = Font(name="Calibri", size=12, bold=True, color="00B050")
    ws.row_dimensions[1].height = 24

    for col_idx, h_text in enumerate(UNION_HEADERS, start=1):
        cell = ws.cell(row=2, column=col_idx, value=h_text)
        cell.fill = NAVY_FILL
        cell.font = HDR_WHITE_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = GRID_BORDER
    ws.row_dimensions[2].height = 24

    for idx, item in enumerate(union_rows, start=3):
        vals = [
            idx - 2,
            item["dealer"],
            item["region"],
            item["com_code"],
            item["commune"],
            item["district"],
            item["province"],
            item["priority_status"],
            item["grade"],
            item["total_visits"],
            item["first_visit"],
            item["latest_visit"],
            item["posm_summary"],
        ]
        for col_idx, val in enumerate(vals, start=1):
            c = ws.cell(row=idx, column=col_idx, value=val)
            c.font = DATA_FONT
            c.border = GRID_BORDER
            if col_idx in (1, 2, 3, 4, 8, 9, 10, 11, 12):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(vertical="center")

        p_cell = ws.cell(row=idx, column=8)
        if item["priority_status"] == PRIORITY_FIRST:
            p_cell.fill = FIRST_CELL_FILL
            p_cell.font = BOLD_FONT
        elif item["priority_status"] == PRIORITY_SECOND:
            p_cell.fill = SECOND_CELL_FILL
            p_cell.font = BOLD_FONT
        elif item["priority_status"] == PRIORITY_NORMAL:
            p_cell.fill = NORMAL_CELL_FILL
            p_cell.font = BOLD_FONT

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{last_col}{end_row}"

    col_widths = [6, 10, 9, 11, 22, 20, 18, 16, 10, 12, 13, 13, 34]
    for col_idx, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def _populate_summary_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    union_count: int,
    report_count: int,
    *,
    report_date_from: str = "",
    report_date_to: str = "",
    dealers_by_region: dict[str, list[str]] | None = None,
    sender_names_by_dealer: dict[str, set[str]] | None = None,
) -> dict[str, int]:
    """Build ``Critical Location (R1-R8)`` grouped by Region + 65 Dealers."""
    ws.views.sheetView[0].showGridLines = True
    ws.sheet_properties.tabColor = "0070C0"

    union_end = max(3, union_count + 2)
    dep_end = max(3, report_count + 2)
    lat_col = get_column_letter(DEPLOYED_HEADERS.index("Latitude") + 1)
    dlr_col = get_column_letter(DEPLOYED_HEADERS.index("Dealer") + 1)
    sender_col = get_column_letter(DEPLOYED_HEADERS.index("Sender") + 1)
    sender_names_by_dealer = sender_names_by_dealer or {}

    ws["A1"] = "CHIP MONG FOODS AND BEVERAGES CO., LTD"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "CMFB POSM Support Critical Location — Commune Visit Priority Summary (Union by Commune)"
    ws["A2"].font = SUBTITLE_FONT
    period_label = (
        f"DATE: From {report_date_from} ==> {report_date_to}"
        if report_date_from and report_date_to
        else "DATE: All Scraped Critical Location Reports"
    )
    ws["A3"] = period_label
    ws["A3"].font = BOLD_FONT

    ws.row_dimensions[1].height = 24
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 18

    headers = [
        ("Region", NAVY_FILL, HDR_WHITE_FONT),
        ("Dealer", NAVY_FILL, HDR_WHITE_FONT),
        ("Total Commune Visit", YELLOW_ACCENT, HDR_DARK_FONT),
        ("First Priority", FIRST_HDR_FILL, HDR_WHITE_FONT),
        ("Second Priority", SECOND_HDR_FILL, HDR_WHITE_FONT),
        ("Normal", NORMAL_HDR_FILL, HDR_WHITE_FONT),
        ("Total Reports", BLUE_HDR_FILL, HDR_WHITE_FONT),
        ("Total Sender", BLUE_HDR_FILL, HDR_WHITE_FONT),
        ("With GPS", GREEN_HDR_FILL, HDR_WHITE_FONT),
        ("No GPS", GRAY_HDR_FILL, HDR_WHITE_FONT),
        ("% First Priority", NAVY_FILL, HDR_WHITE_FONT),
    ]
    for col_idx, (title, fill, font) in enumerate(headers, start=1):
        c = ws.cell(row=4, column=col_idx, value=title)
        c.fill = fill
        c.font = font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = GRID_BORDER
    ws.row_dimensions[4].height = 28

    cur_row = 5
    subtotal_rows: list[int] = []
    region_subtotal_row_map: dict[str, int] = {}

    dealer_groups = EXPECTED_DEALERS if dealers_by_region is None else dealers_by_region
    for region in sorted(dealer_groups):
        dealers = dealer_groups[region]
        start_row = cur_row
        for idx, dealer in enumerate(dealers):
            ws.cell(row=cur_row, column=1, value=region).alignment = Alignment(
                horizontal="center", vertical="center"
            )
            ws.cell(row=cur_row, column=2, value=dealer).alignment = Alignment(
                horizontal="center", vertical="center"
            )

            # Union commune formulas against Unique_Communes (sheet row 3..union_end)
            ws.cell(
                row=cur_row, column=3, value=f"=SUM(D{cur_row}:F{cur_row})"
            )
            ws.cell(
                row=cur_row,
                column=4,
                value=(
                    f'=COUNTIFS({UNION_SHEET_NAME}!$B$3:$B${union_end}, B{cur_row}, '
                    f'{UNION_SHEET_NAME}!$H$3:$H${union_end}, "{PRIORITY_FIRST}")'
                ),
            )
            ws.cell(
                row=cur_row,
                column=5,
                value=(
                    f'=COUNTIFS({UNION_SHEET_NAME}!$B$3:$B${union_end}, B{cur_row}, '
                    f'{UNION_SHEET_NAME}!$H$3:$H${union_end}, "{PRIORITY_SECOND}")'
                ),
            )
            ws.cell(
                row=cur_row,
                column=6,
                value=(
                    f'=COUNTIFS({UNION_SHEET_NAME}!$B$3:$B${union_end}, B{cur_row}, '
                    f'{UNION_SHEET_NAME}!$H$3:$H${union_end}, "{PRIORITY_NORMAL}")'
                ),
            )
            ws.cell(
                row=cur_row,
                column=7,
                value=f"=COUNTIF({DEPLOYED_SHEET_NAME}!${dlr_col}$3:${dlr_col}${dep_end}, B{cur_row})",
            )
            ws.cell(
                row=cur_row,
                column=8,
                value=len(sender_names_by_dealer.get(dealer, set())),
            )
            ws.cell(
                row=cur_row,
                column=9,
                value=(
                    f'=COUNTIFS({DEPLOYED_SHEET_NAME}!${dlr_col}$3:${dlr_col}${dep_end}, B{cur_row}, '
                    f'{DEPLOYED_SHEET_NAME}!${lat_col}$3:${lat_col}${dep_end}, "<>")'
                ),
            )
            ws.cell(row=cur_row, column=10, value=f"=G{cur_row}-I{cur_row}")
            ws.cell(
                row=cur_row,
                column=11,
                value=f"=IF(C{cur_row}=0, 0, D{cur_row}/C{cur_row})",
            )

            for c_idx in range(1, 12):
                cell = ws.cell(row=cur_row, column=c_idx)
                cell.border = GRID_BORDER
                cell.font = BOLD_FONT if c_idx in (1, 2, 3) else DATA_FONT
                if idx % 2 == 1 and c_idx != 3:
                    cell.fill = ZEBRA_FILL
                if c_idx == 3:
                    cell.fill = SOFT_YELLOW_FILL
                if c_idx in range(3, 11):
                    cell.number_format = "#,##0;(#,##0);\"-\""
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c_idx == 11:
                    cell.number_format = "0.0%"
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[cur_row].height = 19
            cur_row += 1

        end_dealer_row = cur_row - 1
        if end_dealer_row > start_row:
            ws.merge_cells(
                start_row=start_row, start_column=1, end_row=end_dealer_row, end_column=1
            )

        # Region Subtotal Row
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=2)
        ws.cell(row=cur_row, column=1, value=f"TOTAL {region}")
        for c_idx in range(3, 8):
            col_ltr = get_column_letter(c_idx)
            ws.cell(
                row=cur_row,
                column=c_idx,
                value=f"=SUM({col_ltr}{start_row}:{col_ltr}{end_dealer_row})",
            )
            ws.cell(row=cur_row, column=c_idx).number_format = "#,##0;(#,##0);\"-\""
        ws.cell(row=cur_row, column=8, value=len(set().union(*(sender_names_by_dealer.get(d, set()) for d in dealers))))
        for c_idx in (9, 10):
            col_ltr = get_column_letter(c_idx)
            ws.cell(row=cur_row, column=c_idx, value=f"=SUM({col_ltr}{start_row}:{col_ltr}{end_dealer_row})")
            ws.cell(row=cur_row, column=c_idx).number_format = "#,##0;(#,##0);\"-\""
        ws.cell(
            row=cur_row,
            column=11,
            value=f"=IF(C{cur_row}=0, 0, D{cur_row}/C{cur_row})",
        )
        ws.cell(row=cur_row, column=11).number_format = "0.0%"

        for c_idx in range(1, 12):
            c = ws.cell(row=cur_row, column=c_idx)
            c.fill = SUBTOTAL_FILL
            c.font = WHITE_BOLD_FONT
            c.border = SUBTOTAL_BORDER
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[cur_row].height = 21
        subtotal_rows.append(cur_row)
        region_subtotal_row_map[region] = cur_row
        cur_row += 1

    # Grand Total Row
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=2)
    ws.cell(row=cur_row, column=1, value="GRAND TOTAL")
    for c_idx in range(3, 8):
        col_ltr = get_column_letter(c_idx)
        refs = ",".join(f"{col_ltr}{r}" for r in subtotal_rows)
        ws.cell(row=cur_row, column=c_idx, value=f"=SUM({refs})")
        ws.cell(row=cur_row, column=c_idx).number_format = "#,##0;(#,##0);\"-\""
    ws.cell(row=cur_row, column=8, value=len(set().union(*(sender_names_by_dealer.get(d, set()) for ds in dealer_groups.values() for d in ds))))
    for c_idx in (9, 10):
        col_ltr = get_column_letter(c_idx)
        refs = ",".join(f"{col_ltr}{r}" for r in subtotal_rows)
        ws.cell(row=cur_row, column=c_idx, value=f"=SUM({refs})")
        ws.cell(row=cur_row, column=c_idx).number_format = "#,##0;(#,##0);\"-\""
    ws.cell(
        row=cur_row,
        column=11,
        value=f"=IF(C{cur_row}=0, 0, D{cur_row}/C{cur_row})",
    )
    ws.cell(row=cur_row, column=11).number_format = "0.0%"

    for c_idx in range(1, 12):
        c = ws.cell(row=cur_row, column=c_idx)
        c.fill = GRAND_FILL
        c.font = WHITE_BOLD_FONT
        c.border = SUBTOTAL_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[cur_row].height = 24

    ws.freeze_panes = "C5"
    col_widths = [10, 12, 20, 16, 16, 14, 15, 15, 13, 13, 16]
    for col_idx, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = w

    return region_subtotal_row_map


def _populate_region_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    region_subtotal_row_map: dict[str, int],
) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.sheet_properties.tabColor = "FFC000"

    ws["A1"] = "CMFB POSM Support Critical Location — Regional Summary (R1–R8)"
    ws["A1"].font = TITLE_FONT
    ws.row_dimensions[1].height = 24

    headers = [
        ("Region", NAVY_FILL, HDR_WHITE_FONT),
        ("Total Commune Visit", YELLOW_ACCENT, HDR_DARK_FONT),
        ("First Priority", FIRST_HDR_FILL, HDR_WHITE_FONT),
        ("Second Priority", SECOND_HDR_FILL, HDR_WHITE_FONT),
        ("Normal", NORMAL_HDR_FILL, HDR_WHITE_FONT),
        ("Total Reports", BLUE_HDR_FILL, HDR_WHITE_FONT),
        ("With GPS", GREEN_HDR_FILL, HDR_WHITE_FONT),
        ("No GPS", GRAY_HDR_FILL, HDR_WHITE_FONT),
        ("% First Priority", NAVY_FILL, HDR_WHITE_FONT),
        ("% Second Priority", NAVY_FILL, HDR_WHITE_FONT),
        ("% Normal", NAVY_FILL, HDR_WHITE_FONT),
    ]
    for col_idx, (title, fill, font) in enumerate(headers, start=1):
        c = ws.cell(row=3, column=col_idx, value=title)
        c.fill = fill
        c.font = font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = GRID_BORDER
    ws.row_dimensions[3].height = 28

    src = f"'{SUMMARY_SHEET_NAME}'"
    cur_row = 4
    for region in sorted(region_subtotal_row_map.keys()):
        s_row = region_subtotal_row_map[region]
        ws.cell(row=cur_row, column=1, value=region).font = BOLD_FONT
        ws.cell(row=cur_row, column=2, value=f"={src}!C{s_row}")
        ws.cell(row=cur_row, column=3, value=f"={src}!D{s_row}")
        ws.cell(row=cur_row, column=4, value=f"={src}!E{s_row}")
        ws.cell(row=cur_row, column=5, value=f"={src}!F{s_row}")
        ws.cell(row=cur_row, column=6, value=f"={src}!G{s_row}")
        ws.cell(row=cur_row, column=7, value=f"={src}!I{s_row}")
        ws.cell(row=cur_row, column=8, value=f"={src}!J{s_row}")
        ws.cell(row=cur_row, column=9, value=f"=IF(B{cur_row}=0, 0, C{cur_row}/B{cur_row})")
        ws.cell(row=cur_row, column=10, value=f"=IF(B{cur_row}=0, 0, D{cur_row}/B{cur_row})")
        ws.cell(row=cur_row, column=11, value=f"=IF(B{cur_row}=0, 0, E{cur_row}/B{cur_row})")

        for c_idx in range(1, 12):
            c = ws.cell(row=cur_row, column=c_idx)
            c.border = GRID_BORDER
            c.alignment = Alignment(horizontal="center", vertical="center")
            if c_idx == 2:
                c.fill = SOFT_YELLOW_FILL
                c.font = BOLD_FONT
            elif c_idx > 2:
                c.font = DATA_FONT
            if 2 <= c_idx <= 8:
                c.number_format = "#,##0;(#,##0);\"-\""
            elif c_idx >= 9:
                c.number_format = "0.0%"
        ws.row_dimensions[cur_row].height = 20
        cur_row += 1

    # Grand total row
    end_r = cur_row - 1
    ws.cell(row=cur_row, column=1, value="GRAND TOTAL")
    for c_idx in range(2, 9):
        col_ltr = get_column_letter(c_idx)
        ws.cell(row=cur_row, column=c_idx, value=f"=SUM({col_ltr}4:{col_ltr}{end_r})")
        ws.cell(row=cur_row, column=c_idx).number_format = "#,##0;(#,##0);\"-\""
    ws.cell(row=cur_row, column=9, value=f"=IF(B{cur_row}=0, 0, C{cur_row}/B{cur_row})")
    ws.cell(row=cur_row, column=10, value=f"=IF(B{cur_row}=0, 0, D{cur_row}/B{cur_row})")
    ws.cell(row=cur_row, column=11, value=f"=IF(B{cur_row}=0, 0, E{cur_row}/B{cur_row})")
    for c_idx in (9, 10, 11):
        ws.cell(row=cur_row, column=c_idx).number_format = "0.0%"

    for c_idx in range(1, 12):
        c = ws.cell(row=cur_row, column=c_idx)
        c.fill = GRAND_FILL
        c.font = WHITE_BOLD_FONT
        c.border = SUBTOTAL_BORDER
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[cur_row].height = 23

    col_widths = [12, 20, 16, 16, 14, 15, 13, 13, 16, 17, 14]
    for col_idx, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def export_critical_location_workbook(
    reports: Sequence[CriticalLocationReport],
    output_path: Path,
    *,
    merge_existing: bool = True,
    priority_lookup: CommunePriorityLookup | None = None,
) -> Path:
    """Export Critical Location reports into a styled formula-driven Excel workbook."""
    output = Path(output_path)
    lookup = priority_lookup or default_commune_priority()

    combined = list(reports)
    if merge_existing and output.exists():
        existing = load_critical_location_reports_from_workbook(
            output, priority_lookup=lookup
        )
        combined = existing + combined

    resolved = [_resolve_report_geography(rep, lookup) for rep in combined]
    final_reports = deduplicate_critical_location_reports(resolved)
    union_rows = build_union_commune_rows(final_reports)

    all_dates = sorted(
        d.strftime("%d-%b-%Y")
        for d in (_extract_report_date(r) for r in final_reports)
        if d is not None
    )
    raw_dates = sorted(
        d for d in (_extract_report_date(r) for r in final_reports) if d is not None
    )
    date_from = raw_dates[0].strftime("%d/%m/%Y") if raw_dates else ""
    date_to = raw_dates[-1].strftime("%d/%m/%Y") if raw_dates else ""

    wb = openpyxl.Workbook()
    ws_summary = wb.active
    ws_summary.title = SUMMARY_SHEET_NAME
    ws_region = wb.create_sheet(title=REGION_SHEET_NAME)
    ws_union = wb.create_sheet(title=UNION_SHEET_NAME)
    ws_deployed = wb.create_sheet(title=DEPLOYED_SHEET_NAME)

    sender_names_by_dealer: dict[str, set[str]] = defaultdict(set)
    for report in final_reports:
        if report.dealer and report.sender.strip():
            sender_names_by_dealer[report.dealer].add(report.sender.strip().casefold())

    region_map = _populate_summary_sheet(
        ws_summary,
        len(union_rows),
        len(final_reports),
        report_date_from=date_from,
        report_date_to=date_to,
        sender_names_by_dealer=sender_names_by_dealer,
    )
    _populate_region_sheet(ws_region, region_map)
    _populate_union_sheet(ws_union, union_rows)
    _populate_deployed_sheet(ws_deployed, final_reports)

    return _save_with_excel_lock_fallback(wb, output)
