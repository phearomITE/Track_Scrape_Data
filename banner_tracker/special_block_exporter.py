"""Styled 3-sheet Excel exporter for CMFB x Special Block from Field (បៀរក្រហម).

Sheets:
  1. Special Block Summary (R1-R8)  — 65-dealer R1–R8 matrix with live formulas:
     Total Outlets, Vol GB Original, Mov GB Original, Vol CB Premium,
     Mov CB Premium, With GPS, By Day (1..31), By Week (W1..W5), Region
     subtotals, and Grand Total.
  2. Performance by District        — Province/District breakdown from Location_All.xlsx.
  3. Deployed_Telegram              — Full row-level audit with SUBTOTAL bar,
     clickable Telegram image links, GPS/Geo resolution, and Telegram ID after Month.
"""
from __future__ import annotations

import os
import re
import shutil
from datetime import datetime
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .excel_links import set_clickable_link
from .groups import EXPECTED_DEALERS
from .special_block_parser import (
    SpecialBlockReport,
    deduplicate_special_block_reports,
    infer_region_dealer,
)

_THIN_SIDE = Side(style="thin", color="D9D9D9")
_MED_NAVY = Side(style="medium", color="1F4E78")
_CELL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_HEADER_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_MED_NAVY, bottom=_MED_NAVY)

_FILL_NAVY = PatternFill("solid", fgColor="1F4E78")
_FILL_BLUE = PatternFill("solid", fgColor="2F75B5")
_FILL_RED = PatternFill("solid", fgColor="C00000")
_FILL_GREEN = PatternFill("solid", fgColor="00B050")
_FILL_SUBTOTAL = PatternFill("solid", fgColor="0070C0")
_FILL_GRAND = PatternFill("solid", fgColor="1F4E78")
_FILL_YELLOW = PatternFill("solid", fgColor="FFFF00")
_FILL_ZEBRA = PatternFill("solid", fgColor="F2F6FA")
_FILL_GEO = PatternFill("solid", fgColor="FCE4D6")
_FILL_DAY = PatternFill("solid", fgColor="FFC000")
_FILL_METRIC = PatternFill("solid", fgColor="FFF2CC")

_FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="1F4E78")
_FONT_SUBTITLE = Font(name="Calibri", size=12, bold=True, color="C00000")
_FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_FONT_HDR_DARK = Font(name="Calibri", size=10, bold=True, color="000000")
_FONT_BODY = Font(name="Calibri", size=10, color="000000")
_FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
_FONT_WHITE_BOLD = Font(name="Calibri", size=10, bold=True, color="FFFFFF")

_HYPERLINK_RE = re.compile(r'=HYPERLINK\("([^"]+)"\s*,\s*"([^"]*)"\)', re.IGNORECASE)

DEPLOYED_HEADERS = [
    "No",
    "Region",
    "Dealer",
    "DMS Code",
    "Outlet Name",
    "Phone",
    "Volume GB Original / Month",
    "Movement GB Original",
    "Volume CB Premium / Month",
    "Movement CB Premium",
    "Remark",
    "Latitude",
    "Longitude",
    "Image",
    "Geo Province",
    "Geo District",
    "Has",
    "Message date",
    "Message ID",
    "Sender",
    "Topic",
    "Day",
    "Month",
    "Telegram ID",
]


def _save_with_excel_lock_fallback(wb: Workbook, output: Path) -> Path:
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
        print(f"WARNING: Target workbook is locked by Excel: {output.name}. Saved to fallback: {fallback.name}")
        return fallback


def _extract_url(val: object) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    m = _HYPERLINK_RE.match(s)
    if m:
        return m.group(1).replace('""', '"')
    if s.startswith("http://") or s.startswith("https://"):
        return s
    return ""


def _parse_float(val: object) -> float | None:
    if val is None or val == "":
        return None
    try:
        return float(val)
    except (TypeError, ValueError):
        return None


def _parse_int(val: object, default: int = 0) -> int:
    if val is None or val == "":
        return default
    try:
        return int(float(val))
    except (TypeError, ValueError):
        return default


def _clean_id(val: object) -> str:
    if val is None or isinstance(val, bool):
        return ""
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        return str(int(round(val))) if val.is_integer() else str(val)
    s = str(val).strip()
    if s.endswith(".0") and s[:-2].lstrip("-").isdigit():
        return s[:-2]
    return s


def _parse_dt(val: object) -> datetime | None:
    if isinstance(val, datetime):
        return val
    s = str(val or "").strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            pass
    return None


def load_special_block_reports_from_workbook(path: str | Path) -> list[SpecialBlockReport]:
    """Read previously exported Deployed_Telegram rows back into SpecialBlockReport objects."""
    p = Path(path)
    if not p.is_file():
        return []
    wb = load_workbook(p, read_only=True, data_only=False)
    try:
        if "Deployed_Telegram" not in wb.sheetnames:
            return []
        ws = wb["Deployed_Telegram"]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    if len(rows) < 2:
        return []
    hdr_idx = 0
    for idx in range(min(3, len(rows))):
        vals = [str(v or "").strip() for v in rows[idx]]
        if "Dealer" in vals and "Outlet Name" in vals:
            hdr_idx = idx
            break
    headers = {str(v or "").strip(): i for i, v in enumerate(rows[hdr_idx])}
    reports: list[SpecialBlockReport] = []
    for row in rows[hdr_idx + 1 :]:
        if not any(v is not None and str(v).strip() for v in row):
            continue

        def g(name: str) -> object:
            i = headers.get(name)
            return row[i] if i is not None and i < len(row) else None

        topic_name = str(g("Topic") or "").strip()
        sender = str(g("Sender") or "").strip()
        region, dealer = infer_region_dealer(
            region_text=str(g("Region") or "").strip().upper(),
            dealer_text=str(g("Dealer") or "").strip().upper(),
            topic_name=topic_name,
            sender=sender,
        )
        img = _extract_url(g("Image"))
        has_status = str(g("Has") or "").strip() or "No GPS & Photo"
        reports.append(
            SpecialBlockReport(
                region=region,
                dealer=dealer,
                dms_code=_clean_id(g("DMS Code")),
                outlet_name=str(g("Outlet Name") or "").strip(),
                phone=str(g("Phone") or "").strip(),
                volume_gb_original=_parse_int(g("Volume GB Original / Month"), 0),
                movement_gb_original=_parse_int(g("Movement GB Original"), 0),
                volume_cb_premium=_parse_int(g("Volume CB Premium / Month"), 0),
                movement_cb_premium=_parse_int(g("Movement CB Premium"), 0),
                remark=str(g("Remark") or "").strip(),
                latitude=_parse_float(g("Latitude")),
                longitude=_parse_float(g("Longitude")),
                image_url=img,
                geo_province=str(g("Geo Province") or "").strip(),
                geo_district=str(g("Geo District") or "").strip(),
                has_status=has_status,
                message_date=_parse_dt(g("Message date")),
                message_id=str(g("Message ID") or "").strip(),
                sender=sender,
                telegram_id=_clean_id(g("Telegram ID")),
                topic_name=topic_name,
                photo_count=1 if img or has_status in {"Yes", "No GPS"} else 0,
                raw_text=str(g("Raw") or "").strip(),
            )
        )
    return reports


def _load_reference_districts(project_root: Path | None = None) -> list[tuple[str, str]]:
    root = project_root or Path(__file__).resolve().parents[1]
    ref_path = root / "reference" / "Location_All.xlsx"
    if not ref_path.is_file():
        return []
    wb = load_workbook(ref_path, read_only=True, data_only=True)
    seen: set[tuple[str, str]] = set()
    districts: list[tuple[str, str]] = []
    try:
        for ws in wb:
            rows = ws.iter_rows(values_only=True)
            headers = {str(v or "").strip().casefold(): i for i, v in enumerate(next(rows, ()))}
            if not {"pro_name", "dis_name"} <= headers.keys():
                continue
            pi, di = headers["pro_name"], headers["dis_name"]
            for row in rows:
                prov = str(row[pi] or "").strip() if pi < len(row) else ""
                dist = str(row[di] or "").strip() if di < len(row) else ""
                if prov and dist and (prov, dist) not in seen:
                    seen.add((prov, dist))
                    districts.append((prov, dist))
            break
    finally:
        wb.close()
    districts.sort(key=lambda x: (x[0].casefold(), x[1].casefold()))
    return districts


def _write_summary_sheet(
    wb: Workbook,
    reports: list[SpecialBlockReport],
    report_period_label: str,
) -> None:
    ws = wb.active
    ws.title = "Special Block Summary (R1-R8)"
    ws.views.sheetView[0].showGridLines = True

    ws["B2"] = "CHIP MONG FOODS AND BEVERAGES CO., LTD"
    ws["B2"].font = _FONT_TITLE
    ws["B3"] = "CMFB x Special Block from Field Tracking (បៀរក្រហម)"
    ws["B3"].font = _FONT_SUBTITLE
    ws["B4"] = f"DATE: {report_period_label}"
    ws["B4"].font = _FONT_BOLD

    # Banner headers row 4: cols 10..40 = By Day (J..AN), cols 41..45 = By Week (AO..AS)
    ws["J4"] = "By Day (Outlets Reported)"
    ws.merge_cells("J4:AN4")
    ws["J4"].fill = _FILL_RED
    ws["J4"].font = _FONT_HDR
    ws["J4"].alignment = Alignment(horizontal="center", vertical="center")

    ws["AO4"] = "By Week"
    ws.merge_cells("AO4:AS4")
    ws["AO4"].fill = _FILL_GREEN
    ws["AO4"].font = _FONT_HDR
    ws["AO4"].alignment = Alignment(horizontal="center", vertical="center")

    headers = [
        (2, "Region", _FILL_NAVY),
        (3, "Dealer", _FILL_NAVY),
        (4, "Outlets MTD", _FILL_RED),
        (5, "Vol GB Original\n(Ctns/M)", _FILL_NAVY),
        (6, "Mov GB\nOriginal", _FILL_NAVY),
        (7, "Vol CB Premium\n(Ctns/M)", _FILL_NAVY),
        (8, "Mov CB\nPremium", _FILL_NAVY),
        (9, "With GPS", _FILL_NAVY),
    ]
    for d in range(1, 32):
        headers.append((9 + d, str(d), _FILL_BLUE))
    for w in range(1, 6):
        headers.append((40 + w, f"W{w}", _FILL_BLUE))
    headers.append((46, "Remark", _FILL_NAVY))

    ws.row_dimensions[5].height = 28
    for col, title, fill in headers:
        cell = ws.cell(row=5, column=col, value=title)
        cell.fill = fill
        cell.font = _FONT_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _HEADER_BORDER

    dealer_day_counts: dict[tuple[str, int], int] = {}
    dealer_vgb: dict[str, int] = {}
    dealer_mgb: dict[str, int] = {}
    dealer_vcb: dict[str, int] = {}
    dealer_mcb: dict[str, int] = {}
    dealer_gps: dict[str, int] = {}
    for r in reports:
        d_code = r.dealer.upper()
        if not d_code:
            continue
        dealer_vgb[d_code] = dealer_vgb.get(d_code, 0) + r.volume_gb_original
        dealer_mgb[d_code] = dealer_mgb.get(d_code, 0) + r.movement_gb_original
        dealer_vcb[d_code] = dealer_vcb.get(d_code, 0) + r.volume_cb_premium
        dealer_mcb[d_code] = dealer_mcb.get(d_code, 0) + r.movement_cb_premium
        if r.latitude is not None and r.longitude is not None:
            dealer_gps[d_code] = dealer_gps.get(d_code, 0) + 1
        if r.message_date is not None:
            key = (d_code, r.message_date.day)
            dealer_day_counts[key] = dealer_day_counts.get(key, 0) + 1

    extra_dealers_by_reg: dict[str, list[str]] = {}
    known_set = {d for ds in EXPECTED_DEALERS.values() for d in ds}
    for r in reports:
        d_code = r.dealer.upper()
        reg = r.region.upper() or "OTHER"
        if d_code and d_code not in known_set:
            extra_dealers_by_reg.setdefault(reg, [])
            if d_code not in extra_dealers_by_reg[reg]:
                extra_dealers_by_reg[reg].append(d_code)

    row_idx = 6
    subtotal_rows: list[int] = []
    regions_order = list(EXPECTED_DEALERS.keys()) + [
        reg for reg in sorted(extra_dealers_by_reg) if reg not in EXPECTED_DEALERS
    ]

    for reg in regions_order:
        dealers = list(EXPECTED_DEALERS.get(reg, [])) + sorted(extra_dealers_by_reg.get(reg, []))
        if not dealers:
            continue
        start_row = row_idx
        for dealer in dealers:
            ws.cell(row=row_idx, column=2, value=reg).alignment = Alignment(horizontal="center", vertical="center")
            ws.cell(row=row_idx, column=3, value=dealer).alignment = Alignment(horizontal="center", vertical="center")

            c_mtd = ws.cell(row=row_idx, column=4, value=f"=SUM(J{row_idx}:AN{row_idx})")
            c_mtd.alignment = Alignment(horizontal="center", vertical="center")
            c_mtd.number_format = "#,##0"

            for col_i, val in (
                (5, dealer_vgb.get(dealer, 0)),
                (6, dealer_mgb.get(dealer, 0)),
                (7, dealer_vcb.get(dealer, 0)),
                (8, dealer_mcb.get(dealer, 0)),
                (9, dealer_gps.get(dealer, 0)),
            ):
                c = ws.cell(row=row_idx, column=col_i, value=val)
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.number_format = "#,##0"

            for d in range(1, 32):
                cnt = dealer_day_counts.get((dealer, d), 0)
                c_day = ws.cell(row=row_idx, column=9 + d, value=cnt if cnt > 0 else 0)
                c_day.alignment = Alignment(horizontal="center", vertical="center")
                c_day.number_format = '#,##0;-#,##0;"-"'

            week_ranges = [("J", "P"), ("Q", "W"), ("X", "AD"), ("AE", "AK"), ("AL", "AN")]
            for w_idx, (c_start, c_end) in enumerate(week_ranges):
                c_wk = ws.cell(
                    row=row_idx,
                    column=41 + w_idx,
                    value=f"=SUM({c_start}{row_idx}:{c_end}{row_idx})",
                )
                c_wk.alignment = Alignment(horizontal="center", vertical="center")
                c_wk.number_format = '#,##0;-#,##0;"-"'

            for col in range(2, 47):
                cell = ws.cell(row=row_idx, column=col)
                cell.font = _FONT_BODY
                cell.border = _CELL_BORDER
            if sum(dealer_day_counts.get((dealer, d), 0) for d in range(1, 32)) == 0:
                ws.cell(row=row_idx, column=4).fill = _FILL_YELLOW
            row_idx += 1

        end_row = row_idx - 1
        if end_row > start_row:
            ws.merge_cells(start_row=start_row, start_column=2, end_row=end_row, end_column=2)

        subtotal_rows.append(row_idx)
        ws.cell(row=row_idx, column=2, value=f"TOTAL {reg}")
        ws.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx, end_column=3)
        for col in range(4, 46):
            col_let = get_column_letter(col)
            c_sub = ws.cell(row=row_idx, column=col, value=f"=SUM({col_let}{start_row}:{col_let}{end_row})")
            c_sub.number_format = '#,##0;-#,##0;"-"' if col >= 10 else "#,##0"
            c_sub.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(2, 47):
            c = ws.cell(row=row_idx, column=col)
            c.fill = _FILL_SUBTOTAL
            c.font = _FONT_WHITE_BOLD
            c.border = _CELL_BORDER
            if col <= 3:
                c.alignment = Alignment(horizontal="center", vertical="center")
        row_idx += 1

    ws.cell(row=row_idx, column=2, value="GRAND TOTAL")
    ws.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx, end_column=3)
    for col in range(4, 46):
        col_let = get_column_letter(col)
        formula = f"=SUM({','.join(f'{col_let}{r}' for r in subtotal_rows)})" if subtotal_rows else "0"
        c_gt = ws.cell(row=row_idx, column=col, value=formula)
        c_gt.number_format = "#,##0"
        c_gt.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(2, 47):
        c = ws.cell(row=row_idx, column=col)
        c.fill = _FILL_GRAND
        c.font = _FONT_WHITE_BOLD
        c.border = _CELL_BORDER
        if col <= 3:
            c.alignment = Alignment(horizontal="center", vertical="center")

    widths = {1: 3, 2: 10, 3: 11, 4: 13, 5: 15, 6: 11, 7: 15, 8: 11, 9: 10, 46: 18}
    for col in range(10, 46):
        widths[col] = 5.5
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "J6"


def _write_district_sheet(
    wb: Workbook,
    reports: list[SpecialBlockReport],
    project_root: Path | None = None,
) -> None:
    ws = wb.create_sheet("Performance by District")
    ws.views.sheetView[0].showGridLines = True

    ws["A1"] = "CMFB x Special Block from Field — Performance by District"
    ws["A1"].font = _FONT_TITLE

    headers = [
        "No",
        "Province",
        "District",
        "Total Outlets",
        "Vol GB Original",
        "Mov GB Original",
        "Vol CB Premium",
        "Mov CB Premium",
        "With GPS",
    ]
    for col, title in enumerate(headers, start=1):
        c = ws.cell(row=3, column=col, value=title)
        c.fill = _FILL_NAVY
        c.font = _FONT_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _HEADER_BORDER

    ref_districts = _load_reference_districts(project_root)
    counts: dict[tuple[str, str], list[int]] = {}
    for r in reports:
        prov = r.geo_province.strip()
        dist = r.geo_district.strip()
        if not prov and not dist:
            continue
        b = counts.setdefault((prov.casefold(), dist.casefold()), [0, 0, 0, 0, 0, 0])
        b[0] += 1
        b[1] += r.volume_gb_original
        b[2] += r.movement_gb_original
        b[3] += r.volume_cb_premium
        b[4] += r.movement_cb_premium
        if r.latitude is not None and r.longitude is not None:
            b[5] += 1

    all_keys = list(ref_districts)
    ref_set = {(p.casefold(), d.casefold()) for p, d in ref_districts}
    for r in reports:
        p, d = r.geo_province.strip(), r.geo_district.strip()
        if (p or d) and (p.casefold(), d.casefold()) not in ref_set:
            ref_set.add((p.casefold(), d.casefold()))
            all_keys.append((p, d))

    r_idx = 4
    for idx, (prov, dist) in enumerate(all_keys, start=1):
        vals = counts.get((prov.casefold(), dist.casefold()), [0, 0, 0, 0, 0, 0])
        row_vals = [idx, prov, dist, *vals]
        for col, v in enumerate(row_vals, start=1):
            c = ws.cell(row=r_idx, column=col, value=v)
            c.font = _FONT_BODY
            c.border = _CELL_BORDER
            if col == 1 or col >= 4:
                c.alignment = Alignment(horizontal="center", vertical="center")
            if col >= 4:
                c.number_format = "#,##0"
            if idx % 2 == 0:
                c.fill = _FILL_ZEBRA
        r_idx += 1

    ws.cell(row=r_idx, column=1, value="TOTAL")
    ws.merge_cells(start_row=r_idx, start_column=1, end_row=r_idx, end_column=3)
    for col in range(4, 10):
        col_let = get_column_letter(col)
        c = ws.cell(row=r_idx, column=col, value=f"=SUM({col_let}4:{col_let}{r_idx - 1})")
        c.number_format = "#,##0"
        c.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(1, 10):
        c = ws.cell(row=r_idx, column=col)
        c.fill = _FILL_GRAND
        c.font = _FONT_WHITE_BOLD
        c.border = _CELL_BORDER

    for col, w in {1: 7, 2: 24, 3: 26, 4: 14, 5: 16, 6: 16, 7: 16, 8: 16, 9: 12}.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.freeze_panes = "A4"


def _write_deployed_sheet(wb: Workbook, reports: list[SpecialBlockReport]) -> None:
    ws = wb.create_sheet("Deployed_Telegram")
    ws.sheet_properties.tabColor = "C00000"
    ws.views.sheetView[0].showGridLines = True

    last_row = max(3, 2 + len(reports))
    ws.cell(row=1, column=1, value="Total").font = _FONT_HDR_DARK
    ws.cell(row=1, column=5, value=f"=SUBTOTAL(103, E3:E{last_row})").font = _FONT_BOLD
    for col_i, col_let in ((7, "G"), (8, "H"), (9, "I"), (10, "J")):
        c = ws.cell(row=1, column=col_i, value=f"=SUBTOTAL(9, {col_let}3:{col_let}{last_row})")
        c.font = _FONT_BOLD
        c.number_format = "#,##0"

    ws.row_dimensions[2].height = 28
    for col, title in enumerate(DEPLOYED_HEADERS, start=1):
        c = ws.cell(row=2, column=col, value=title)
        if col in {7, 8, 9, 10}:
            c.fill = _FILL_RED
            c.font = _FONT_HDR
        elif col in {12, 13, 14, 18}:
            c.fill = _FILL_GREEN
            c.font = _FONT_HDR
        elif col in {22, 23}:
            c.fill = _FILL_DAY
            c.font = _FONT_HDR_DARK
        else:
            c.fill = _FILL_BLUE
            c.font = _FONT_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _HEADER_BORDER

    sorted_reports = sorted(
        reports,
        key=lambda r: (r.message_date or datetime.min, r.region, r.dealer, r.message_id),
    )

    for idx, r in enumerate(sorted_reports, start=1):
        row_num = 2 + idx
        day_val = r.message_date.day if r.message_date else ""
        month_val = r.message_date.strftime("%b") if r.message_date else ""
        msg_dt_str = r.message_date.strftime("%Y-%m-%d %H:%M:%S") if r.message_date else ""

        values = [
            idx,
            r.region,
            r.dealer,
            r.dms_code,
            r.outlet_name,
            r.phone,
            r.volume_gb_original,
            r.movement_gb_original,
            r.volume_cb_premium,
            r.movement_cb_premium,
            r.remark,
            r.latitude,
            r.longitude,
            "",
            r.geo_province,
            r.geo_district,
            r.has_status,
            msg_dt_str,
            r.message_id,
            r.sender,
            r.topic_name,
            day_val,
            month_val,
            r.telegram_id,
        ]
        for col, v in enumerate(values, start=1):
            c = ws.cell(row=row_num, column=col, value=v)
            c.font = _FONT_BODY
            c.border = _CELL_BORDER
            if col in {1, 2, 3, 4, 7, 8, 9, 10, 17, 22, 23, 24}:
                c.alignment = Alignment(horizontal="center", vertical="top")
            else:
                c.alignment = Alignment(vertical="top")
            if col in {7, 8, 9, 10}:
                c.number_format = "#,##0"
                c.fill = _FILL_METRIC
            elif col in {12, 13, 14, 15, 16}:
                c.fill = _FILL_GEO
            elif col in {22, 23}:
                c.fill = _FILL_DAY
            if col == 24 and v:
                c.number_format = "@"

        if r.image_url:
            try:
                set_clickable_link(ws.cell(row=row_num, column=14), r.image_url, "Open Image")
            except ValueError:
                ws.cell(row=row_num, column=14, value=r.image_url)

    widths = {
        1: 6, 2: 8, 3: 9, 4: 13, 5: 22, 6: 15, 7: 18, 8: 16, 9: 18, 10: 16,
        11: 20, 12: 12, 13: 12, 14: 13, 15: 16, 16: 18, 17: 12, 18: 20,
        19: 12, 20: 22, 21: 12, 22: 6, 23: 8, 24: 15,
    }
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.auto_filter.ref = f"A2:X{last_row}"
    ws.freeze_panes = "F3"


def export_special_block_workbook(
    reports: Iterable[SpecialBlockReport],
    output_path: str | Path,
    *,
    merge_existing: bool = True,
    report_period_label: str = "",
    project_root: Path | None = None,
) -> tuple[Path, list[SpecialBlockReport]]:
    """Export SpecialBlockReport items to a styled 3-sheet Excel workbook."""
    out = Path(output_path)
    combined = list(reports)
    if merge_existing and out.is_file():
        combined = load_special_block_reports_from_workbook(out) + combined

    final_reports = deduplicate_special_block_reports(combined)

    if not report_period_label:
        dates = [r.message_date for r in final_reports if r.message_date is not None]
        if dates:
            report_period_label = f"From {min(dates).strftime('%d/%m/%Y')} ==> {max(dates).strftime('%d/%m/%Y')}"
        else:
            report_period_label = "All Available"

    wb = Workbook()
    _write_summary_sheet(wb, final_reports, report_period_label)
    _write_district_sheet(wb, final_reports, project_root=project_root)
    _write_deployed_sheet(wb, final_reports)
    saved = _save_with_excel_lock_fallback(wb, out)
    wb.close()
    return saved, final_reports
