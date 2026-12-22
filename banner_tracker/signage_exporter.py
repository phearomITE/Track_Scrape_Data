"""Excel workbook exporter for Signage-Structure Wall Banner Tracking."""

from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .excel_links import set_clickable_link
from .groups import DEALER_TO_REGION, EXPECTED_DEALERS
from .signage_parser import SignageReport, deduplicate_signage_reports, infer_region_dealer

_THIN_SIDE = Side(style="thin", color="D9D9D9")
_MED_NAVY = Side(style="medium", color="1F4E78")
_CELL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_HEADER_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_MED_NAVY, bottom=_MED_NAVY)

_FILL_NAVY = PatternFill("solid", fgColor="1F4E78")
_FILL_BLUE = PatternFill("solid", fgColor="2F75B5")
_FILL_RED = PatternFill("solid", fgColor="FF0000")
_FILL_GREEN = PatternFill("solid", fgColor="00B050")
_FILL_SUBTOTAL = PatternFill("solid", fgColor="0070C0")
_FILL_GRAND = PatternFill("solid", fgColor="1F4E78")
_FILL_YELLOW = PatternFill("solid", fgColor="FFFF00")
_FILL_ZEBRA = PatternFill("solid", fgColor="F2F6FA")
_FILL_GEO = PatternFill("solid", fgColor="FCE4D6")
_FILL_DAY = PatternFill("solid", fgColor="FFC000")

_FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="1F4E78")
_FONT_SUBTITLE = Font(name="Calibri", size=12, bold=True, color="000000")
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
    "Telephone",
    "Outlet Type",
    "Request Type",
    "Signage Type",
    "Brand",
    "Face1",
    "Face2",
    "Village",
    "Commune",
    "District",
    "Province",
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
    "Raw",
    "Day",
    "Month",
    "Telegram ID",
]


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


def _parse_int(val: object, default: int = 1) -> int:
    if val is None or val == "":
        return default
    try:
        v = int(float(val))
        return v if v > 0 else default
    except (TypeError, ValueError):
        return default


def _clean_telegram_id(val: object) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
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


def load_signage_reports_from_workbook(path: str | Path) -> list[SignageReport]:
    """Read previously exported Deployed_Telegram rows back into SignageReport objects."""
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

    # Find header row (row 1 or row 2)
    hdr_idx = 0
    for idx in range(min(3, len(rows))):
        row_vals = [str(v or "").strip() for v in rows[idx]]
        if "Dealer" in row_vals and "DMS Code" in row_vals:
            hdr_idx = idx
            break

    headers = {str(v or "").strip(): i for i, v in enumerate(rows[hdr_idx])}
    reports: list[SignageReport] = []
    for row in rows[hdr_idx + 1 :]:
        if not any(v is not None and str(v).strip() for v in row):
            continue

        def g(name: str) -> object:
            i = headers.get(name)
            return row[i] if i is not None and i < len(row) else None

        lat = _parse_float(g("Latitude"))
        lon = _parse_float(g("Longitude"))
        img = _extract_url(g("Image"))
        has_status = str(g("Has") or "").strip() or "No GPS & Photo"
        photo_count = 1 if img or has_status in {"Yes", "No GPS"} else 0
        topic_name = str(g("Topic") or "").strip()
        sender = str(g("Sender") or "").strip()
        raw_dealer = str(g("Dealer") or "").strip().upper()
        raw_region = str(g("Region") or "").strip().upper()
        region, dealer = infer_region_dealer(
            region_text=raw_region,
            dealer_text=raw_dealer,
            topic_name=topic_name,
            sender=sender,
        )

        face_raw = g("Face")
        if face_raw is not None and str(face_raw).strip() != "":
            face_val = _parse_int(face_raw, default=1)
        else:
            f2 = _parse_int(g("Face2"), default=0)
            f1 = _parse_int(g("Face1"), default=0)
            face_val = 2 if f2 > 0 else (1 if f1 > 0 else 1)

        reports.append(
            SignageReport(
                region=region,
                dealer=dealer,
                dms_code=str(g("DMS Code") or "").strip(),
                outlet_name=str(g("Outlet Name") or "").strip(),
                telephone=str(g("Telephone") or "").strip(),
                outlet_type=str(g("Outlet Type") or "").strip(),
                request_type=str(g("Request Type") or "").strip(),
                signage_type=str(g("Signage Type") or "").strip(),
                brand=str(g("Brand") or "").strip(),
                face=face_val,
                village=str(g("Village") or "").strip(),
                commune=str(g("Commune") or "").strip(),
                district=str(g("District") or "").strip(),
                province=str(g("Province") or "").strip(),
                latitude=lat,
                longitude=lon,
                image_url=img,
                geo_province=str(g("Geo Province") or "").strip(),
                geo_district=str(g("Geo District") or "").strip(),
                has_status=has_status,
                message_date=_parse_dt(g("Message date")),
                message_id=str(g("Message ID") or "").strip(),
                sender=sender,
                telegram_id=_clean_telegram_id(g("Telegram ID")),
                topic_name=topic_name,
                photo_count=photo_count,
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
    reports: list[SignageReport],
    report_period_label: str,
) -> None:
    ws = wb.active
    ws.title = "Signage Summary (R1-R8)"
    ws.views.sheetView[0].showGridLines = True

    ws["B2"] = "CHIP MONG FOODS AND BEVERAGES CO., LTD"
    ws["B2"].font = _FONT_TITLE
    ws["B3"] = "CMFB Signage-Structure Wall Banner Tracking"
    ws["B3"].font = _FONT_SUBTITLE
    ws["B4"] = f"DATE: {report_period_label}"
    ws["B4"].font = _FONT_BOLD

    # Banner headers row 4
    ws["H4"] = "By Day"
    ws.merge_cells("H4:AL4")
    ws["H4"].fill = _FILL_RED
    ws["H4"].font = _FONT_HDR
    ws["H4"].alignment = Alignment(horizontal="center", vertical="center")

    ws["AM4"] = "By Week"
    ws.merge_cells("AM4:AQ4")
    ws["AM4"].fill = _FILL_GREEN
    ws["AM4"].font = _FONT_HDR
    ws["AM4"].alignment = Alignment(horizontal="center", vertical="center")

    # Table headers row 5
    headers = [
        (2, "Region", _FILL_NAVY),
        (3, "Dealer", _FILL_NAVY),
        (4, "Reports MTD", _FILL_RED),
        (5, "Face1", _FILL_NAVY),
        (6, "Face2", _FILL_NAVY),
        (7, "With GPS", _FILL_NAVY),
    ]
    for d in range(1, 32):
        headers.append((7 + d, str(d), _FILL_BLUE))
    for w in range(1, 6):
        headers.append((38 + w, f"W{w}", _FILL_BLUE))
    headers.append((44, "Remark", _FILL_NAVY))

    for col, title, fill in headers:
        cell = ws.cell(row=5, column=col, value=title)
        cell.fill = fill
        cell.font = _FONT_HDR
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _HEADER_BORDER

    # Aggregate reports by dealer & day
    dealer_day_counts: dict[tuple[str, int], int] = {}
    dealer_face1: dict[str, int] = {}
    dealer_face2: dict[str, int] = {}
    dealer_gps: dict[str, int] = {}
    for r in reports:
        d_code = r.dealer.upper()
        if not d_code:
            continue
        if r.face >= 2:
            dealer_face2[d_code] = dealer_face2.get(d_code, 0) + 1
        else:
            dealer_face1[d_code] = dealer_face1.get(d_code, 0) + 1
        if r.latitude is not None and r.longitude is not None:
            dealer_gps[d_code] = dealer_gps.get(d_code, 0) + 1
        if r.message_date is not None:
            day_num = r.message_date.day
            dealer_day_counts[(d_code, day_num)] = dealer_day_counts.get((d_code, day_num), 0) + 1

    # Also include any non-standard dealers found in reports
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

            # Reports MTD = SUM(H..AL)
            c_mtd = ws.cell(row=row_idx, column=4, value=f"=SUM(H{row_idx}:AL{row_idx})")
            c_mtd.alignment = Alignment(horizontal="center", vertical="center")
            c_mtd.number_format = "#,##0"

            c_f1 = ws.cell(row=row_idx, column=5, value=dealer_face1.get(dealer, 0))
            c_f1.alignment = Alignment(horizontal="center", vertical="center")
            c_f1.number_format = "#,##0"

            c_f2 = ws.cell(row=row_idx, column=6, value=dealer_face2.get(dealer, 0))
            c_f2.alignment = Alignment(horizontal="center", vertical="center")
            c_f2.number_format = "#,##0"

            c_gps = ws.cell(row=row_idx, column=7, value=dealer_gps.get(dealer, 0))
            c_gps.alignment = Alignment(horizontal="center", vertical="center")
            c_gps.number_format = "#,##0"

            for d in range(1, 32):
                cnt = dealer_day_counts.get((dealer, d), 0)
                c_day = ws.cell(row=row_idx, column=7 + d, value=cnt if cnt > 0 else 0)
                c_day.alignment = Alignment(horizontal="center", vertical="center")
                c_day.number_format = '#,##0;-#,##0;"-"'

            # Weekly sums: W1=1..7 (H..N), W2=8..14 (O..U), W3=15..21 (V..AB), W4=22..28 (AC..AI), W5=29..31 (AJ..AL)
            week_ranges = [("H", "N"), ("O", "U"), ("V", "AB"), ("AC", "AI"), ("AJ", "AL")]
            for w_idx, (c_start, c_end) in enumerate(week_ranges):
                c_wk = ws.cell(
                    row=row_idx,
                    column=39 + w_idx,
                    value=f"=SUM({c_start}{row_idx}:{c_end}{row_idx})",
                )
                c_wk.alignment = Alignment(horizontal="center", vertical="center")
                c_wk.number_format = '#,##0;-#,##0;"-"'

            for col in range(2, 45):
                cell = ws.cell(row=row_idx, column=col)
                cell.font = _FONT_BODY
                cell.border = _CELL_BORDER
            if sum(dealer_day_counts.get((dealer, d), 0) for d in range(1, 32)) == 0:
                ws.cell(row=row_idx, column=4).fill = _FILL_YELLOW

            row_idx += 1

        end_row = row_idx - 1
        # Merge region label
        if end_row > start_row:
            ws.merge_cells(start_row=start_row, start_column=2, end_row=end_row, end_column=2)

        # Region Subtotal row
        subtotal_rows.append(row_idx)
        ws.cell(row=row_idx, column=2, value=f"TOTAL {reg}")
        ws.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx, end_column=3)
        for col in range(4, 44):
            col_let = get_column_letter(col)
            c_sub = ws.cell(row=row_idx, column=col, value=f"=SUM({col_let}{start_row}:{col_let}{end_row})")
            c_sub.number_format = '#,##0;-#,##0;"-"' if col >= 8 else "#,##0"
            c_sub.alignment = Alignment(horizontal="center", vertical="center")
        for col in range(2, 45):
            c = ws.cell(row=row_idx, column=col)
            c.fill = _FILL_SUBTOTAL
            c.font = _FONT_WHITE_BOLD
            c.border = _CELL_BORDER
            if col <= 3:
                c.alignment = Alignment(horizontal="center", vertical="center")
        row_idx += 1

    # Grand Total row
    ws.cell(row=row_idx, column=2, value="GRAND TOTAL")
    ws.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx, end_column=3)
    for col in range(4, 44):
        col_let = get_column_letter(col)
        if subtotal_rows:
            refs = ",".join(f"{col_let}{r}" for r in subtotal_rows)
            formula = f"=SUM({refs})"
        else:
            formula = "0"
        c_gt = ws.cell(row=row_idx, column=col, value=formula)
        c_gt.number_format = "#,##0"
        c_gt.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(2, 45):
        c = ws.cell(row=row_idx, column=col)
        c.fill = _FILL_GRAND
        c.font = _FONT_WHITE_BOLD
        c.border = _CELL_BORDER
        if col <= 3:
            c.alignment = Alignment(horizontal="center", vertical="center")

    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 11
    ws.column_dimensions["D"].width = 13
    ws.column_dimensions["E"].width = 9
    ws.column_dimensions["F"].width = 9
    ws.column_dimensions["G"].width = 10
    for col in range(8, 44):
        ws.column_dimensions[get_column_letter(col)].width = 5.5
    ws.column_dimensions["AR"].width = 18
    ws.freeze_panes = "H6"


def _write_district_sheet(
    wb: Workbook,
    reports: list[SignageReport],
    project_root: Path | None = None,
) -> None:
    ws = wb.create_sheet("Performance by District")
    ws.views.sheetView[0].showGridLines = True

    ws["A1"] = "Signage-Structure Wall Banner — Performance by District"
    ws["A1"].font = _FONT_TITLE

    headers = ["No", "Province", "District", "Total Reports", "Total Faces", "With GPS"]
    for col, title in enumerate(headers, start=1):
        c = ws.cell(row=3, column=col, value=title)
        c.fill = _FILL_NAVY
        c.font = _FONT_HDR
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = _HEADER_BORDER

    ref_districts = _load_reference_districts(project_root)
    counts: dict[tuple[str, str], list[int]] = {}
    for r in reports:
        prov = r.resolved_province.strip()
        dist = r.resolved_district.strip()
        if not prov and not dist:
            continue
        key = (prov, dist)
        bucket = counts.setdefault(key, [0, 0, 0])
        bucket[0] += 1
        bucket[1] += r.face
        if r.latitude is not None and r.longitude is not None:
            bucket[2] += 1

    all_keys = list(ref_districts)
    ref_set = {(p.casefold(), d.casefold()): (p, d) for p, d in ref_districts}
    for prov, dist in sorted(counts.keys(), key=lambda x: (x[0].casefold(), x[1].casefold())):
        if (prov.casefold(), dist.casefold()) not in ref_set:
            all_keys.append((prov, dist))

    # Case-insensitive lookup helper
    ci_counts: dict[tuple[str, str], list[int]] = {}
    for (p, d), vals in counts.items():
        k = (p.casefold(), d.casefold())
        b = ci_counts.setdefault(k, [0, 0, 0])
        b[0] += vals[0]
        b[1] += vals[1]
        b[2] += vals[2]

    r_idx = 4
    for idx, (prov, dist) in enumerate(all_keys, start=1):
        vals = ci_counts.get((prov.casefold(), dist.casefold()), [0, 0, 0])
        row_vals = [idx, prov, dist, vals[0], vals[1], vals[2]]
        for col, v in enumerate(row_vals, start=1):
            c = ws.cell(row=r_idx, column=col, value=v)
            c.font = _FONT_BODY
            c.border = _CELL_BORDER
            if col in {1, 4, 5, 6}:
                c.alignment = Alignment(horizontal="center", vertical="center")
            if col >= 4:
                c.number_format = "#,##0"
            if idx % 2 == 0:
                c.fill = _FILL_ZEBRA
        r_idx += 1

    # Total row
    ws.cell(row=r_idx, column=1, value="TOTAL")
    ws.merge_cells(start_row=r_idx, start_column=1, end_row=r_idx, end_column=3)
    for col in (4, 5, 6):
        col_let = get_column_letter(col)
        c = ws.cell(row=r_idx, column=col, value=f"=SUM({col_let}4:{col_let}{r_idx - 1})")
        c.number_format = "#,##0"
        c.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(1, 7):
        c = ws.cell(row=r_idx, column=col)
        c.fill = _FILL_GRAND
        c.font = _FONT_WHITE_BOLD
        c.border = _CELL_BORDER

    ws.column_dimensions["A"].width = 7
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 26
    ws.column_dimensions["D"].width = 15
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 12
    ws.freeze_panes = "A4"


def _write_deployed_sheet(wb: Workbook, reports: list[SignageReport]) -> None:
    ws = wb.create_sheet("Deployed_Telegram")
    ws.sheet_properties.tabColor = "FF0000"
    ws.views.sheetView[0].showGridLines = True

    last_row = max(3, 2 + len(reports))
    # Row 1: SUBTOTAL bar
    ws.cell(row=1, column=1, value="Total").font = _FONT_HDR_DARK
    c_cnt = ws.cell(row=1, column=4, value=f"=SUBTOTAL(103, D3:D{last_row})")
    c_cnt.font = _FONT_BOLD
    c_cnt.number_format = "#,##0"
    c_face1_sum = ws.cell(row=1, column=11, value=f"=SUBTOTAL(9, K3:K{last_row})")
    c_face1_sum.font = _FONT_BOLD
    c_face1_sum.number_format = "#,##0"
    c_face2_sum = ws.cell(row=1, column=12, value=f"=SUBTOTAL(9, L3:L{last_row})")
    c_face2_sum.font = _FONT_BOLD
    c_face2_sum.number_format = "#,##0"

    # Row 2: Headers
    for col, title in enumerate(DEPLOYED_HEADERS, start=1):
        c = ws.cell(row=2, column=col, value=title)
        if col in {17, 18, 19, 23}:
            c.fill = _FILL_GREEN
            c.font = _FONT_HDR
        elif col in {27, 28, 29}:
            c.fill = _FILL_DAY
            c.font = _FONT_HDR_DARK
        else:
            c.fill = _FILL_BLUE
            c.font = _FONT_HDR
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _HEADER_BORDER

    # Sort reports chronologically
    sorted_reports = sorted(
        reports,
        key=lambda r: (
            r.message_date or datetime.min,
            r.region,
            r.dealer,
            r.message_id,
        ),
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
            r.telephone,
            r.outlet_type,
            r.request_type,
            r.signage_type,
            r.brand,
            0 if r.face >= 2 else 1,
            1 if r.face >= 2 else 0,
            r.village,
            r.commune,
            r.district,
            r.province,
            r.latitude,
            r.longitude,
            "",  # Image hyperlink
            r.geo_province,
            r.geo_district,
            r.has_status,
            msg_dt_str,
            r.message_id,
            r.sender,
            r.topic_name,
            r.raw_text,
            day_val,
            month_val,
            r.telegram_id,
        ]

        for col, v in enumerate(values, start=1):
            c = ws.cell(row=row_num, column=col, value=v)
            c.font = _FONT_BODY
            c.border = _CELL_BORDER
            if col in {1, 2, 3, 7, 11, 12, 22, 28, 29, 30}:
                c.alignment = Alignment(horizontal="center", vertical="top")
            else:
                c.alignment = Alignment(vertical="top", wrap_text=(col == 27))
            if col == 30 and v:
                c.number_format = "@"
            if col in {17, 18, 19, 20, 21}:
                c.fill = _FILL_GEO
            elif col in {28, 29}:
                c.fill = _FILL_DAY

        if r.image_url:
            try:
                set_clickable_link(ws.cell(row=row_num, column=19), r.image_url, "Open Image")
            except ValueError:
                ws.cell(row=row_num, column=19, value=r.image_url)

    widths = {
        1: 6, 2: 8, 3: 9, 4: 13, 5: 22, 6: 14, 7: 11, 8: 15, 9: 18, 10: 14,
        11: 7, 12: 7, 13: 14, 14: 16, 15: 16, 16: 16, 17: 12, 18: 12, 19: 13,
        20: 16, 21: 18, 22: 12, 23: 20, 24: 12, 25: 22, 26: 12, 27: 35,
        28: 6, 29: 8, 30: 15,
    }
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.auto_filter.ref = f"A2:AD{last_row}"
    ws.freeze_panes = "E3"


def export_signage_workbook(
    reports: Iterable[SignageReport],
    output_path: str | Path,
    *,
    merge_existing: bool = True,
    report_period_label: str = "",
    project_root: Path | None = None,
) -> tuple[Path, list[SignageReport]]:
    """Export SignageReport items to a styled 3-sheet Excel workbook."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    combined = list(reports)
    if merge_existing and out.is_file():
        existing = load_signage_reports_from_workbook(out)
        combined = existing + combined

    final_reports = deduplicate_signage_reports(combined)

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
    try:
        wb.save(out)
    except PermissionError:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback = out.with_name(f"{out.stem}_updated_{stamp}{out.suffix}")
        wb.save(fallback)
        out = fallback
    return out, final_reports
