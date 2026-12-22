from __future__ import annotations

import re
from datetime import date, datetime
from pathlib import Path
from typing import Sequence

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .calendar_master_matcher import (
    DEFAULT_GPS_BOUNDARY_METERS,
    OutletMatchResult,
    default_master_outlet_index,
)
from .calendar_parser import CalendarReport, deduplicate_calendar_reports
from .excel_links import set_clickable_link

ROOT = Path(__file__).resolve().parent.parent

# Corporate CMFB color scheme
NAVY = "23364A"
CHIP_MONG_BLUE = "0070C0"
DARK_NAVY = "1B365D"
WHITE = "FFFFFF"
LIGHT_BLUE = "D9EAF7"
GRID_COLOR = "D9E2F3"
ZEBRA_FILL = "F8FAFC"
BORDER_THIN = Side(style="thin", color="D9D9D9")
BORDER_MEDIUM = Side(style="medium", color="23364A")
BORDER_DOUBLE = Side(style="double", color="23364A")

REGION_TOTALS = {
    17: (7, 16),   # TOTAL R1
    30: (18, 29),  # TOTAL R2
    41: (31, 40),  # TOTAL R3
    50: (42, 49),  # TOTAL R4
    60: (51, 59),  # TOTAL R5
    66: (61, 65),  # TOTAL R6
    74: (67, 73),  # TOTAL R7
    79: (75, 78),  # TOTAL R8
}


def setup_calendar_sheet(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    """Ensure all daily (1..31), weekly (W1..W5), actual usage MTD and total formulas

    are fully populated in sheet Calendar(R1-R8).
    """
    ws.sheet_view.showGridLines = True
    dealer_rows: list[int] = []
    for tot_r, (s_r, e_r) in REGION_TOTALS.items():
        dealer_rows.extend(range(s_r, e_r + 1))

    # 1. Fill dealer rows
    for r in dealer_rows:
        # Col G: Actual Usage MTD
        ws.cell(r, 7, f"=SUM(I{r}:AM{r})")
        # Col H: % MTD Vs TG
        ws.cell(r, 8, f"=IFERROR(G{r}/D{r},0)")

        # Cols I..AM: Day 1..31
        for c in range(9, 40):
            col_letter = get_column_letter(c)
            formula = (
                f'=SUMIFS(Deployed_Telegram!$U:$U,Deployed_Telegram!$C:$C,$C{r},'
                f'Deployed_Telegram!$S:$S,TEXT({col_letter}$6,"00"))'
            )
            ws.cell(r, c, formula)

        # Cols AO..AS: Weeks W1..W5
        ws.cell(r, 41, f"=SUM(I{r}:O{r})")    # W1: Days 1-7
        ws.cell(r, 42, f"=SUM(P{r}:V{r})")    # W2: Days 8-14
        ws.cell(r, 43, f"=SUM(W{r}:AC{r})")   # W3: Days 15-21
        ws.cell(r, 44, f"=SUM(AD{r}:AJ{r})")  # W4: Days 22-28
        ws.cell(r, 45, f"=SUM(AK{r}:AM{r})")  # W5: Days 29-31

    # 2. Fill regional total rows
    for tot_r, (s_r, e_r) in REGION_TOTALS.items():
        ws.cell(tot_r, 4, f"=SUM(D{s_r}:D{e_r})")
        ws.cell(tot_r, 7, f"=SUM(G{s_r}:G{e_r})")
        ws.cell(tot_r, 8, f"=IFERROR(G{tot_r}/D{tot_r},0)")

        # Day sums
        for c in range(9, 40):
            col_letter = get_column_letter(c)
            ws.cell(tot_r, c, f"=SUM({col_letter}{s_r}:{col_letter}{e_r})")

        # Week sums
        for c in range(41, 46):
            col_letter = get_column_letter(c)
            ws.cell(tot_r, c, f"=SUM({col_letter}{s_r}:{col_letter}{e_r})")

    # 3. Fill GRAND TOTAL row 81
    tot_keys = list(REGION_TOTALS.keys())
    ws.cell(81, 4, f"=SUM({','.join(f'D{k}' for k in tot_keys)})")
    ws.cell(81, 7, f"=SUM({','.join(f'G{k}' for k in tot_keys)})")
    ws.cell(81, 8, f"=IFERROR(G81/D81,0)")

    for c in range(9, 40):
        col_letter = get_column_letter(c)
        ws.cell(81, c, f"=SUM({','.join(f'{col_letter}{k}' for k in tot_keys)})")
    for c in range(41, 46):
        col_letter = get_column_letter(c)
        ws.cell(81, c, f"=SUM({','.join(f'{col_letter}{k}' for k in tot_keys)})")


def setup_performance_by_district_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    location_all_path: Path | None = None,
) -> None:
    """Build and style the complete Performance by District sheet with dynamic formulas."""
    ws.sheet_view.showGridLines = True
    ws.views.sheetView[0].showGridLines = True

    # Load unique dealer-district pairs
    loc_path = location_all_path or (ROOT / "reference" / "Location_All.xlsx")
    if not loc_path.is_file():
        raise FileNotFoundError(f"Missing location reference: {loc_path}")

    df = pd.read_excel(loc_path)
    # Deduplicate strictly on Province and District so there are exactly 210 unique districts in Cambodia
    pairs_df = (
        df.drop_duplicates(subset=["PRO_Name", "DIS_Name"])
        .sort_values(["REGION", "DEALER", "PRO_Name", "DIS_Name"])
        .reset_index(drop=True)
    )
    pairs = pairs_df.to_dict("records")
    assert len(pairs) == 210, f"Expected 210 districts, got {len(pairs)}"

    total_cols = 48  # A to AV

    # --- Title Block ---
    # Row 1: Company Title
    ws.merge_cells("A1:AV1")
    t1 = ws.cell(1, 1, "CHIP MONG FOODS AND BEVERAGES CO., LTD")
    t1.font = Font(name="Aptos Narrow", size=18, bold=True, color=WHITE)
    t1.fill = PatternFill("solid", fgColor=DARK_NAVY)
    t1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32

    # Row 2: Sheet Title
    ws.merge_cells("A2:AV2")
    t2 = ws.cell(2, 1, "CMFB Calendar 2027 Tracking — Performance by District")
    t2.font = Font(name="Aptos Narrow", size=14, bold=True, color=WHITE)
    t2.fill = PatternFill("solid", fgColor=CHIP_MONG_BLUE)
    t2.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 26

    # Row 3: Date Range
    ws.merge_cells("A3:AV3")
    t3 = ws.cell(3, 1, "DATE: From 14/11/2026 ==> 31/12/2026")
    t3.font = Font(name="Aptos Narrow", size=12, bold=True, color=DARK_NAVY)
    t3.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[3].height = 22

    # --- Header Row 4: Super Headers ---
    ws.merge_cells("A4:E4")
    sh1 = ws.cell(4, 1, "Location & Dealer Information")
    sh1.fill = PatternFill("solid", fgColor=DARK_NAVY)
    sh1.font = Font(name="Aptos Narrow", size=11, bold=True, color=WHITE)
    sh1.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("F4:J4")
    sh2 = ws.cell(4, 6, "Overall Performance MTD")
    sh2.fill = PatternFill("solid", fgColor=CHIP_MONG_BLUE)
    sh2.font = Font(name="Aptos Narrow", size=11, bold=True, color=WHITE)
    sh2.alignment = Alignment(horizontal="center", vertical="center")

    ws.cell(4, 11, "")  # Spacer K

    ws.merge_cells("L4:AP4")
    sh3 = ws.cell(4, 12, "By Day (1 — 31)")
    sh3.fill = PatternFill("solid", fgColor=DARK_NAVY)
    sh3.font = Font(name="Aptos Narrow", size=11, bold=True, color=WHITE)
    sh3.alignment = Alignment(horizontal="center", vertical="center")

    ws.cell(4, 43, "")  # Spacer AQ

    ws.merge_cells("AR4:AV4")
    sh4 = ws.cell(4, 44, "By Week (W1 — W5)")
    sh4.fill = PatternFill("solid", fgColor=CHIP_MONG_BLUE)
    sh4.font = Font(name="Aptos Narrow", size=11, bold=True, color=WHITE)
    sh4.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 24

    # --- Header Row 5: Column Headers ---
    headers = [
        "No", "Region", "Dealer", "Province", "District",
        "Actual Usage MTD", "# Outlets", "DS", "WS", "Other Outlet",
        "",  # 11: Spacer K
        *[str(d) for d in range(1, 32)],  # 12..42: Days 1..31
        "",  # 43: Spacer AQ
        "W1", "W2", "W3", "W4", "W5",     # 44..48: W1..W5
    ]

    for col_idx, h_text in enumerate(headers, 1):
        cell = ws.cell(5, col_idx, h_text if h_text not in ("", None) else None)
        cell.font = Font(name="Aptos Narrow", size=11, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=CHIP_MONG_BLUE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[5].height = 30

    # Fill data rows
    start_row = 6
    border_cell = Border(
        left=BORDER_THIN, right=BORDER_THIN, top=BORDER_THIN, bottom=BORDER_THIN
    )

    for i, p in enumerate(pairs):
        r = start_row + i
        is_even = (i % 2 == 0)
        row_fill = PatternFill("solid", fgColor=WHITE if is_even else ZEBRA_FILL)

        reg = str(p.get("REGION") or "").strip()
        dealer = str(p.get("DEALER") or "").strip()
        prov = str(p.get("PRO_Name") or "").strip()
        dist = str(p.get("DIS_Name") or "").strip()

        # A: No
        c_a = ws.cell(r, 1, f'=IF(B{r}<>"",ROW()-5,"")')
        c_a.alignment = Alignment(horizontal="center", vertical="center")

        # B: Region, C: Dealer, D: Province, E: District
        c_b = ws.cell(r, 2, reg)
        c_c = ws.cell(r, 3, dealer)
        c_d = ws.cell(r, 4, prov)
        c_e = ws.cell(r, 5, dist)
        c_b.alignment = Alignment(horizontal="center", vertical="center")
        c_c.alignment = Alignment(horizontal="center", vertical="center")
        c_d.alignment = Alignment(horizontal="left", vertical="center")
        c_e.alignment = Alignment(horizontal="left", vertical="center")

        # F: Actual Usage MTD (= Total Calendar in this district)
        c_f = ws.cell(
            r, 6,
            f"=SUMIFS(Deployed_Telegram!$U:$U,Deployed_Telegram!$L:$L,$D{r},Deployed_Telegram!$M:$M,$E{r})"
        )
        c_f.number_format = "#,##0"
        c_f.alignment = Alignment(horizontal="right", vertical="center")
        c_f.font = Font(name="Aptos Narrow", bold=True)

        # G: # Outlets
        c_g = ws.cell(
            r, 7,
            f"=COUNTIFS(Deployed_Telegram!$L:$L,$D{r},Deployed_Telegram!$M:$M,$E{r})"
        )
        c_g.number_format = "#,##0"
        c_g.alignment = Alignment(horizontal="right", vertical="center")

        # H: DS outlets
        c_h = ws.cell(
            r, 8,
            f'=COUNTIFS(Deployed_Telegram!$L:$L,$D{r},Deployed_Telegram!$M:$M,$E{r},Deployed_Telegram!$E:$E,"DS")'
        )
        c_h.number_format = "#,##0"
        c_h.alignment = Alignment(horizontal="right", vertical="center")

        # I: WS outlets
        c_i = ws.cell(
            r, 9,
            f'=COUNTIFS(Deployed_Telegram!$L:$L,$D{r},Deployed_Telegram!$M:$M,$E{r},Deployed_Telegram!$E:$E,"WS")'
        )
        c_i.number_format = "#,##0"
        c_i.alignment = Alignment(horizontal="right", vertical="center")

        # J: Other Outlets
        c_j = ws.cell(r, 10, f"=IF(G{r}-H{r}-I{r}<0,0,G{r}-H{r}-I{r})")
        c_j.number_format = "#,##0"
        c_j.alignment = Alignment(horizontal="right", vertical="center")

        # K: Spacer
        ws.cell(r, 11, None)

        # L..AP: Days 1..31 (cols 12..42)
        for day_idx in range(1, 32):
            col_num = 11 + day_idx
            col_let = get_column_letter(col_num)
            c_day = ws.cell(
                r, col_num,
                f'=SUMIFS(Deployed_Telegram!$U:$U,Deployed_Telegram!$L:$L,$D{r},'
                f'Deployed_Telegram!$M:$M,$E{r},Deployed_Telegram!$S:$S,TEXT({col_let}$5,"00"))'
            )
            c_day.number_format = "#,##0"
            c_day.alignment = Alignment(horizontal="right", vertical="center")

        # AQ: Spacer
        ws.cell(r, 43, None)

        # AR..AV: Weeks W1..W5
        ws.cell(r, 44, f"=SUM(L{r}:R{r})").number_format = "#,##0"   # W1: Days 1-7 (Cols 12-18)
        ws.cell(r, 45, f"=SUM(S{r}:Y{r})").number_format = "#,##0"   # W2: Days 8-14 (Cols 19-25)
        ws.cell(r, 46, f"=SUM(Z{r}:AF{r})").number_format = "#,##0"  # W3: Days 15-21 (Cols 26-32)
        ws.cell(r, 47, f"=SUM(AG{r}:AM{r})").number_format = "#,##0" # W4: Days 22-28 (Cols 33-39)
        ws.cell(r, 48, f"=SUM(AN{r}:AP{r})").number_format = "#,##0" # W5: Days 29-31 (Cols 40-42)

        for w_c in range(44, 49):
            ws.cell(r, w_c).alignment = Alignment(horizontal="right", vertical="center")

        # Style data cells
        for c in range(1, total_cols + 1):
            cell = ws.cell(r, c)
            cell.border = border_cell
            if c not in (11, 43):
                cell.fill = row_fill
        ws.row_dimensions[r].height = 20

    data_end = start_row + len(pairs) - 1

    # --- GRAND TOTAL Row ---
    grand_row = data_end + 1
    ws.cell(grand_row, 1, "")
    c_gt_label = ws.cell(grand_row, 2, "GRAND TOTAL")
    c_gt_label.font = Font(name="Aptos Narrow", size=11, bold=True, color=WHITE)
    c_gt_label.alignment = Alignment(horizontal="center", vertical="center")

    for col in (6, 7, 8, 9, 10):
        col_let = get_column_letter(col)
        c = ws.cell(grand_row, col, f"=SUBTOTAL(9,{col_let}{start_row}:{col_let}{data_end})")
        c.number_format = "#,##0"
        c.font = Font(name="Aptos Narrow", size=11, bold=True, color=WHITE)
        c.alignment = Alignment(horizontal="right", vertical="center")

    for col in range(12, 43):
        col_let = get_column_letter(col)
        c = ws.cell(grand_row, col, f"=SUBTOTAL(9,{col_let}{start_row}:{col_let}{data_end})")
        c.number_format = "#,##0"
        c.font = Font(name="Aptos Narrow", size=11, bold=True, color=WHITE)
        c.alignment = Alignment(horizontal="right", vertical="center")

    for col in range(44, 49):
        col_let = get_column_letter(col)
        c = ws.cell(grand_row, col, f"=SUBTOTAL(9,{col_let}{start_row}:{col_let}{data_end})")
        c.number_format = "#,##0"
        c.font = Font(name="Aptos Narrow", size=11, bold=True, color=WHITE)
        c.alignment = Alignment(horizontal="right", vertical="center")

    for c in range(1, total_cols + 1):
        cell = ws.cell(grand_row, c)
        cell.fill = PatternFill("solid", fgColor=DARK_NAVY)
        cell.border = Border(top=BORDER_THIN, bottom=BORDER_DOUBLE)

    ws.row_dimensions[grand_row].height = 25

    # Freeze Panes at F6 (columns A-E stay frozen horizontally)
    ws.freeze_panes = "F6"

    # AutoFilter on data table (A5:AV{data_end})
    ws.auto_filter.ref = f"A5:AV{data_end}"

    # Column widths
    col_widths = {
        "A": 7,    # No
        "B": 9,    # Region
        "C": 9,    # Dealer
        "D": 18,   # Province
        "E": 20,   # District
        "F": 16,   # Actual Usage MTD
        "G": 12,   # # Outlets
        "H": 9,    # DS
        "I": 9,    # WS
        "J": 12,   # Other Outlet
        "K": 3,    # Spacer
        "AQ": 3,   # Spacer
    }
    # Days (L to AP)
    for col in range(12, 43):
        col_widths[get_column_letter(col)] = 6
    # Weeks (AR to AV)
    for col in range(44, 49):
        col_widths[get_column_letter(col)] = 8

    for col_let, width in col_widths.items():
        ws.column_dimensions[col_let].width = width


DEPLOYED_HEADERS = [
    "No", "Region", "Dealer", "Outlet Name", "Outlet Type",
    "Phone", "POSM", "PROGRAM", "Latitude", "Longitude",
    "Image", "Province", "District", "Has",
    "Message date", "Message ID", "Sender", "Raw",
    "Day", "Month", "Total Calendar",
]


def setup_deployed_telegram_headers(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    """Setup and style the 21 columns of Deployed_Telegram."""
    ws.sheet_view.showGridLines = True
    ws.row_dimensions[2].height = 28
    for col_idx, h_text in enumerate(DEPLOYED_HEADERS, 1):
        cell = ws.cell(2, col_idx, h_text)
        if col_idx in (1, 2):  # No, Region
            cell.fill = PatternFill("solid", fgColor="FFC000")
            cell.font = Font(name="Calibri", size=11, bold=True, color="000000")
        elif col_idx in (9, 10, 11):  # Latitude, Longitude, Image
            cell.fill = PatternFill("solid", fgColor="00B050")
            cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        elif col_idx == 15:  # Message date
            cell.fill = PatternFill("solid", fgColor="00B050")
            cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        elif col_idx in (19, 20):  # Day, Month
            cell.fill = PatternFill("solid", fgColor="FFC000")
            cell.font = Font(name="Calibri", size=11, bold=True, color="000000")
        else:  # Dealer..PROGRAM, Province..Has, Message ID..Raw, Total Calendar
            cell.fill = PatternFill("solid", fgColor="8497B0")
            cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(left=BORDER_THIN, right=BORDER_THIN, top=BORDER_THIN, bottom=BORDER_THIN)

    ws.column_dimensions["K"].width = 14


def populate_deployed_telegram(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    reports: Sequence[CalendarReport],
) -> int:
    """Populate Deployed_Telegram with parsed Calendar reports.

    Maintains formulas in columns A, S, and T, and sets upper Total Calendar in row 1.
    """
    ws.sheet_view.showGridLines = True
    start_row = 3
    date_format = "yyyy-mm-dd hh:mm:ss"

    # Ensure Row 2 headers (including Image column at Col 11)
    setup_deployed_telegram_headers(ws)

    # Row 1 Upper Total: Cell T1 ("Total") and Cell U1 ("=SUBTOTAL(9, U3:U...)")
    ws.row_dimensions[1].height = 24
    c_tot = ws.cell(1, 20, "Total")
    c_tot.fill = PatternFill("solid", fgColor="FFC000")
    c_tot.font = Font(name="Calibri", size=11, bold=True, color="000000")
    c_tot.alignment = Alignment(horizontal="center", vertical="center")
    c_tot.border = Border(left=BORDER_THIN, right=BORDER_THIN, top=BORDER_THIN, bottom=BORDER_THIN)

    c_u1 = ws.cell(1, 21)
    c_u1.font = Font(name="Calibri", size=11, bold=True, color="000000")
    c_u1.number_format = "#,##0"
    c_u1.alignment = Alignment(horizontal="right", vertical="center")
    c_u1.border = Border(left=BORDER_THIN, right=BORDER_THIN, top=BORDER_THIN, bottom=BORDER_THIN)

    # Clear stale template duplicate-value conditional formatting rules (which falsely
    # highlighted Cols F, I:L including 'Open Image', 'Province', and unique Lat/Lon).
    if hasattr(ws, "conditional_formatting") and hasattr(ws.conditional_formatting, "_cf_rules"):
        ws.conditional_formatting._cf_rules.clear()

    # Deduplicate reports if any duplicates were passed directly
    deduped_reports = deduplicate_calendar_reports(reports)

    for idx, report in enumerate(deduped_reports):
        r = start_row + idx
        # Ensure row formulas for No, Day, Month
        ws.cell(r, 1, f'=IF(B{r}<>"",ROW()-2,"")')
        ws.cell(r, 2, report.region)
        ws.cell(r, 3, report.dealer)
        ws.cell(r, 4, report.outlet_name)
        ws.cell(r, 5, report.outlet_type)
        ws.cell(r, 6, report.phone)
        ws.cell(r, 7, report.posm)
        ws.cell(r, 8, report.program)
        ws.cell(r, 9, report.latitude)
        ws.cell(r, 10, report.longitude)

        # Col 11 (K): Image - Open Direct to Telegram
        cell_img = ws.cell(r, 11)
        link = report.telegram_link
        if link:
            set_clickable_link(cell_img, link, "Open Image")
        else:
            cell_img.value = None
        cell_img.border = Border(left=BORDER_THIN, right=BORDER_THIN, top=BORDER_THIN, bottom=BORDER_THIN)

        ws.cell(r, 12, report.province)
        ws.cell(r, 13, report.district)
        ws.cell(r, 14, report.has)
        
        c_date = ws.cell(r, 15, report.submitted_at)
        if report.submitted_at:
            c_date.number_format = date_format

        ws.cell(r, 16, report.message_id)
        ws.cell(r, 17, report.sender_name)
        ws.cell(r, 18, report.raw_text)
        ws.cell(r, 19, f'=IF($O{r}="","",TEXT($O{r},"dd"))')
        ws.cell(r, 20, f'=IF($O{r}="","",TEXT($O{r},"mmm"))')
        ws.cell(r, 21, report.total_calendar)

    end_row = start_row + len(deduped_reports) - 1
    # Clear stale rows if re-saving over existing workbook
    if ws.max_row > end_row:
        for r in range(end_row + 1, ws.max_row + 1):
            if ws.cell(r, 2).value is not None or ws.cell(r, 4).value is not None:
                for c in range(2, 19):
                    ws.cell(r, c).value = None
                ws.cell(r, 21).value = None

    final_row = max(end_row, 2719)
    c_u1.value = f"=SUBTOTAL(9,U3:U{final_row})"

    ws.auto_filter.ref = f"A2:U{final_row}"
    return len(deduped_reports)


def load_calendar_reports_from_workbook(workbook_path: Path) -> list[CalendarReport]:
    """Read existing CalendarReport records from Deployed_Telegram sheet."""
    if not workbook_path.is_file():
        return []
    wb = openpyxl.load_workbook(workbook_path, data_only=False)
    if "Deployed_Telegram" not in wb.sheetnames:
        return []
    ws = wb["Deployed_Telegram"]
    reports: list[CalendarReport] = []
    for r in range(3, ws.max_row + 1):
        dealer = str(ws.cell(r, 3).value or "").strip()
        outlet_name = str(ws.cell(r, 4).value or "").strip()
        msg_date = ws.cell(r, 15).value
        raw = str(ws.cell(r, 18).value or "").strip()
        if raw.startswith("="):
            raw = ""

        # A genuine report row must have a message date or both dealer and outlet name
        if not (msg_date or (dealer and outlet_name)):
            continue
        if isinstance(msg_date, str) and msg_date.startswith("="):
            continue

        lat_val = ws.cell(r, 9).value
        lon_val = ws.cell(r, 10).value
        try:
            lat = float(lat_val) if lat_val is not None else None
        except (ValueError, TypeError):
            lat = None
        try:
            lon = float(lon_val) if lon_val is not None else None
        except (ValueError, TypeError):
            lon = None

        msg_id_val = ws.cell(r, 16).value
        try:
            msg_id = int(msg_id_val) if msg_id_val is not None else None
        except (ValueError, TypeError):
            msg_id = None

        tot_cal_val = ws.cell(r, 21).value
        try:
            tot_cal = int(tot_cal_val) if tot_cal_val is not None else 1
        except (ValueError, TypeError):
            tot_cal = 1

        img_cell = ws.cell(r, 11)
        image_url = ""
        image_msg_id = None
        group_id = None
        if img_cell.hyperlink and img_cell.hyperlink.target:
            image_url = str(img_cell.hyperlink.target)
        elif isinstance(img_cell.value, str) and "http" in img_cell.value:
            m_url = re.search(r'https?://[^\s",\)]+', img_cell.value)
            if m_url:
                image_url = m_url.group(0)

        if image_url:
            m_tg = re.search(r"/c/(\d+)/(\d+)", image_url)
            if m_tg:
                group_id = -int(f"100{m_tg.group(1)}")
                image_msg_id = int(m_tg.group(2))

        dt = msg_date if isinstance(msg_date, datetime) else None
        if dt is None and isinstance(msg_date, str):
            try:
                dt = datetime.fromisoformat(msg_date)
            except Exception:
                pass

        region_val = str(ws.cell(r, 2).value or "").strip()
        rep = CalendarReport(
            dealer=dealer,
            outlet_name=outlet_name,
            outlet_type=str(ws.cell(r, 5).value or "").strip(),
            phone=str(ws.cell(r, 6).value or "").strip(),
            posm=str(ws.cell(r, 7).value or "").strip(),
            program=str(ws.cell(r, 8).value or "").strip(),
            latitude=lat,
            longitude=lon,
            image_message_id=image_msg_id or msg_id,
            image_url=image_url,
            group_id=group_id,
            province=str(ws.cell(r, 12).value or "").strip(),
            district=str(ws.cell(r, 13).value or "").strip(),
            has=str(ws.cell(r, 14).value or "No").strip(),
            submitted_at=dt,
            message_id=msg_id,
            sender_name=str(ws.cell(r, 17).value or "").strip(),
            raw_text=raw,
            total_calendar=tot_cal,
            region=region_val,
        )
        reports.append(rep)
    return reports


def setup_matching_outlet_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    match_results: Sequence[OutletMatchResult],
    total_master_outlets: int = 0,
    gps_boundary_m: float = DEFAULT_GPS_BOUNDARY_METERS,
) -> None:
    """Design and populate the 'Matching Outlet' sheet comparing Telegram reports
    (with pin location) against the Master Outlet list using the 30m GPS boundary rule.
    """
    ws.views.sheetView[0].showGridLines = True

    thin_border = Border(left=BORDER_THIN, right=BORDER_THIN, top=BORDER_THIN, bottom=BORDER_THIN)
    med_navy_border = Border(left=BORDER_THIN, right=BORDER_THIN, top=BORDER_MEDIUM, bottom=BORDER_MEDIUM)

    # Palette
    fill_navy = PatternFill("solid", fgColor=DARK_NAVY)
    fill_blue = PatternFill("solid", fgColor=CHIP_MONG_BLUE)
    fill_green_hdr = PatternFill("solid", fgColor="217346")
    fill_light_blue = PatternFill("solid", fgColor=LIGHT_BLUE)
    fill_kpi_label = PatternFill("solid", fgColor="EBF1F6")
    fill_kpi_val = PatternFill("solid", fgColor=WHITE)
    fill_zebra = PatternFill("solid", fgColor=ZEBRA_FILL)
    fill_white = PatternFill("solid", fgColor=WHITE)

    fill_matched = PatternFill("solid", fgColor="E2EFDA")
    font_matched = Font(name="Calibri", size=10, bold=True, color="1E6B35")
    fill_unmatched = PatternFill("solid", fgColor="FCE4D6")
    font_unmatched = Font(name="Calibri", size=10, bold=True, color="C00000")
    fill_yes = PatternFill("solid", fgColor="EDF7ED")
    font_yes = Font(name="Calibri", size=10, bold=True, color="1E6B35")
    fill_no = PatternFill("solid", fgColor="FFF2F2")
    font_no = Font(name="Calibri", size=10, bold=False, color="9C0006")
    font_data = Font(name="Calibri", size=10, color="1F2937")
    font_data_bold = Font(name="Calibri", size=10, bold=True, color="1F2937")

    last_col_letter = "AC"  # 29 columns (A..AC)

    # Row 1: Company Title
    ws.merge_cells(f"A1:{last_col_letter}1")
    c1 = ws["A1"]
    c1.value = "CHIP MONG FOODS AND BEVERAGES CO., LTD"
    c1.font = Font(name="Calibri", size=15, bold=True, color=WHITE)
    c1.fill = fill_navy
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    # Row 2: Report Subtitle
    ws.merge_cells(f"A2:{last_col_letter}2")
    c2 = ws["A2"]
    c2.value = f"CMFB CALENDAR 2027 — TELEGRAM vs. MASTER OUTLET MATCHING ({int(gps_boundary_m)}m GPS BOUNDARY)"
    c2.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
    c2.fill = fill_blue
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 24

    # Row 3: Rule Strip
    ws.merge_cells(f"A3:{last_col_letter}3")
    c3 = ws["A3"]
    c3.value = (
        f"Matching Rule: Outlet Name | Phone Number | Latitude & Longtitude (Boundary <= {int(gps_boundary_m)}m) "
        "| PRO_Name | DIS_Name   |   Source: output_by_region.zip (R1–R8 Master Outlets)"
    )
    c3.font = Font(name="Calibri", size=10, bold=True, italic=True, color=DARK_NAVY)
    c3.fill = fill_light_blue
    c3.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[3].height = 20

    # Compute data range for live KPI formulas
    data_start_row = 9
    data_end_row = max(data_start_row, data_start_row + len(match_results) - 1)

    # Rows 4–5: Executive KPI Cards (2-column cards across A..R)
    ws.row_dimensions[4].height = 20
    ws.row_dimensions[5].height = 26
    kpi_cards = [
        ("A", "B", "Master Outlets (Target)", total_master_outlets, "#,##0", DARK_NAVY),
        ("C", "D", "Telegram Deployed", f"=COUNTA(D{data_start_row}:D{data_end_row})", "#,##0", CHIP_MONG_BLUE),
        ("E", "F", "Matched Master", f'=COUNTIF(L{data_start_row}:L{data_end_row},"Matched")', "#,##0", "1E6B35"),
        ("G", "H", "Unmatched", f'=COUNTIF(L{data_start_row}:L{data_end_row},"Unmatched")', "#,##0", "C00000"),
        ("I", "J", "Match Rate (%)", "=IFERROR(E5/C5,0)", "0.0%", DARK_NAVY),
        ("K", "L", f"GPS <= {int(gps_boundary_m)}m", f'=COUNTIF(N{data_start_row}:N{data_end_row},"Yes")', "#,##0", "217346"),
        ("M", "N", "Phone Match", f'=COUNTIF(O{data_start_row}:O{data_end_row},"Yes")', "#,##0", "217346"),
        ("O", "P", "Name Match", f'=COUNTIF(P{data_start_row}:P{data_end_row},"Yes")', "#,##0", "217346"),
        ("Q", "R", "PRO / DIS Match", f'=COUNTIF(Q{data_start_row}:Q{data_end_row},"Yes")', "#,##0", "217346"),
    ]
    for col_start, col_end, label, formula_or_val, num_fmt, val_color in kpi_cards:
        ws.merge_cells(f"{col_start}4:{col_end}4")
        ws.merge_cells(f"{col_start}5:{col_end}5")
        lbl_cell = ws[f"{col_start}4"]
        lbl_cell.value = label
        lbl_cell.font = Font(name="Calibri", size=9, bold=True, color=DARK_NAVY)
        lbl_cell.fill = fill_kpi_label
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center")

        val_cell = ws[f"{col_start}5"]
        val_cell.value = formula_or_val
        val_cell.font = Font(name="Calibri", size=13, bold=True, color=val_color)
        val_cell.fill = fill_kpi_val
        val_cell.number_format = num_fmt
        val_cell.alignment = Alignment(horizontal="center", vertical="center")

        for col_let in (col_start, col_end):
            ws[f"{col_let}4"].border = thin_border
            ws[f"{col_let}5"].border = thin_border

    # Row 6: Spacer
    ws.row_dimensions[6].height = 8

    # Row 7: Section Group Headers
    ws.row_dimensions[7].height = 24
    group_headers = [
        ("A7:K7", "TELEGRAM REPORT (USER SENT + PIN LOCATION)", fill_blue),
        ("L7:R7", f"MATCHING RESULT (RULE CHECK — {int(gps_boundary_m)}m BOUNDARY)", fill_navy),
        ("S7:AC7", "MASTER OUTLET REFERENCE (TARGET CALENDAR LIST)", fill_green_hdr),
    ]
    for rng, title, gfill in group_headers:
        ws.merge_cells(rng)
        top_left = ws[rng.split(":")[0]]
        top_left.value = title
        top_left.font = Font(name="Calibri", size=11, bold=True, color=WHITE)
        top_left.fill = gfill
        top_left.alignment = Alignment(horizontal="center", vertical="center")

    # Row 8: Column Headers
    ws.row_dimensions[8].height = 28
    columns = [
        # Telegram Report (1..11)
        ("No", 6, fill_blue),
        ("Region", 8, fill_blue),
        ("Dealer", 10, fill_blue),
        ("Outlet Name", 24, fill_blue),
        ("Phone Number", 16, fill_blue),
        ("Latitude", 13, fill_blue),
        ("Longtitude", 13, fill_blue),
        ("PRO_Name", 16, fill_blue),
        ("DIS_Name", 18, fill_blue),
        ("Image", 13, fill_blue),
        ("Sender", 22, fill_blue),
        # Matching Result (12..18)
        ("Match Status", 14, fill_navy),
        ("Distance (m)", 13, fill_navy),
        (f"GPS <= {int(gps_boundary_m)}m", 12, fill_navy),
        ("Phone Match", 13, fill_navy),
        ("Name Match", 12, fill_navy),
        ("PRO/DIS Match", 14, fill_navy),
        ("Matched Rule", 28, fill_navy),
        # Master Outlet Reference (19..29)
        ("Master Region", 13, fill_green_hdr),
        ("Master Dealer", 13, fill_green_hdr),
        ("Master Outlet Code", 17, fill_green_hdr),
        ("Master Outlet Name", 24, fill_green_hdr),
        ("Master Phone Number", 18, fill_green_hdr),
        ("Master Latitude", 14, fill_green_hdr),
        ("Master Longtitude", 15, fill_green_hdr),
        ("Master Status", 17, fill_green_hdr),
        ("Master PRO_Name", 17, fill_green_hdr),
        ("Master DIS_Name", 18, fill_green_hdr),
        ("Master COM_Name", 18, fill_green_hdr),
    ]

    for col_idx, (hdr_text, width, hfill) in enumerate(columns, start=1):
        cell = ws.cell(8, col_idx, hdr_text)
        cell.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
        cell.fill = hfill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = med_navy_border
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # Row 9+: Data Rows
    for idx, res in enumerate(match_results):
        r = data_start_row + idx
        ws.row_dimensions[r].height = 20
        row_fill = fill_zebra if idx % 2 == 1 else fill_white

        rep = res.report
        m = res.master

        values = [
            f'=IF(D{r}<>"",ROW()-8,"")',         # 1: No
            rep.region,                           # 2: Region
            rep.dealer,                           # 3: Dealer
            rep.outlet_name,                      # 4: Outlet Name
            rep.phone,                            # 5: Phone Number
            rep.latitude,                         # 6: Latitude
            rep.longitude,                        # 7: Longtitude
            rep.province,                         # 8: PRO_Name
            rep.district,                         # 9: DIS_Name
            None,                                 # 10: Image (hyperlink set below)
            rep.sender_name,                      # 11: Sender
            res.match_status,                     # 12: Match Status
            res.distance_m,                       # 13: Distance (m)
            "Yes" if res.gps_within_boundary else "No",  # 14: GPS <= 30m
            "Yes" if res.phone_match else "No",          # 15: Phone Match
            "Yes" if res.name_match else "No",           # 16: Name Match
            "Yes" if res.pro_dis_match else "No",        # 17: PRO/DIS Match
            res.matched_rule,                            # 18: Matched Rule
            m.region if m else "",                       # 19: Master Region
            m.dealer if m else "",                       # 20: Master Dealer
            m.outlet_code if m else "",                  # 21: Master Outlet Code
            m.outlet_name if m else "",                  # 22: Master Outlet Name
            m.phone_number if m else "",                 # 23: Master Phone Number
            m.latitude if m else None,                   # 24: Master Latitude
            m.longitude if m else None,                  # 25: Master Longtitude
            m.status if m else "",                       # 26: Master Status
            m.pro_name if m else "",                     # 27: Master PRO_Name
            m.dis_name if m else "",                     # 28: Master DIS_Name
            m.com_name if m else "",                     # 29: Master COM_Name
        ]

        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(r, col_idx, val)
            cell.border = thin_border
            cell.fill = row_fill
            cell.font = font_data

            if col_idx in (1, 2, 3, 12, 14, 15, 16, 17, 19, 20, 21):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in (6, 7, 24, 25):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if val is not None:
                    cell.number_format = "0.000000"
            elif col_idx == 13:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if val is not None:
                    cell.number_format = "0.0"
                    cell.font = font_matched if val <= gps_boundary_m else font_unmatched
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

            # Special badge styling
            if col_idx == 12:
                cell.fill = fill_matched if res.matched else fill_unmatched
                cell.font = font_matched if res.matched else font_unmatched
            elif col_idx in (14, 15, 16, 17):
                is_yes = (val == "Yes")
                cell.fill = fill_yes if is_yes else fill_no
                cell.font = font_yes if is_yes else font_no
            elif col_idx == 18:
                cell.font = font_data_bold if res.matched else font_unmatched

        # Col 10: Clickable Telegram Image link
        img_cell = ws.cell(r, 10)
        link = rep.telegram_link
        if link:
            set_clickable_link(img_cell, link, "Open Image")
            img_cell.fill = row_fill
            img_cell.border = thin_border

    ws.freeze_panes = "E9"
    ws.auto_filter.ref = f"A8:{last_col_letter}{data_end_row}"


def export_calendar_workbook(
    template_path: Path,
    output_path: Path,
    reports: Sequence[CalendarReport] | None = None,
    location_all_path: Path | None = None,
    *,
    merge_existing: bool = False,
    export_from: str | None = None,
    export_to: str | None = None,
    master_outlets_dir: Path | None = None,
    gps_boundary_m: float = DEFAULT_GPS_BOUNDARY_METERS,
) -> Path:
    """Create or update the Calendar Tracking workbook with full formulas,

    Performance by District design, and deployed report records.
    When `merge_existing=True`, preserves month-to-date reports from previously
    generated workbooks and deduplicates duplicate outlets.
    """
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.load_workbook(template_path)

    # 1. Update Calendar(R1-R8) sheet formulas
    if "Calendar(R1-R8)" in wb.sheetnames:
        setup_calendar_sheet(wb["Calendar(R1-R8)"])

    # 2. Design Performance by District sheet
    if "Performance by District" in wb.sheetnames:
        idx = wb.sheetnames.index("Performance by District")
        wb.remove(wb["Performance by District"])
        perf_ws = wb.create_sheet("Performance by District", index=idx)
    else:
        perf_ws = wb.create_sheet("Performance by District")
    setup_performance_by_district_sheet(perf_ws, location_all_path=location_all_path)

    # 3. Determine final reports to populate
    final_reports: list[CalendarReport] | None = None
    if reports is not None:
        combined: list[CalendarReport] = list(reports)
        # Check if existing reports can be merged to preserve cross-month / MTD totals
        if merge_existing:
            sources_to_check: list[Path] = []
            if output_path.is_file():
                sources_to_check.append(output_path)
            canonical = output_path.parent / "CMFB_Calendar_2027_Tracking.xlsx"
            if canonical not in sources_to_check and canonical.is_file():
                sources_to_check.append(canonical)
            for sibling in sorted(output_path.parent.glob("CMFB Calendar 2027 Tracking in *.xlsx")):
                if sibling not in sources_to_check and sibling.is_file() and not sibling.name.startswith("~$"):
                    sources_to_check.append(sibling)
            root_canonical = ROOT / "exports" / "CMFB_Calendar_2027_Tracking.xlsx"
            if root_canonical not in sources_to_check and root_canonical.is_file():
                sources_to_check.append(root_canonical)

            # Freshly scraped reports must take precedence over old saved rows
            fresh_msg_ids = {
                int(rep.message_id)
                for rep in reports
                if rep.message_id
            }
            fresh_outlet_keys = {
                (rep.outlet_name.casefold(), rep.submitted_at.date() if rep.submitted_at else None)
                for rep in reports
                if rep.outlet_name
            }

            seen_existing_keys: set[tuple] = set()
            for src in sources_to_check:
                for rep in load_calendar_reports_from_workbook(src):
                    rep_date = rep.submitted_at.date() if rep.submitted_at else None
                    if rep.message_id and int(rep.message_id) in fresh_msg_ids:
                        continue
                    if rep.outlet_name and (rep.outlet_name.casefold(), rep_date) in fresh_outlet_keys:
                        continue
                    k = (rep.message_id, rep.dealer, rep.outlet_name, str(rep.submitted_at))
                    if k not in seen_existing_keys:
                        seen_existing_keys.add(k)
                        combined.append(rep)

        # Filter by export date range if specified
        if export_from or export_to:
            filtered: list[CalendarReport] = []
            d_from = date.fromisoformat(export_from) if export_from else None
            d_to = date.fromisoformat(export_to) if export_to else None
            for rep in combined:
                if rep.submitted_at:
                    rep_date = rep.submitted_at.date()
                    if d_from and rep_date < d_from:
                        continue
                    if d_to and rep_date > d_to:
                        continue
                filtered.append(rep)
            combined = filtered

        final_reports = deduplicate_calendar_reports(combined)

    # 4. Populate Deployed_Telegram
    if "Deployed_Telegram" in wb.sheetnames:
        ws_dep = wb["Deployed_Telegram"]
        setup_deployed_telegram_headers(ws_dep)
        if final_reports is not None:
            populate_deployed_telegram(ws_dep, final_reports)
        else:
            # Even with no reports, ensure Row 1 upper total is styled
            ws_dep.row_dimensions[1].height = 24
            c_tot = ws_dep.cell(1, 20, "Total")
            c_tot.fill = PatternFill("solid", fgColor="FFC000")
            c_tot.font = Font(name="Calibri", size=11, bold=True, color="000000")
            c_tot.alignment = Alignment(horizontal="center", vertical="center")
            c_tot.border = Border(left=BORDER_THIN, right=BORDER_THIN, top=BORDER_THIN, bottom=BORDER_THIN)

            c_u1 = ws_dep.cell(1, 21)
            c_u1.value = f"=SUBTOTAL(9,U3:U{max(ws_dep.max_row, 2719)})"
            c_u1.font = Font(name="Calibri", size=11, bold=True, color="000000")
            c_u1.number_format = "#,##0"
            c_u1.alignment = Alignment(horizontal="right", vertical="center")
            c_u1.border = Border(left=BORDER_THIN, right=BORDER_THIN, top=BORDER_THIN, bottom=BORDER_THIN)

            # Ensure row formulas for clean template rows 3..2719
            for r in range(3, max(ws_dep.max_row, 2719) + 1):
                ws_dep.cell(r, 1, f'=IF(B{r}<>"",ROW()-2,"")')
                ws_dep.cell(r, 19, f'=IF($O{r}="","",TEXT($O{r},"dd"))')
                ws_dep.cell(r, 20, f'=IF($O{r}="","",TEXT($O{r},"mmm"))')

            ws_dep.auto_filter.ref = f"A2:U{max(ws_dep.max_row, 2719)}"

    # 5. Design and populate 'Matching Outlet' sheet (Telegram vs Master Outlet, 30m GPS boundary)
    master_index = default_master_outlet_index(master_outlets_dir)
    match_results = master_index.match_reports(
        final_reports or [], gps_boundary_m=gps_boundary_m
    )
    if "Matching Outlet" in wb.sheetnames:
        m_idx = wb.sheetnames.index("Matching Outlet")
        wb.remove(wb["Matching Outlet"])
        match_ws = wb.create_sheet("Matching Outlet", index=m_idx)
    else:
        insert_idx = (
            wb.sheetnames.index("Performance by District") + 1
            if "Performance by District" in wb.sheetnames
            else len(wb.sheetnames)
        )
        match_ws = wb.create_sheet("Matching Outlet", index=insert_idx)
    setup_matching_outlet_sheet(
        match_ws,
        match_results=match_results,
        total_master_outlets=master_index.total_count,
        gps_boundary_m=gps_boundary_m,
    )

    return _save_with_excel_lock_fallback(wb, output_path)


def _save_with_excel_lock_fallback(wb: openpyxl.Workbook, output: Path) -> Path:
    """Save to the requested path, or a unique refresh path if Excel locks it."""
    try:
        wb.save(output)
        return output
    except PermissionError:
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback = output.with_name(f"{output.stem}_REFRESH_{stamp}{output.suffix}")
        counter = 2
        while fallback.exists():
            fallback = output.with_name(f"{output.stem}_REFRESH_{stamp}_{counter}{output.suffix}")
            counter += 1
        wb.save(fallback)
        print(f"⚠️ TARGET WORKBOOK WAS OPEN IN EXCEL: Saved copy as {fallback.name}")
        return fallback
