"""Excel workbook exporter for CMFB Parasol 2027 Tracking.

Populates Deployed_Telegram, _Banner_Formula_Data, and refreshes the summary
sheets matching the exact template layout and formulas.
"""
from __future__ import annotations

import os
import shutil
from datetime import date, datetime
from pathlib import Path
from typing import Sequence

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .parasol_parser import PARASOL_BRANDS, ParasolReport, deduplicate_parasol_reports

ROOT = Path(__file__).resolve().parent.parent

DEPLOYED_HEADERS = [
    "No", "Region", "Dealer", "Outlet Name", "Outlet Type", "Phone",
    "POSM", "PROGRAM", "Latitude", "Longitude", "Image", "Province",
    "District", "Has", "Message date", "Message ID", "Sender", "Raw",
    "Day", "Month", "Total Parasol",
]

THIN_SIDE = Side(border_style="thin", color="D3D3D3")
DATA_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
TOP_BORDER = Border(top=THIN_SIDE)

LINK_FONT = Font(name="Calibri", size=11, color="0563C1", underline="single")
LINK_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
RED_FILL = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")


def _save_with_excel_lock_fallback(wb: openpyxl.Workbook, output: Path) -> Path:
    """Save workbook safely handling Windows file lock when workbook is open in Excel."""
    output.parent.mkdir(parents=True, exist_ok=True)
    temp_target = output.with_name(f"{output.stem}.tmp_{os.getpid()}_{datetime.now().strftime('%H%M%S')}{output.suffix}")
    wb.save(temp_target)

    try:
        if output.exists():
            try:
                os.replace(temp_target, output)
            except (PermissionError, OSError):
                shutil.copy2(temp_target, output)
                try:
                    temp_target.unlink(missing_ok=True)
                except Exception:
                    pass
        else:
            temp_target.rename(output)
        return output
    except (PermissionError, OSError) as exc:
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


def populate_deployed_telegram(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    reports: Sequence[ParasolReport],
) -> int:
    """Populate Deployed_Telegram sheet rows with Parasol reports."""
    # Ensure header in row 2
    for col_idx, header in enumerate(DEPLOYED_HEADERS, start=1):
        ws.cell(2, col_idx, header)

    # Clear old data rows beyond new reports
    max_r = ws.max_row
    keep_rows = 2 + len(reports) if reports else 3
    if max_r > keep_rows:
        ws.delete_rows(keep_rows + 1, max_r - keep_rows)
    if not reports:
        for row in ws.iter_rows(min_row=3, max_row=3, max_col=21):
            for cell in row:
                cell.value = None
                cell.hyperlink = None

    last_row = 2 + len(reports) if reports else 3

    # Row 1 upper totals
    ws.cell(1, 19, "Total")
    ws.cell(1, 20, "Total")
    ws.cell(1, 21, f"=SUBTOTAL(9,U3:U{last_row})")

    for i, rep in enumerate(reports, start=1):
        r = 2 + i
        # A: No formula
        ws.cell(r, 1, f'=IF(B{r}<>"",ROW()-2,"")')
        # B: Region
        ws.cell(r, 2, rep.region)
        # C: Dealer
        ws.cell(r, 3, rep.dealer)
        # D: Outlet Name
        ws.cell(r, 4, rep.outlet_name)
        # E: Outlet Type
        ws.cell(r, 5, rep.outlet_type)
        # F: Phone
        ws.cell(r, 6, rep.phone)
        # G: POSM
        ws.cell(r, 7, rep.posm)
        # H: PROGRAM
        ws.cell(r, 8, rep.program)
        # I: Latitude
        ws.cell(r, 9, rep.latitude if rep.latitude is not None else "")
        # J: Longitude
        ws.cell(r, 10, rep.longitude if rep.longitude is not None else "")

        # K: Image (Hyperlink)
        img_cell = ws.cell(r, 11)
        if rep.image:
            img_cell.value = "Open Image"
            img_cell.hyperlink = rep.image
            img_cell.font = LINK_FONT
            img_cell.fill = LINK_FILL
        else:
            img_cell.value = ""

        # L: Province
        ws.cell(r, 12, rep.province)
        # M: District
        ws.cell(r, 13, rep.district)
        # N: Has
        ws.cell(r, 14, rep.has)
        # O: Message date
        ws.cell(r, 15, rep.message_date)
        # P: Message ID
        ws.cell(r, 16, rep.message_id)
        # Q: Sender
        ws.cell(r, 17, rep.sender)
        # R: Raw
        ws.cell(r, 18, rep.raw)
        # S: Day formula
        ws.cell(r, 19, f'=IF($O{r}="","",TEXT($O{r},"dd"))')
        # T: Month formula
        ws.cell(r, 20, f'=IF($O{r}="","",TEXT($O{r},"mmm"))')
        # U: Total Parasol quantity
        ws.cell(r, 21, rep.total_parasol)

        # Style alignment
        ws.cell(r, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 2).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 3).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 5).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 9).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(r, 10).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(r, 11).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 14).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 19).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 20).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 21).alignment = Alignment(horizontal="center", vertical="center")

    return last_row


def populate_formula_brand_data(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    reports: Sequence[ParasolReport],
) -> None:
    """Populate _Banner_Formula_Data sheet with brand matrix for the 15 brands."""
    bfd_headers = ["Key", "Dealer", "Message ID"] + PARASOL_BRANDS
    for col_idx, h in enumerate(bfd_headers, start=1):
        ws.cell(1, col_idx, h)

    # Clear old data
    max_r = ws.max_row
    keep_rows = 1 + len(reports) if reports else 2
    if max_r > keep_rows:
        ws.delete_rows(keep_rows + 1, max_r - keep_rows)
    if not reports:
        for row in ws.iter_rows(min_row=2, max_row=2, max_col=len(bfd_headers)):
            for cell in row:
                cell.value = None

    for i, rep in enumerate(reports, start=1):
        r = 1 + i
        ws.cell(r, 1, rep.key)
        ws.cell(r, 2, rep.dealer)
        ws.cell(r, 3, rep.message_id)
        for b_idx, brand in enumerate(PARASOL_BRANDS, start=4):
            ws.cell(r, b_idx, rep.brand_counts.get(brand, 0))


def _extract_report_date(rep: ParasolReport) -> date | None:
    """Parse YYYY-MM-DD date from ParasolReport.message_date."""
    if not rep.message_date:
        return None
    text = str(rep.message_date).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(text[:19], fmt).date()
        except ValueError:
            pass
    try:
        return date.fromisoformat(text[:10])
    except ValueError:
        return None


def _safe_float(val: object) -> float | None:
    if val is None or val == "":
        return None
    try:
        return float(val)
    except (TypeError, ValueError):
        return None


def _safe_int(val: object, default: int = 0) -> int:
    if val is None or val == "":
        return default
    try:
        return int(float(val))
    except (TypeError, ValueError):
        return default


def load_parasol_reports_from_workbook(workbook_path: Path) -> list[ParasolReport]:
    """Load previously exported ParasolReport rows from Deployed_Telegram + _Banner_Formula_Data."""
    if not workbook_path.is_file():
        return []
    wb = openpyxl.load_workbook(workbook_path, read_only=True, data_only=False)
    try:
        if "Deployed_Telegram" not in wb.sheetnames:
            return []

        # 1. Read brand matrix from _Banner_Formula_Data keyed by Dealer|MessageID
        brand_map: dict[str, dict[str, int]] = {}
        if "_Banner_Formula_Data" in wb.sheetnames:
            ws_bfd = wb["_Banner_Formula_Data"]
            for row_vals in ws_bfd.iter_rows(min_row=2, values_only=True):
                if not row_vals or not row_vals[0]:
                    continue
                key = str(row_vals[0]).strip()
                counts: dict[str, int] = {}
                for idx, brand in enumerate(PARASOL_BRANDS, start=3):
                    val = row_vals[idx] if idx < len(row_vals) else 0
                    counts[brand] = _safe_int(val, 0)
                brand_map[key] = counts

        # 2. Read Deployed_Telegram rows (starting at row 3)
        ws_dep = wb["Deployed_Telegram"]
        loaded: list[ParasolReport] = []
        for row_cells in ws_dep.iter_rows(min_row=3, max_col=21):
            region = str(row_cells[1].value or "").strip()
            dealer = str(row_cells[2].value or "").strip()
            outlet_name = str(row_cells[3].value or "").strip()
            if not dealer and not outlet_name:
                continue

            outlet_type = str(row_cells[4].value or "Other Outlet").strip() or "Other Outlet"
            phone = str(row_cells[5].value or "").strip()
            posm = str(row_cells[6].value or "").strip()
            program = str(row_cells[7].value or "").strip()
            lat = _safe_float(row_cells[8].value)
            lon = _safe_float(row_cells[9].value)

            img_cell = row_cells[10]
            image = ""
            if getattr(img_cell, "hyperlink", None) and getattr(img_cell.hyperlink, "target", None):
                image = str(img_cell.hyperlink.target)
            elif isinstance(img_cell.value, str) and img_cell.value.startswith("=HYPERLINK("):
                parts = img_cell.value.split('"')
                if len(parts) >= 2:
                    image = parts[1]

            province = str(row_cells[11].value or "").strip()
            district = str(row_cells[12].value or "").strip()
            has_val = str(row_cells[13].value or "Yes").strip()
            msg_date_raw = row_cells[14].value
            if isinstance(msg_date_raw, datetime):
                msg_date_str = msg_date_raw.strftime("%Y-%m-%d %H:%M:%S")
            else:
                msg_date_str = str(msg_date_raw or "").strip()

            msg_id_raw = row_cells[15].value
            try:
                msg_id: int | str = int(msg_id_raw) if msg_id_raw is not None and str(msg_id_raw).isdigit() else (msg_id_raw or 0)
            except Exception:
                msg_id = msg_id_raw or 0

            sender = str(row_cells[16].value or "").strip()
            raw = str(row_cells[17].value or "").strip()
            total_parasol = _safe_int(row_cells[20].value, 1)

            rep = ParasolReport(
                region=region,
                dealer=dealer,
                outlet_name=outlet_name,
                outlet_type=outlet_type,
                phone=phone,
                posm=posm,
                program=program,
                latitude=lat,
                longitude=lon,
                image=image,
                province=province,
                district=district,
                has=has_val,
                message_date=msg_date_str,
                message_id=msg_id,
                sender=sender,
                raw=raw,
                total_parasol=total_parasol,
            )
            dt = _extract_report_date(rep)
            if dt is not None:
                rep.day = dt.strftime("%d")
                rep.month = dt.strftime("%b")
            rep.brand_counts = brand_map.get(rep.key, {b: 0 for b in PARASOL_BRANDS})
            loaded.append(rep)
        return loaded
    finally:
        wb.close()


def export_parasol_workbook(
    template_path: Path,
    output_path: Path,
    reports: Sequence[ParasolReport],
    date_from: str = "",
    date_to: str = "",
    report_month: str = "",
    *,
    merge_existing: bool = False,
    export_from: str = "",
    export_to: str = "",
) -> Path:
    """Export complete CMFB Parasol Tracking workbook using the template.

    When ``merge_existing=True`` (used in single_day mode), preserves
    month-to-date reports from previously exported workbooks, deduplicates
    outlets, and filters to ``[export_from, export_to]``. If no export
    bounds are supplied, ``date_from`` and ``date_to`` bound the output.
    """
    if not template_path.exists():
        raise FileNotFoundError(f"Parasol template workbook not found at: {template_path.resolve()}")

    final_reports: list[ParasolReport] = list(reports)
    if merge_existing:
        sources_to_check: list[Path] = []
        if output_path.is_file():
            sources_to_check.append(output_path)
        if report_month:
            monthly_local = output_path.parent / f"CMFB_Parasol_2027_Tracking in {report_month}.xlsx"
            if monthly_local not in sources_to_check and monthly_local.is_file():
                sources_to_check.append(monthly_local)
        canonical_local = output_path.parent / "CMFB_Parasol_2027_Tracking.xlsx"
        if canonical_local not in sources_to_check and canonical_local.is_file():
            sources_to_check.append(canonical_local)

        fresh_keys = {r.key for r in reports if r.message_id}
        seen_existing_keys: set[str] = set()
        for src in sources_to_check:
            for prev in load_parasol_reports_from_workbook(src):
                if prev.key in fresh_keys or prev.key in seen_existing_keys:
                    continue
                seen_existing_keys.add(prev.key)
                final_reports.append(prev)

    eff_from = export_from or date_from
    eff_to = export_to or date_to
    if eff_from or eff_to:
        d_from = date.fromisoformat(eff_from) if eff_from else None
        d_to = date.fromisoformat(eff_to) if eff_to else None
        if d_from and d_to and d_from > d_to:
            raise ValueError("Export start date cannot be after end date.")
        filtered: list[ParasolReport] = []
        for rep in final_reports:
            rep_d = _extract_report_date(rep)
            if rep_d is None:
                continue
            if d_from and rep_d < d_from:
                continue
            if d_to and rep_d > d_to:
                continue
            filtered.append(rep)
        final_reports = filtered

    final_reports.sort(key=lambda r: (str(r.message_date), str(r.dealer), str(r.message_id)))
    final_reports = deduplicate_parasol_reports(final_reports)

    wb = openpyxl.load_workbook(template_path, data_only=False)

    # 1. Populate Deployed_Telegram
    if "Deployed_Telegram" not in wb.sheetnames:
        wb.create_sheet("Deployed_Telegram")
    ws_dep = wb["Deployed_Telegram"]
    last_row = populate_deployed_telegram(ws_dep, final_reports)

    # 2. Populate _Banner_Formula_Data
    if "_Banner_Formula_Data" not in wb.sheetnames:
        wb.create_sheet("_Banner_Formula_Data")
    ws_bfd = wb["_Banner_Formula_Data"]
    populate_formula_brand_data(ws_bfd, final_reports)

    header_from = export_from or date_from
    header_to = export_to or date_to

    # 3. Update Calendar/Parasol summary sheet header
    cal_sheet_name = "Calendar(R1-R8)" if "Calendar(R1-R8)" in wb.sheetnames else ("Parasol(R1-R8)" if "Parasol(R1-R8)" in wb.sheetnames else None)
    if cal_sheet_name:
        ws_cal = wb[cal_sheet_name]
        ws_cal.cell(3, 2, "CMFB Parasol 2027 Tracking")
        if header_from and header_to:
            try:
                df = datetime.strptime(header_from, "%Y-%m-%d").strftime("%d/%m/%Y")
                dt = datetime.strptime(header_to, "%Y-%m-%d").strftime("%d/%m/%Y")
                ws_cal.cell(4, 3, f"From {df} ==> {dt}")
            except Exception:
                pass

    # 4. Update Performance by District sheet header
    if "Performance by District" in wb.sheetnames:
        ws_dist = wb["Performance by District"]
        ws_dist.cell(2, 1, "CMFB Parasol 2027 Tracking — Performance by District")
        if header_from and header_to:
            try:
                df = datetime.strptime(header_from, "%Y-%m-%d").strftime("%d/%m/%Y")
                dt = datetime.strptime(header_to, "%Y-%m-%d").strftime("%d/%m/%Y")
                ws_dist.cell(3, 1, f"DATE: From {df} To {dt}")
            except Exception:
                pass

    # Save safely
    exported = _save_with_excel_lock_fallback(wb, output_path)
    wb.close()
    return exported
