"""Excel workbook exporter for CMFB Cooler Box 22L Tracking (POSM to Outlet Wedding).

Uses the exact same workbook structure and live Excel formulas as
CMFB_Parasol_2027_Tracking (templates/Template_Parasol_Tracking.xlsx), with
Cooler Box 22L quantities in Deployed_Telegram column U and Wedding/POSM
detail columns (DMS Code, Wedding Book, Beer, Water, Soft Drink, Topic,
Telegram ID) in columns V–AB.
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

from .cooler_box_parser import (
    CoolerBoxReport,
    deduplicate_cooler_box_reports,
    infer_region_dealer,
)

DEPLOYED_HEADERS = [
    "No",
    "Region",
    "Dealer",
    "Outlet Name",
    "Outlet Type",
    "Phone",
    "POSM",
    "PROGRAM",
    "Latitude",
    "Longitude",
    "Image",
    "Province",
    "District",
    "Has",
    "Message date",
    "Message ID",
    "Sender",
    "Raw",
    "Day",
    "Month",
    "Total Cooler Box 22L",
    "DMS Code",
    "Wedding Book",
    "Beer (Ctns)",
    "Water (Ctns)",
    "Soft Drink (Ctns)",
    "Topic",
    "Telegram ID",
]

LINK_FONT = Font(name="Calibri", size=11, color="0563C1", underline="single")
LINK_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
EXTRA_HDR_FILL = PatternFill(start_color="2F75B5", end_color="2F75B5", fill_type="solid")
EXTRA_HDR_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
THIN_SIDE = Side(border_style="thin", color="D3D3D3")
DATA_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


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
        print(f"WARNING: Target workbook is locked by Excel: {output.name}. Saved to fallback: {fallback.name}")
        return fallback


def _extract_report_date(rep: CoolerBoxReport) -> date | None:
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


def populate_deployed_telegram(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    reports: Sequence[CoolerBoxReport],
) -> int:
    """Populate Deployed_Telegram matching Template_Parasol_Tracking + Wedding columns."""
    for col_idx, header in enumerate(DEPLOYED_HEADERS, start=1):
        cell = ws.cell(2, col_idx, header)
        if col_idx > 21:
            cell.fill = EXTRA_HDR_FILL
            cell.font = EXTRA_HDR_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = DATA_BORDER

    max_r = ws.max_row
    keep_rows = 2 + len(reports) if reports else 3
    if max_r > keep_rows:
        ws.delete_rows(keep_rows + 1, max_r - keep_rows)
    if not reports:
        for row in ws.iter_rows(min_row=3, max_row=3, max_col=len(DEPLOYED_HEADERS)):
            for cell in row:
                cell.value = None
                cell.hyperlink = None

    last_row = 2 + len(reports) if reports else 3

    # Row 1 upper totals
    ws.cell(1, 19, "Total")
    ws.cell(1, 20, "Total")
    ws.cell(1, 21, f"=SUBTOTAL(9,U3:U{last_row})")
    ws.cell(1, 23, f"=SUBTOTAL(9,W3:W{last_row})")
    ws.cell(1, 24, f"=SUBTOTAL(9,X3:X{last_row})")
    ws.cell(1, 25, f"=SUBTOTAL(9,Y3:Y{last_row})")
    ws.cell(1, 26, f"=SUBTOTAL(9,Z3:Z{last_row})")

    for i, rep in enumerate(reports, start=1):
        r = 2 + i
        ws.cell(r, 1, f'=IF(B{r}<>"",ROW()-2,"")')
        ws.cell(r, 2, rep.region)
        ws.cell(r, 3, rep.dealer)
        ws.cell(r, 4, rep.outlet_name)
        ws.cell(r, 5, rep.outlet_type)
        ws.cell(r, 6, rep.phone)
        ws.cell(r, 7, rep.posm)
        ws.cell(r, 8, rep.program)
        ws.cell(r, 9, rep.latitude if rep.latitude is not None else "")
        ws.cell(r, 10, rep.longitude if rep.longitude is not None else "")

        img_cell = ws.cell(r, 11)
        if rep.image:
            img_cell.value = "Open Image"
            img_cell.hyperlink = rep.image
            img_cell.font = LINK_FONT
            img_cell.fill = LINK_FILL
        else:
            img_cell.value = ""
            img_cell.hyperlink = None

        ws.cell(r, 12, rep.province)
        ws.cell(r, 13, rep.district)
        ws.cell(r, 14, rep.has)
        ws.cell(r, 15, rep.message_date)
        ws.cell(r, 16, rep.message_id)
        ws.cell(r, 17, rep.sender)
        ws.cell(r, 18, rep.raw)
        ws.cell(r, 19, f'=IF($O{r}="","",TEXT($O{r},"dd"))')
        ws.cell(r, 20, f'=IF($O{r}="","",TEXT($O{r},"mmm"))')
        ws.cell(r, 21, rep.total_cooler_box)
        ws.cell(r, 22, rep.dms_code)
        ws.cell(r, 23, rep.wedding_book)
        ws.cell(r, 24, rep.beer_ctns)
        ws.cell(r, 25, rep.water_ctns)
        ws.cell(r, 26, rep.soft_drink_ctns)
        ws.cell(r, 27, rep.topic_name)
        tg_cell = ws.cell(r, 28, rep.telegram_id)
        if rep.telegram_id:
            tg_cell.number_format = "@"

        for col in (1, 2, 3, 5, 11, 14, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28):
            ws.cell(r, col).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 9).alignment = Alignment(horizontal="right", vertical="center")
        ws.cell(r, 10).alignment = Alignment(horizontal="right", vertical="center")

    extra_widths = {21: 20, 22: 14, 23: 14, 24: 13, 25: 13, 26: 16, 27: 14, 28: 16}
    for col, width in extra_widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.auto_filter.ref = f"A2:AB{last_row}"
    return last_row


def load_cooler_box_reports_from_workbook(workbook_path: Path) -> list[CoolerBoxReport]:
    """Load previously exported CoolerBoxReport rows from Deployed_Telegram."""
    if not workbook_path.is_file():
        return []
    wb = openpyxl.load_workbook(workbook_path, read_only=True, data_only=False)
    try:
        if "Deployed_Telegram" not in wb.sheetnames:
            return []
        ws_dep = wb["Deployed_Telegram"]
        loaded: list[CoolerBoxReport] = []
        for row_cells in ws_dep.iter_rows(min_row=3, max_col=len(DEPLOYED_HEADERS)):
            def val(idx: int) -> object:
                return row_cells[idx].value if idx < len(row_cells) else None

            raw_region = str(val(1) or "").strip()
            raw_dealer = str(val(2) or "").strip()
            outlet_name = str(val(3) or "").strip()
            if not raw_dealer and not outlet_name:
                continue

            sender = str(val(16) or "").strip()
            topic_name = str(val(26) or "").strip()
            region, dealer = infer_region_dealer(
                region_text=raw_region,
                dealer_text=raw_dealer,
                topic_name=topic_name,
                sender=sender,
            )

            img_cell = row_cells[10] if len(row_cells) > 10 else None
            image = ""
            if img_cell is not None:
                if getattr(img_cell, "hyperlink", None) and getattr(img_cell.hyperlink, "target", None):
                    image = str(img_cell.hyperlink.target)
                elif isinstance(img_cell.value, str) and img_cell.value.startswith("=HYPERLINK("):
                    parts = img_cell.value.split('"')
                    if len(parts) >= 2:
                        image = parts[1]

            msg_date_raw = val(14)
            msg_date_str = (
                msg_date_raw.strftime("%Y-%m-%d %H:%M:%S")
                if isinstance(msg_date_raw, datetime)
                else str(msg_date_raw or "").strip()
            )
            msg_id_raw = val(15)
            msg_id: int | str = (
                int(msg_id_raw)
                if msg_id_raw is not None and str(msg_id_raw).isdigit()
                else (msg_id_raw or 0)
            )

            rep = CoolerBoxReport(
                region=region,
                dealer=dealer,
                outlet_name=outlet_name,
                outlet_type=str(val(4) or "WS").strip() or "WS",
                phone=str(val(5) or "").strip(),
                posm=str(val(6) or "").strip(),
                program=str(val(7) or "Wedding").strip(),
                latitude=_safe_float(val(8)),
                longitude=_safe_float(val(9)),
                image=image,
                province=str(val(11) or "").strip(),
                district=str(val(12) or "").strip(),
                has=str(val(13) or "No GPS").strip(),
                message_date=msg_date_str,
                message_id=msg_id,
                sender=sender,
                telegram_id=_clean_id(val(27)),
                topic_name=topic_name,
                raw=str(val(17) or "").strip(),
                total_cooler_box=_safe_int(val(20), 0),
                dms_code=_clean_id(val(21)),
                wedding_book=_safe_int(val(22), 0),
                beer_ctns=_safe_int(val(23), 0),
                water_ctns=_safe_int(val(24), 0),
                soft_drink_ctns=_safe_int(val(25), 0),
                photo_count=1 if image else 0,
            )
            dt = _extract_report_date(rep)
            if dt is not None:
                rep.day = dt.strftime("%d")
                rep.month = dt.strftime("%b")
            loaded.append(rep)
        return loaded
    finally:
        wb.close()


def export_cooler_box_workbook(
    template_path: Path,
    output_path: Path,
    reports: Sequence[CoolerBoxReport],
    date_from: str = "",
    date_to: str = "",
    report_month: str = "",
    *,
    merge_existing: bool = False,
    export_from: str = "",
    export_to: str = "",
) -> Path:
    """Export CMFB Cooler Box 22L Tracking workbook based on Template_Parasol_Tracking.xlsx."""
    if not template_path.exists():
        raise FileNotFoundError(f"Template workbook not found at: {template_path.resolve()}")

    final_reports: list[CoolerBoxReport] = list(reports)
    if merge_existing:
        sources: list[Path] = []
        if output_path.is_file():
            sources.append(output_path)
        if report_month:
            monthly_local = output_path.parent / f"CMFB_Cooler_Box_22L_Tracking in {report_month}.xlsx"
            if monthly_local not in sources and monthly_local.is_file():
                sources.append(monthly_local)
        canonical_local = output_path.parent / "CMFB_Cooler_Box_22L_Tracking.xlsx"
        if canonical_local not in sources and canonical_local.is_file():
            sources.append(canonical_local)

        for src in sources:
            final_reports.extend(load_cooler_box_reports_from_workbook(src))

    # When merge_existing=True (e.g. scraping a single_day to append to MTD),
    # keep all existing rows from the report_month instead of filtering them out
    # with the single-day scrape window. Only apply date_from/date_to as a hard
    # filter when merge_existing=False or when export_from/export_to is explicit.
    if export_from or export_to:
        eff_from = export_from
        eff_to = export_to
    elif not merge_existing:
        eff_from = date_from
        eff_to = date_to
    elif report_month:
        try:
            year_num, month_num = (int(p) for p in report_month.strip().split("-")[:2])
            eff_from = date(year_num, month_num, 1).isoformat()
            eff_to = ""
        except ValueError:
            eff_from = ""
            eff_to = ""
    else:
        eff_from = ""
        eff_to = ""

    if eff_from or eff_to:
        d_from = date.fromisoformat(eff_from) if eff_from else None
        d_to = date.fromisoformat(eff_to) if eff_to else None
        if d_from and d_to and d_from > d_to:
            raise ValueError("Export start date cannot be after end date.")
        filtered: list[CoolerBoxReport] = []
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

    final_reports = deduplicate_cooler_box_reports(final_reports)
    final_reports.sort(key=lambda r: (str(r.message_date), str(r.dealer), str(r.message_id)))

    wb = openpyxl.load_workbook(template_path, data_only=False)

    if "Deployed_Telegram" not in wb.sheetnames:
        wb.create_sheet("Deployed_Telegram")
    populate_deployed_telegram(wb["Deployed_Telegram"], final_reports)

    # Clear template's Parasol _Banner_Formula_Data rows so no stale Parasol rows remain
    if "_Banner_Formula_Data" in wb.sheetnames:
        ws_bfd = wb["_Banner_Formula_Data"]
        if ws_bfd.max_row > 1:
            ws_bfd.delete_rows(2, ws_bfd.max_row - 1)

    parsed_dates = [d for d in (_extract_report_date(r) for r in final_reports) if d is not None]
    if merge_existing and not (export_from or export_to) and parsed_dates:
        header_from = min(parsed_dates).isoformat()
        header_to = max(parsed_dates).isoformat()
    else:
        header_from = eff_from or (min(parsed_dates).isoformat() if parsed_dates else "")
        header_to = eff_to or (max(parsed_dates).isoformat() if parsed_dates else "")

    # Rename & retitle main summary sheet (keeps all formulas intact!)
    summary_name = (
        "Calendar(R1-R8)"
        if "Calendar(R1-R8)" in wb.sheetnames
        else ("Cooler Box 22L(R1-R8)" if "Cooler Box 22L(R1-R8)" in wb.sheetnames else None)
    )
    if summary_name:
        ws_sum = wb[summary_name]
        ws_sum.title = "Cooler Box 22L(R1-R8)"
        ws_sum.cell(3, 2, "CMFB Cooler Box 22L Tracking (POSM to Outlet Wedding)")
        if header_from and header_to:
            df = datetime.strptime(header_from, "%Y-%m-%d").strftime("%d/%m/%Y")
            dt = datetime.strptime(header_to, "%Y-%m-%d").strftime("%d/%m/%Y")
            ws_sum.cell(4, 3, f"From {df} ==> {dt}")

    if "Performance by District" in wb.sheetnames:
        ws_dist = wb["Performance by District"]
        ws_dist.cell(2, 1, "CMFB Cooler Box 22L Tracking — Performance by District")
        if header_from and header_to:
            df = datetime.strptime(header_from, "%Y-%m-%d").strftime("%d/%m/%Y")
            dt = datetime.strptime(header_to, "%Y-%m-%d").strftime("%d/%m/%Y")
            ws_dist.cell(3, 1, f"DATE: From {df} To {dt}")

    exported = _save_with_excel_lock_fallback(wb, output_path)
    wb.close()
    return exported
