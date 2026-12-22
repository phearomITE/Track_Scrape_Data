"""Build the POSM usage summary from the reports in the export window."""

import re
from collections import Counter, defaultdict
from datetime import timedelta

from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

from .critical_location_exporter import (
    BLUE_HDR_FILL, FIRST_HDR_FILL, GRID_BORDER, HDR_WHITE_FONT, NAVY_FILL,
    NORMAL_HDR_FILL, SECOND_HDR_FILL, TITLE_FONT, ZEBRA_FILL,
)
from .critical_location_parser import _extract_fields
from .groups import EXPECTED_DEALERS
from .location_blocks import district_key

PRIORITIES = ("First Priority", "Second Priority", "Normal")
PARASOL_NAMES = {
    "parasol", "parasols", "paraaol", "parasoll", "panasol", "prasasol", "umbrella", "colaparasol",
    "ឆ័ត្រ", "ឆ័ត្រធំ", "ឆ័ត្រតូច", "ឆត្រ័", "ឆត្រ័ធំ", "ឆត្រធំ", "ឆ័ត",
}
AMOUNT = re.compile(r"^(.+?)\s*[:=x×*]?\s*(\d+)\s*(?:pcs?|units?)?$", re.I)
LEADING_AMOUNT = re.compile(r"^(\d+)\s*[x×*]?\s*(.+)$", re.I)
ITEM_BREAK = re.compile(
    r"[,;+&\n]+|\s+\.\s+|(?:(?<=[^\d.\s]\d)|(?<=[^\d.\s] \d))\s+(?!(?:pcs?|units?)\b)(?=[^\W\d_])",
    re.I,
)


def parasol_usage(report):
    """Return (units, missing quantity), or None if the report has no Parasol."""
    fields, _, _ = _extract_fields(report.raw_text or "")
    value = fields.get("posm") or report.posm or ""
    units = 0
    found = False
    missing = False
    for part in ITEM_BREAK.split(value):
        part = part.strip()
        if not part:
            continue
        match = AMOUNT.fullmatch(part)
        if part == "ឆត្រ័ធំមួយដើម":
            name, amount = "ឆត្រ័ធំ", 1
        elif match:
            name, amount = match.groups()
        elif match := LEADING_AMOUNT.fullmatch(part):
            amount, name = match.groups()
        else:
            name, amount = part, None
        normalized = re.sub(r"[\s.-]+", "", name.strip(" :=*×")).casefold()
        if normalized in PARASOL_NAMES:
            found = True
            if amount is None:
                missing = True
            else:
                units += int(amount)
    return (units, missing) if found else None


def add_activity_sheets(book, reports, start, end, *, engagement=False, blocks=()):
    """Write separate dealer and district sheets for the tracking export."""
    dates = [start + timedelta(days=offset) for offset in range((end - start).days + 1)]
    month_to_date = start.day == 1 and (start.year, start.month) == (end.year, end.month)
    if engagement:
        usage_label = "MTD Reports" if month_to_date else "Period Reports"
    else:
        usage_label = "MTD Usage (units)" if month_to_date else "Period Usage (units)"
    type_columns = () if engagement else ("Parasol",)
    blocks = blocks if engagement else ()

    dealers, districts = defaultdict(list), defaultdict(list)
    all_rows = []
    for report in reports:
        day = report.report_date
        if day is None or not start <= day <= end:
            continue
        if engagement:
            quantities, missing = Counter({"Reports": 1}), False
        else:
            usage = parasol_usage(report)
            if usage is None:
                continue
            units, missing = usage
            quantities = Counter({"Parasol": units})
        row = (day, quantities, missing, report.com_code, report.priority_status)
        dealers[report.region or "Unassigned", report.dealer or "Unassigned"].append(row)
        districts[district_key(report)].append(row)
        all_rows.append(row)

    dealer_blocks = Counter((block.region, block.dealer) for block in blocks)
    district_blocks = Counter(district_key(block) for block in blocks)
    if not engagement:
        for region, roster in EXPECTED_DEALERS.items():
            for dealer in roster:
                dealers.setdefault((region, dealer), [])

    def write_sheet(name, title, labels, groups, block_counts, position):
        sheet = book.create_sheet(name, position)
        sheet.sheet_properties.tabColor = "0070C0"
        sheet.sheet_view.showGridLines = False
        sheet.freeze_panes = f"{get_column_letter(len(labels) + 1)}7"
        sheet["A1"] = "Engagement Activity" if engagement else "POSM Usage"
        sheet["A1"].font = TITLE_FONT
        sheet["A2"] = f"Reporting period  {start:%d/%m/%Y} to {end:%d/%m/%Y}"
        sheet["A3"] = ("Commune totals count distinct resolved communes." if engagement else
                       "Usage counts stated Parasol quantities. Commune totals count distinct resolved communes.")
        first_row = 5
        block_headers = ["Total Block"] if engagement else []
        metric_headers = [usage_label, *block_headers, "Total Communes", *PRIORITIES, "Priority Pending"]
        if not engagement:
            metric_headers.append("Reports Missing Qty")
        daily_start = len(labels) + len(metric_headers) + 1
        types_start = daily_start + len(dates)
        last_column = types_start + len(type_columns) - 1
        bands = [(1, daily_start - 1, title),
                 (daily_start, types_start - 1, "Daily Reports" if engagement else "Daily Usage (units)")]
        if type_columns:
            bands.append((types_start, last_column, "POSM Type (units)"))
        for first, last, label in bands:
            if first < last:
                sheet.merge_cells(start_row=first_row, start_column=first, end_row=first_row, end_column=last)
            cell = sheet.cell(first_row, first, label)
            cell.fill, cell.font = NAVY_FILL, HDR_WHITE_FONT
            cell.alignment = Alignment(horizontal="left" if first == 1 else "center")

        headers = [*labels, *metric_headers, *dates, *type_columns]
        priority_fills = dict(zip(PRIORITIES, (FIRST_HDR_FILL, SECOND_HDR_FILL, NORMAL_HDR_FILL)))
        for col, label in enumerate(headers, 1):
            cell = sheet.cell(first_row + 1, col, label)
            cell.fill = priority_fills.get(label, BLUE_HDR_FILL)
            cell.font, cell.border = HDR_WHITE_FONT, GRID_BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            if daily_start <= col < types_start:
                cell.number_format = "dd-mmm"
        sheet.row_dimensions[first_row + 1].height = 32

        keys = sorted(groups.keys() | block_counts.keys())
        rows = [(key, groups[key], block_counts[key]) for key in keys]
        rows.append((("GRAND TOTAL", *[""] * (len(labels) - 1)), all_rows, len(blocks)))
        for index, (group_labels, entries, block_count) in enumerate(rows):
            usage_by_day, usage_by_type, communes = Counter(), Counter(), {}
            missing_count = 0
            for day, quantities, missing, code, priority in entries:
                usage_by_day[day] += sum(quantities.values())
                usage_by_type.update(quantities)
                missing_count += missing
                if code and (code not in communes or communes[code] not in PRIORITIES):
                    communes[code] = priority
            counts = Counter(communes.values())
            classified = [counts[priority] for priority in PRIORITIES]
            block_values = [block_count] if engagement else []
            values = [*group_labels, sum(usage_by_type.values()), *block_values, len(communes), *classified,
                      len(communes) - sum(classified), *([] if engagement else [missing_count]),
                      *(usage_by_day[day] for day in dates), *(usage_by_type[kind] for kind in type_columns)]
            if not engagement and name == "POSM Usage" and not entries and group_labels[0] != "GRAND TOTAL":
                values[len(labels):] = [None] * (len(values) - len(labels))
            row_number = first_row + 2 + index
            for col, value in enumerate(values, 1):
                cell = sheet.cell(row_number, col, value)
                cell.border = GRID_BORDER
                if index == len(rows) - 1:
                    cell.fill, cell.font = NAVY_FILL, HDR_WHITE_FONT
                elif index % 2:
                    cell.fill = ZEBRA_FILL
                if headers[col - 1] in {"DIS_CODE", "COM_CODE"}:
                    cell.number_format = "@"
                elif col > len(labels):
                    cell.number_format = '#,##0;(#,##0);"-"'
                    cell.alignment = Alignment(horizontal="center")
        widths = [23, 25, *([12, 25, 12] if "DIS_CODE" in labels else []), 16,
                  *([14] if engagement else []), 16, 15, 15, 12, 15,
                  *([] if engagement else [17]), *([10] * len(dates)), *([12] * len(type_columns))]
        for col, width in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(col)].width = width
        if groups:
            sheet.auto_filter.ref = f"A6:{get_column_letter(last_column)}{6 + len(groups)}"

    write_sheet("Engagement Activity" if engagement else "POSM Usage", "By Dealer",
                ("Region", "Dealer"), dealers, dealer_blocks, 2)
    write_sheet("By District", "By District", ("Province", "District", "DIS_CODE", "Commune", "COM_CODE"),
                districts, district_blocks, 3)
