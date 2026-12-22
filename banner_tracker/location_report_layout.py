"""Remove optional columns from the published location tracking workbooks."""

from copy import copy
from datetime import date, datetime

from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries

from .commune_priority import normalize_com_code


OMITTED_HEADERS = {
    "Critical Location (R1-R8)": (4, {"With GPS", "No GPS"}),
    "Summary by Region": (3, {"With GPS", "No GPS"}),
    "Unique_Communes": (2, {"First Visit", "Latest Visit"}),
    "POSM Usage": (6, {"Period Usage (units)", "MTD Usage (units)", "Priority Pending", "Reports Missing Qty"}),
    "Engagement Activity": (6, {"Period Reports", "MTD Reports", "Priority Pending", "Reports Missing Qty"}),
    "By District": (6, {"COM_DIS", "Period Reports", "MTD Reports", "Period Usage (units)", "MTD Usage (units)", "Priority Pending", "Reports Missing Qty"}),
}


def _visit_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value or "")[:10]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def add_commune_visit_period(book):
    """Add filterable day and month values for each dealer's latest commune visit."""
    sheet = book["Unique_Communes"]
    headers = {cell.value: cell.column for cell in sheet[2] if cell.value}
    if {"Day", "Month"} <= headers.keys():
        return

    def visit_key(row, columns):
        dealer = str(row[columns["Dealer"] - 1] or "").strip().upper()
        code = normalize_com_code(row[columns["Com_code"] - 1])
        place = tuple(str(row[columns[name] - 1] or "").strip().casefold()
                      for name in ("Province", "District", "Commune"))
        return dealer, code or place

    latest = {}
    if "Latest Visit" not in headers:
        deployed = book["Deployed_Telegram"]
        detail = {cell.value: cell.column for cell in deployed[2] if cell.value}
        for row in deployed.iter_rows(min_row=3, values_only=True):
            day = _visit_date(row[detail["Message date"] - 1])
            if day:
                key = visit_key(row, detail)
                latest[key] = max(day, latest.get(key, day))

    output_columns = {}
    for label in ("Day", "Month"):
        column = headers.get(label) or max(headers.values()) + 1
        headers[label] = output_columns[label] = column
        cell = sheet.cell(2, column)
        cell.value = label
        cell._style = copy(sheet.cell(2, headers["Total Visits"])._style)
        sheet.column_dimensions[get_column_letter(column)].width = 10

    for number, row in enumerate(sheet.iter_rows(min_row=3, values_only=True), start=3):
        if not row[headers["Dealer"] - 1]:
            continue
        day = (_visit_date(row[headers["Latest Visit"] - 1]) if "Latest Visit" in headers
               else latest.get(visit_key(row, headers)))
        for label, value in (("Day", day.day if day else None), ("Month", day.month if day else None)):
            cell = sheet.cell(number, output_columns[label])
            cell.value = value
            cell._style = copy(sheet.cell(number, headers["Total Visits"])._style)
            cell.number_format = "0"
    sheet.auto_filter.ref = f"A2:{get_column_letter(max(headers.values()))}{max(3, sheet.max_row)}"


def finalize_location_layout(book):
    add_commune_visit_period(book)
    remove_optional_columns(book)
    if "By District" in book and "Summary By District" in book:
        del book["Summary By District"]


def remove_optional_columns(book):
    for name, (header_row, headers) in OMITTED_HEADERS.items():
        if name not in book:
            continue
        sheet = book[name]
        removed = {cell.column for cell in sheet[header_row] if cell.value in headers}
        if not removed:
            continue

        def shifted(column):
            return column - sum(deleted < column for deleted in removed)

        merges = [item for item in sheet.merged_cells.ranges if item.max_col >= min(removed)]
        for item in merges:
            sheet.unmerge_cells(str(item))
        dimensions = [(column_index_from_string(key), copy(dimension))
                      for key, dimension in sheet.column_dimensions.items()]
        filter_bounds = range_boundaries(sheet.auto_filter.ref) if sheet.auto_filter.ref else None
        for column in sorted(removed, reverse=True):
            sheet.delete_cols(column)

        sheet.column_dimensions.clear()
        for column, dimension in dimensions:
            if column in removed:
                continue
            target = shifted(column)
            key = get_column_letter(target)
            dimension.index = key
            dimension.min = dimension.max = target
            sheet.column_dimensions[key] = dimension
        for item in merges:
            columns = [column for column in range(item.min_col, item.max_col + 1) if column not in removed]
            if columns and (len(columns) > 1 or item.min_row != item.max_row):
                sheet.merge_cells(start_column=shifted(columns[0]), end_column=shifted(columns[-1]),
                                  start_row=item.min_row, end_row=item.max_row)
        if filter_bounds:
            first_col, first_row, last_col, last_row = filter_bounds
            first = get_column_letter(shifted(first_col))
            last = get_column_letter(last_col - sum(column <= last_col for column in removed))
            sheet.auto_filter.ref = f"{first}{first_row}:{last}{last_row}"
