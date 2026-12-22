"""Telegram location pin counts for POSM and Engagement exports."""

import re
from collections import Counter
from dataclasses import dataclass

from openpyxl.utils import get_column_letter


@dataclass(frozen=True)
class LocationBlock:
    region: str
    dealer: str
    province: str
    district: str
    commune: str
    com_code: str


def excluded_sender(message):
    excluded_id = "6389924251"
    for key in ("from_id", "forwarded_from_id"):
        if str(message.get(key) or "").removeprefix("user") == excluded_id:
            return True
    for name in (message.get("from"), message.get("forwarded_from")):
        normalized = re.sub(r"[\W_]+", "", str(name or "").casefold())
        if normalized == "keoangkearoithcmfbce":
            return True
    return False


def district_key(item):
    code = str(item.com_code or "")
    return (item.province or "Unassigned", item.district or "Unassigned",
            code[:-2], item.commune or "Unassigned", code)


def add_block_totals(book, blocks):
    dealers = Counter((block.region, block.dealer) for block in blocks)
    regions = Counter(block.region for block in blocks)
    for name, row, grouped in (("Critical Location (R1-R8)", 4, True), ("Summary by Region", 3, False)):
        sheet = book[name]
        source = next(cell.column for cell in sheet[row] if cell.value == "Total Reports")
        column = sheet.max_column + 1
        sheet.column_dimensions[get_column_letter(column)].width = 15
        cell = sheet.cell(row, column, "Total Block")
        cell._style = sheet.cell(row, source)._style
        region = ""
        for index in range(row + 1, sheet.max_row + 1):
            label = sheet.cell(index, 1).value or ""
            dealer = sheet.cell(index, 2).value
            if label == "GRAND TOTAL":
                total = len(blocks)
            elif grouped:
                if label.startswith("TOTAL "):
                    total = regions[label.removeprefix("TOTAL ")]
                elif dealer:
                    region = label or region
                    total = dealers[region, dealer]
                else:
                    continue
            elif label:
                total = regions[label]
            else:
                continue
            cell = sheet.cell(index, column, total)
            cell._style = sheet.cell(index, source)._style
