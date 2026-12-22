from __future__ import annotations

import argparse
from copy import copy
from pathlib import Path

from openpyxl import load_workbook

from banner_tracker.groups import EXPECTED_DEALERS


def repair(source: Path, output: Path) -> Path:
    workbook = load_workbook(source)
    for sheet in workbook.worksheets:
        if not sheet.title.upper().startswith("TARGET_"):
            continue
        targets = {
            str(dealer or "").strip().upper(): target
            for _region, dealer, target, *_ in sheet.iter_rows(min_row=2, values_only=True)
            if str(dealer or "").strip().upper()
        }
        dealer_style = [copy(sheet.cell(2, col)._style) for col in range(1, 4)]
        total_style = [copy(sheet.cell(12, col)._style) for col in range(1, 4)]
        grand_style = [copy(sheet.cell(76, col)._style) for col in range(1, 4)]
        for merged in list(sheet.merged_cells.ranges):
            if merged.min_row >= 2 and merged.max_row <= 76 and merged.min_col <= 3:
                sheet.unmerge_cells(str(merged))
        for row in range(2, 77):
            for col in range(1, 4):
                sheet.cell(row, col).value = None

        row = 2
        total_rows = []
        for region, dealers in EXPECTED_DEALERS.items():
            first = row
            for index, dealer in enumerate(dealers):
                for col, style in enumerate(dealer_style, 1):
                    sheet.cell(row, col)._style = copy(style)
                sheet.cell(row, 1, region if index == 0 else None)
                sheet.cell(row, 2, dealer)
                sheet.cell(row, 3, targets.get(dealer, 0))
                row += 1
            last = row - 1
            if last > first:
                sheet.merge_cells(start_row=first, start_column=1, end_row=last, end_column=1)
            for col, style in enumerate(total_style, 1):
                sheet.cell(row, col)._style = copy(style)
            sheet.cell(row, 1, f"TOTAL {region}")
            sheet.cell(row, 3, f"=SUM(C{first}:C{last})")
            total_rows.append(row)
            row += 1

        for col, style in enumerate(grand_style, 1):
            sheet.cell(76, col)._style = copy(style)
        sheet.cell(76, 1, "GRAND TOTAL")
        sheet.cell(76, 3, "=SUM(" + ",".join(f"C{r}" for r in total_rows) + ")")

    output.parent.mkdir(parents=True, exist_ok=True)
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.calculation.calcMode = "auto"
    workbook.save(output)
    workbook.close()
    return output


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("source", type=Path)
    parser.add_argument("output", type=Path)
    args = parser.parse_args()
    print(repair(args.source, args.output))
