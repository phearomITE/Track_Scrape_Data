"""Move dealer PPT3 from R4 to R5 in the approved August workbook.

This edits the OOXML parts directly so Excel drawings, external links, hidden
support sheets, styles, and conditional formatting are preserved byte-for-byte
unless they contain the values that must change.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile


ROW_MOVE = {
    49: 57,  # PPT3 joins R5
    50: 49,  # PUS5 remains in R4
    51: 50,  # VVG1 remains in R4
    52: 51,  # TOTAL R4
    53: 52,  # first R5 dealer
    54: 53,
    55: 54,
    56: 55,
    57: 56,
    58: 58,
    59: 59,
    60: 60,  # TOTAL R5
}


def _shared_string_indexes(xml: str) -> dict[str, int]:
    items = re.findall(r"<si(?:\s[^>]*)?>(.*?)</si>", xml, flags=re.S)
    result: dict[str, int] = {}
    for index, item in enumerate(items):
        text = "".join(re.findall(r"<t(?:\s[^>]*)?>(.*?)</t>", item, flags=re.S))
        result.setdefault(text, index)
    return result


def _move_row(block: str, old_row: int, new_row: int) -> str:
    block = re.sub(rf'(<row\b[^>]*\br="){old_row}("[^>]*>)', rf"\g<1>{new_row}\2", block, count=1)
    block = re.sub(rf'(<c\b[^>]*\br="[A-Z]+){old_row}("[^>]*>)', rf"\g<1>{new_row}\2", block)

    def update_formula(match: re.Match[str]) -> str:
        formula = match.group(2)
        formula = re.sub(
            rf"(\$?[A-Z]{{1,3}}\$?){old_row}(?!\d)",
            rf"\g<1>{new_row}",
            formula,
        )
        return f"<f{match.group(1)}>{formula}</f>"

    return re.sub(r"<f(\b[^>]*)>(.*?)</f>", update_formula, block, flags=re.S)


def _rewrite_formulas(xml: str, rewrite) -> str:
    return re.sub(
        r"<f(\b[^>]*)>(.*?)</f>",
        lambda match: f"<f{match.group(1)}>{rewrite(match.group(2))}</f>",
        xml,
        flags=re.S,
    )


def _update_summary_sheet(xml: str) -> str:
    row_pattern = re.compile(r'<row\b[^>]*\br="(\d+)"[^>]*>.*?</row>', flags=re.S)
    blocks = {int(match.group(1)): match.group(0) for match in row_pattern.finditer(xml)}
    if not all(row in blocks for row in ROW_MOVE):
        raise RuntimeError("Banner(R1-R8) does not contain the expected R4/R5 rows 49-60.")

    moved_by_target = {
        target: _move_row(blocks[source], source, target)
        for source, target in ROW_MOVE.items()
    }
    replacement = "".join(moved_by_target[row] for row in range(49, 61))
    start = xml.index(blocks[49])
    end = xml.index(blocks[60]) + len(blocks[60])
    xml = xml[:start] + replacement + xml[end:]

    # Correct the two region total ranges after the dealer-row move.
    xml = _rewrite_formulas(
        xml,
        lambda formula: re.sub(
            r"(\$?[A-Z]{1,3}\$?44:\$?[A-Z]{1,3}\$?)51(?!\d)",
            r"\g<1>50",
            formula,
        ),
    )
    xml = _rewrite_formulas(
        xml,
        lambda formula: re.sub(
            r"(\$?[A-Z]{1,3}\$?)53:(\$?[A-Z]{1,3}\$?)59",
            r"\g<1>52:\g<2>59",
            formula,
        ),
    )
    # GRAND TOTAL must point to the new TOTAL R4 row.
    grand_total = re.search(r'<row\b[^>]*\br="81"[^>]*>.*?</row>', xml, flags=re.S)
    if grand_total is None:
        raise RuntimeError("Banner(R1-R8) is missing the GRAND TOTAL row 81.")
    fixed_grand_total = _rewrite_formulas(
        grand_total.group(0),
        lambda formula: re.sub(
            r"(\$?[A-Z]{1,3}\$?)52(?=[,\)])",
            r"\g<1>51",
            formula,
        ),
    )
    xml = xml[: grand_total.start()] + fixed_grand_total + xml[grand_total.end() :]
    xml = xml.replace('mergeCell ref="B44:B51"', 'mergeCell ref="B44:B50"')
    xml = xml.replace('mergeCell ref="B53:B59"', 'mergeCell ref="B52:B59"')
    return xml


def _replace_ppt3_region_cache(xml: str, ppt3_index: int, r4_index: int, r5_index: int) -> str:
    row_pattern = re.compile(r'<row\b[^>]*\br="\d+"[^>]*>.*?</row>', flags=re.S)
    ppt3_cell = re.compile(rf'<c\b[^>]*\bt="s"[^>]*>\s*<v>{ppt3_index}</v>\s*</c>')

    def update_row(match: re.Match[str]) -> str:
        row = match.group(0)
        if not ppt3_cell.search(row):
            return row
        # Ordinary shared-string Region cells.
        row = re.sub(
            rf'(<c\b[^>]*\bt="s"[^>]*>\s*<v>){r4_index}(</v>\s*</c>)',
            rf"\g<1>{r5_index}\2",
            row,
        )
        # Formula cells keep their formula but receive the correct cached value,
        # which is required by the read-only/data-only historical importer.
        row = re.sub(r'(<c\b[^>]*>\s*<f>.*?</f>\s*<v>)R4(</v>\s*</c>)', r"\g<1>R5\2", row, flags=re.S)
        row = row.replace("<t>R4</t>", "<t>R5</t>")
        return row

    return row_pattern.sub(update_row, xml)


def update_workbook(path: Path) -> None:
    with ZipFile(path, "r") as source:
        entries = {name: source.read(name) for name in source.namelist()}

    shared_name = "xl/sharedStrings.xml"
    if shared_name not in entries:
        raise RuntimeError(f"{path.name} has no sharedStrings.xml")
    shared_xml = entries[shared_name].decode("utf-8")
    indexes = _shared_string_indexes(shared_xml)
    missing = {value for value in ("PPT3", "R4", "R5") if value not in indexes}
    if missing:
        raise RuntimeError(f"Missing shared strings in {path.name}: {sorted(missing)}")

    for name, payload in list(entries.items()):
        if not name.startswith("xl/worksheets/") or not name.endswith(".xml"):
            continue
        xml = payload.decode("utf-8")
        xml = _replace_ppt3_region_cache(
            xml,
            indexes["PPT3"],
            indexes["R4"],
            indexes["R5"],
        )
        if name == "xl/worksheets/sheet2.xml":
            xml = _update_summary_sheet(xml)
        entries[name] = xml.encode("utf-8")

    workbook_xml = entries["xl/workbook.xml"].decode("utf-8")
    workbook_xml = re.sub(
        r"<calcPr\b([^>]*)/>",
        lambda m: '<calcPr' + re.sub(r'\s+(fullCalcOnLoad|forceFullCalc)="[^"]*"', '', m.group(1)) + ' fullCalcOnLoad="1" forceFullCalc="1"/>',
        workbook_xml,
        count=1,
    )
    entries["xl/workbook.xml"] = workbook_xml.encode("utf-8")

    temporary = path.with_suffix(path.suffix + ".tmp")
    with ZipFile(temporary, "w", compression=ZIP_DEFLATED) as target:
        for name, payload in entries.items():
            target.writestr(name, payload)
    temporary.replace(path)


def main() -> None:
    if len(sys.argv) < 2:
        raise SystemExit("Usage: python scripts/update_ppt3_region.py workbook.xlsx [workbook.xlsx ...]")
    for argument in sys.argv[1:]:
        workbook = Path(argument).resolve()
        update_workbook(workbook)
        print(f"Updated PPT3 to R5: {workbook}")


if __name__ == "__main__":
    main()
