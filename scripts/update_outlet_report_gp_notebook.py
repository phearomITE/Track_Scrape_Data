from __future__ import annotations

import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
OUTLET_PATH = ROOT / "Outlet_Visit_Jupyter.ipynb"
REPORT_GP_PATH = ROOT / "Report_GP_Jupyter.ipynb"


def markdown(source: str) -> dict:
    return {"cell_type": "markdown", "metadata": {}, "source": source.strip() + "\n"}


def code(source: str) -> dict:
    return {
        "cell_type": "code",
        "execution_count": None,
        "metadata": {},
        "outputs": [],
        "source": source.strip() + "\n",
    }


def notebook(cells: list[dict]) -> dict:
    return {
        "cells": cells,
        "metadata": {
            "kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"},
            "language_info": {"name": "python", "version": "3"},
        },
        "nbformat": 4,
        "nbformat_minor": 5,
    }


DATE_HELPER = """
from banner_tracker.reporting_period import monthly_filename, resolve_monthly_export_range, resolve_reporting_range
"""


def split_outlet_notebook() -> None:
    data = json.loads(OUTLET_PATH.read_text(encoding="utf-8"))
    for cell in data["cells"]:
        if cell.get("cell_type") == "code":
            cell["execution_count"] = None
            cell["outputs"] = []
        source = "".join(cell.get("source", []))
        source = source.replace("from banner_tracker.report_gp_exporter import export_report_gp\n", "")
        source = source.replace(
            "from banner_tracker.report_bundle import OUTLET_VISIT_FILENAME, REPORT_GP_FILENAME",
            "from banner_tracker.report_bundle import OUTLET_VISIT_FILENAME",
        )
        report_block = """report_gp_output = settings.export_dir / REPORT_GP_FILENAME
report_gp_exported = export_report_gp(
    db, report_gp_output, SCRAPE_FROM, SCRAPE_TO,
    settings.report_gp_template_path, settings.staff_master_path,
)
"""
        source = source.replace(report_block, "")
        source = source.replace("print('REPORT GP EXCEL:', report_gp_exported.resolve())\n", "")
        source = source.replace("Rebuild and export Outlet Visit + Report GP", "Rebuild and export Outlet Visit")
        source = source.replace(
            "'outputs': [OUTLET_VISIT_FILENAME, REPORT_GP_FILENAME]",
            "'output': OUTLET_VISIT_FILENAME",
        )
        source = source.replace(
            "if 'outlet_tracker' in globals():\n    await outlet_tracker.disconnect()",
            "if outlet_tracker is not None:\n    await outlet_tracker.disconnect()",
        )
        cell["source"] = source.splitlines(keepends=True)
    OUTLET_PATH.write_text(json.dumps(data, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")


def build_report_gp_notebook() -> None:
    cells = [
        markdown("""
# Report GP — Automatic Monthly Mode

## Goal

Export **Report GP only** from Outlet Visit data collected from the original
**65 Execution groups**. Every execution metric is separated into **WS, Retail,
DS, and ON**. SO/SS headcounts are rebuilt from the current master-list rows
by Telegram ID; update Region and Status in the master when staff changes.
Fast mode scans only days not already completed in all 65 groups.
"""),
        markdown("## Setup — Install packages"),
        code("%pip install -q -r requirements.txt"),
        markdown("## Steps — Select the reporting month"),
        code("""
REPORT_MONTH = '2026-09'
DATE_MODE = 'range'
SELECTED_DAY = ''
DATE_FROM = '2026-09-01'               # used only for DATE_MODE = 'range'
DATE_TO = '2026-09-30'                 # inclusive; used only for DATE_MODE = 'range'
FORCE_LIVE_SCRAPE = True
AUTO_RECOVER_MISSING_MONTH_DAYS = False
ALLOW_PARTIAL_EXPORT = True
""" + DATE_HELPER + """
SCRAPE_FROM, SCRAPE_TO = resolve_reporting_range(
    REPORT_MONTH, DATE_MODE, SELECTED_DAY, DATE_FROM, DATE_TO,
    earliest='2026-08-18',
)
EXPORT_FROM, EXPORT_TO = resolve_monthly_export_range(REPORT_MONTH, SCRAPE_TO, earliest='2026-08-18')
OUTPUT_FILENAME = monthly_filename('report_gp', REPORT_MONTH)
print({
    'report_month': REPORT_MONTH, 'scrape_from': SCRAPE_FROM,
    'scrape_to': SCRAPE_TO, 'force_live': FORCE_LIVE_SCRAPE,
    'output': OUTPUT_FILENAME,
})
"""),
        markdown("## Steps — Load Report GP settings"),
        code("""
from getpass import getpass
from openpyxl import load_workbook

from banner_tracker.database import Database
from banner_tracker.report_gp_exporter import export_report_gp
from banner_tracker.settings import Settings
from banner_tracker.telegram_service import TelegramBannerTracker, local_day_range

settings = Settings.load(require_telegram=True)
settings.ensure_directories()
db = Database(settings.database_path)
saved_rows = db.track_row_count('OUTLET_VISIT', EXPORT_FROM, EXPORT_TO)
selected_ranges = db.missing_track_ranges_with_overlap(
    'OUTLET_VISIT', SCRAPE_FROM, SCRAPE_TO, force=FORCE_LIVE_SCRAPE
)
recovery_ranges = (
    db.missing_track_ranges('OUTLET_VISIT', EXPORT_FROM, EXPORT_TO)
    if AUTO_RECOVER_MISSING_MONTH_DAYS else []
)
missing_ranges = []
for required_range in recovery_ranges + selected_ranges:
    if required_range not in missing_ranges:
        missing_ranges.append(required_range)
print({
    'database': str(settings.database_path), 'saved_outlet_rows': saved_rows,
    'ranges_to_scrape': missing_ranges, 'output': OUTPUT_FILENAME,
})
"""),
        markdown("## Steps — Optionally scrape the 65 groups"),
        code("""
report_gp_tracker = None
if missing_ranges:
    report_gp_tracker = TelegramBannerTracker(settings, db)
    await report_gp_tracker.start(
        code_callback=lambda: input('Telegram login code: ').strip(),
        password_callback=lambda: getpass('Telegram 2FA password: '),
    )
    if len(db.groups()) != settings.expected_groups:
        discovery = await report_gp_tracker.discover_groups()
        valid = [row for row in discovery if row.get('status') == 'OK']
        if len(valid) != settings.expected_groups:
            raise RuntimeError(f'Expected 65 valid Execution groups, found {len(valid)}.')
    scrape_result = {'ranges': len(missing_ranges), 'errors': 0, 'messages': 0}
    for range_from, range_to in missing_ranges:
        telegram_from, telegram_to = local_day_range(range_from, range_to, settings.timezone)
        part = await report_gp_tracker.backfill(
            telegram_from, telegram_to, force=True,
            track='OUTLET_VISIT', update_checkpoint=False,
        )
        scrape_result['errors'] += part.get('errors', 0)
        scrape_result['messages'] += part.get('messages', 0)
    print(scrape_result)
    if scrape_result.get('errors') and not ALLOW_PARTIAL_EXPORT:
        raise RuntimeError(f"Report GP scrape had {scrape_result['errors']} group error(s).")
else:
    print('FAST MODE: all selected Outlet Visit days are complete; Telegram login skipped.')
"""),
        markdown("## Steps — Export Report GP"),
        code("""
output = settings.export_dir / OUTPUT_FILENAME
exported = export_report_gp(
    db, output, EXPORT_FROM, EXPORT_TO,
    settings.report_gp_template_path, settings.staff_master_path,
)
print('REPORT GP EXCEL:', exported.resolve())
"""),
        markdown("## Checks — Validate the workbook structure"),
        code("""
workbook = load_workbook(exported, read_only=True, data_only=False)
expected_sheets = ['Report GP', 'Report with Dealer', 'Remark Detail', 'Pin Detail', 'All_Sale_From_Telegram']
if workbook.sheetnames != expected_sheets:
    raise RuntimeError(f'Unexpected Report GP sheets: {workbook.sheetnames}')
report = workbook['Report GP']
dealer_report = workbook['Report with Dealer']
expected_types = ['WS', 'Retail', 'DS', 'ON']
for sheet_name, sheet in [('Report GP', report), ('Report with Dealer', dealer_report)]:
    for start_column in (12, 16, 20, 24, 28, 32, 36, 40):
        actual = [sheet.cell(9, start_column + offset).value for offset in range(4)]
        if actual != expected_types:
            raise RuntimeError(
                f'Wrong outlet-type columns in {sheet_name} at {start_column}: {actual}'
            )
if report['H7'].value != 'Actual Visit Location':
    raise RuntimeError('Report GP location header is not Actual Visit Location.')
if report['J7'].value != '# Outlets Visit\\nBased on Report':
    raise RuntimeError('Report GP is missing # Outlets Visit Based on Report.')
if report['K7'].value != 'Average #\\nof Outlets Visit':
    raise RuntimeError('Report GP is missing Average # of Outlets Visit.')
if not report['J7'].alignment.wrap_text or not report['K7'].alignment.wrap_text:
    raise RuntimeError('Report GP report-count headers must use Wrap Text.')
if report['AR5'].value != 'REMARK':
    raise RuntimeError('Report GP REMARK column is not in AR.')
if report['K10'].value != '=IFERROR(J10/G10,0)':
    raise RuntimeError('Report GP Average formula is incorrect.')
dealer_codes = [dealer_report.cell(row, 3).value for row in range(10, 75)]
if len(dealer_codes) != 65 or any(not code for code in dealer_codes):
    raise RuntimeError('Report with Dealer must contain 65 nonblank dealer rows.')
if len(set(dealer_codes)) != 65:
    raise RuntimeError('Report with Dealer contains duplicate dealer codes.')
if dealer_report['B75'].value != 'Grand Total':
    raise RuntimeError('Report with Dealer Grand Total must be in row 75.')
if dealer_report['D75'].value != "='Report GP'!D18":
    raise RuntimeError('Report with Dealer SO Grand Total is not linked to Report GP.')
if dealer_report['E75'].value != "='Report GP'!E18":
    raise RuntimeError('Report with Dealer SS Grand Total is not linked to Report GP.')
if dealer_report['G75'].value != '=D75+E75-F75':
    raise RuntimeError('Report with Dealer Active Grand Total formula is incorrect.')
if (report['H18'].value, report['I18'].value) != (
    dealer_report['H75'].value, dealer_report['I75'].value
):
    raise RuntimeError(
        'Report GP and Report with Dealer must have identical global distinct '
        'District/Commune Grand Totals.'
    )
print({
    'sheets': workbook.sheetnames,
    'dealer_rows': len(dealer_codes),
    'global_distinct_districts': report['H18'].value,
    'global_distinct_communes': report['I18'].value,
    'outlets_based_on_report': report['J18'].value,
    'SO': sum(report.cell(row, 4).value or 0 for row in range(10, 18)),
    'SS': sum(report.cell(row, 5).value or 0 for row in range(10, 18)),
    'layout': 'Actual Visit Location + report count + average + 8 metrics',
})
workbook.close()
"""),
        markdown("## Next Steps — Disconnect safely"),
        code("""
if report_gp_tracker is not None:
    await report_gp_tracker.disconnect()
print('Report GP run complete.')
"""),
    ]
    REPORT_GP_PATH.write_text(
        json.dumps(notebook(cells), ensure_ascii=False, indent=1) + "\n",
        encoding="utf-8",
    )


if __name__ == "__main__":
    split_outlet_notebook()
    build_report_gp_notebook()
    print(OUTLET_PATH)
    print(REPORT_GP_PATH)
