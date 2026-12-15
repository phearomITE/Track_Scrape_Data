from __future__ import annotations

import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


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
            "kernelspec": {
                "display_name": "Python 3",
                "language": "python",
                "name": "python3",
            },
            "language_info": {"name": "python", "version": "3"},
        },
        "nbformat": 4,
        "nbformat_minor": 5,
    }


DATE_HELPER = """
from datetime import date

from banner_tracker.reporting_period import (
    month_start, monthly_filename, resolve_monthly_export_range, resolve_reporting_range,
)
"""


banner_cells = [
    markdown("""
# All Banner Tracking — Automatic Monthly Mode

This notebook scrapes and exports Banner data. August uses the approved historical base
through 18-Aug and the 65 Execution groups afterward; later months use the 65 Execution groups.
Set the scrape dates in one parameter cell;
for one day, choose `single_day`, and for a start-to-end run, choose `range`.
"""),
    markdown("## 1. Install packages"),
    code("%pip install -q -r requirements.txt"),
    markdown("## 2. Select the Banner scrape window"),
    code("""
REPORT_MONTH = '2026-09'
DATE_MODE = 'single_day'
SELECTED_DAY = '2026-09-17'
DATE_FROM = ''               # used only when DATE_MODE = 'range'
DATE_TO = ''                 # inclusive; used only when DATE_MODE = 'range'
FORCE_LIVE_SCRAPE = True
AUTO_RECOVER_MISSING_MONTH_DAYS = True # one-time backfill if earlier export days are absent
ALLOW_PARTIAL_EXPORT = True # export saved rows even if a group/day is incomplete

""" + DATE_HELPER + """
SCRAPE_FROM, SCRAPE_TO = resolve_reporting_range(
    REPORT_MONTH, DATE_MODE, SELECTED_DAY, DATE_FROM, DATE_TO,
    earliest='2026-08-01',
)
REPORT_FROM = month_start(REPORT_MONTH).isoformat()
EXPORT_FROM, EXPORT_TO = resolve_monthly_export_range(REPORT_MONTH, SCRAPE_TO)
OUTPUT_FILENAME = monthly_filename('banner', REPORT_MONTH)
print({'report_month': REPORT_MONTH, 'scrape_from': SCRAPE_FROM,
       'scrape_to': SCRAPE_TO, 'export_from': EXPORT_FROM, 'export_to': EXPORT_TO,
       'output': OUTPUT_FILENAME})
"""),
    markdown("## 3. Load settings, database, and Banner parser"),
    code("""
from getpass import getpass
from pathlib import Path
from openpyxl import load_workbook

from banner_tracker.base_importer import import_excel_base, resolve_manual_base_path
from banner_tracker.database import Database
from banner_tracker.exporter import export_excel
from banner_tracker.parser import BannerNormalizer
from banner_tracker.settings import Settings
from banner_tracker.telegram_service import TelegramBannerTracker, local_day_range

BASE_FROM = '2026-08-01'
BASE_THROUGH = '2026-08-18'
settings = Settings.load(require_telegram=True)
settings.ensure_directories()
db = Database(settings.database_path)
normalizer = BannerNormalizer(settings.aliases_path)
print({'database': str(settings.database_path), 'output': OUTPUT_FILENAME})
"""),
    markdown("## 4. Install the historical Banner base once"),
    code("""
if REPORT_MONTH == '2026-08':
    installed_base = db.get_state('banner_base_through_date')
    if installed_base != BASE_THROUGH:
        base_file = resolve_manual_base_path(None, Path('manual_base'))
        base_result = import_excel_base(
            db, normalizer, base_file, BASE_FROM, BASE_THROUGH,
            reset_existing=True, timezone_name=settings.timezone,
        )
        print('Historical base installed:', base_file.resolve())
        print(base_result)
    else:
        print('Historical base already installed through 18-Aug-2026.')
else:
    print('Historical August base is not used for', REPORT_MONTH)
"""),
    markdown("## 5. Connect and validate all 65 Execution groups"),
    code("""
mapping_refresh = REPORT_MONTH == '2026-08'
execution_from = max(SCRAPE_FROM, '2026-08-19')
export_execution_from = max(EXPORT_FROM, '2026-08-19')
selected_ranges = (
    db.missing_track_ranges_with_overlap(
        'BANNER', execution_from, SCRAPE_TO, force=FORCE_LIVE_SCRAPE
    )
    if execution_from <= SCRAPE_TO else []
)
recovery_ranges = (
    db.missing_track_ranges('BANNER', export_execution_from, EXPORT_TO)
    if AUTO_RECOVER_MISSING_MONTH_DAYS and export_execution_from <= EXPORT_TO else []
)
missing_ranges = []
for required_range in recovery_ranges + selected_ranges:
    if required_range not in missing_ranges:
        missing_ranges.append(required_range)
banner_tracker = None
if not mapping_refresh and not missing_ranges:
    print('FAST MODE: all selected Banner days are complete; Telegram login skipped.')
else:
    print({'mapping_refresh_01_18_aug': mapping_refresh,
           'missing_month_ranges_to_recover': recovery_ranges,
           'selected_ranges_to_refresh': selected_ranges,
           'execution_ranges_to_scrape': missing_ranges})
    previous_tracker = globals().get('banner_tracker')
    if previous_tracker is not None:
        try:
            await previous_tracker.disconnect()
        except Exception:
            pass
    banner_tracker = TelegramBannerTracker(settings, db)
    await banner_tracker.start(
        code_callback=lambda: input('Telegram login code: ').strip(),
        password_callback=lambda: getpass('Telegram 2FA password: '),
    )
    if len(db.groups()) != settings.expected_groups:
        discovery = await banner_tracker.discover_groups()
        valid = [row for row in discovery if row.get('status') == 'OK']
        if len(valid) != settings.expected_groups:
            raise RuntimeError(f'Expected 65 valid Execution groups, found {len(valid)}.')
    print(f'Validated Execution groups: {len(db.groups())}')
    if mapping_refresh:
        mapping = await banner_tracker.discover_banner_mapping_group()
        if not any(row.get('status') == 'OK' for row in mapping):
            raise RuntimeError('Telegram group Banner Mapping was not found.')
    else:
        print('Source isolation: Banner scrape uses only the 65 Execution groups.')
"""),
    markdown("## 6. Scrape only Banner data for the selected day or range"),
    code("""
scrape_result = {'ranges': len(missing_ranges), 'errors': 0, 'messages': 0,
                 'mapping_messages': 0}
if mapping_refresh:
    mapping_from, mapping_to = local_day_range(
        '2026-08-01', '2026-08-18', settings.timezone
    )
    mapping_part = await banner_tracker.backfill_banner_sources(
        mapping_from, mapping_to, force=True
    )
    mapping_stats = mapping_part.get('banner_mapping', {})
    scrape_result['mapping_messages'] = mapping_stats.get('messages', 0)
    scrape_result['errors'] += mapping_stats.get('errors', 0)
for range_from, range_to in missing_ranges:
    telegram_from, telegram_to = local_day_range(range_from, range_to, settings.timezone)
    part = await banner_tracker.backfill(
        telegram_from, telegram_to, force=True, track='BANNER', update_checkpoint=False,
    )
    scrape_result['errors'] += part.get('errors', 0)
    scrape_result['messages'] += part.get('messages', 0)
print(scrape_result)
remaining_ranges = (
    db.missing_track_ranges('BANNER', export_execution_from, EXPORT_TO)
    if export_execution_from <= EXPORT_TO else []
)
coverage_warnings = []
if scrape_result.get('errors'):
    coverage_warnings.append(
        f"{scrape_result['errors']} Telegram group scrape(s) returned an error"
    )
if mapping_refresh and scrape_result['mapping_messages'] <= 0:
    coverage_warnings.append('Banner Mapping 01-18 Aug returned zero messages')
if remaining_ranges:
    coverage_warnings.append(f'Execution-group coverage is incomplete: {remaining_ranges}')

if coverage_warnings:
    print('WARNING: ' + '; '.join(coverage_warnings))
    if ALLOW_PARTIAL_EXPORT:
        print('PARTIAL-DAY SAFE MODE: continuing with all saved Telegram rows. '
              'Run this notebook again later to refresh missing group/day coverage.')
    else:
        print('Export disabled because ALLOW_PARTIAL_EXPORT=False.')
else:
    print('Banner coverage check: COMPLETE')

CAN_EXPORT = ALLOW_PARTIAL_EXPORT or not coverage_warnings
"""),
    markdown("## 7. Rebuild and export All Banner Tracking"),
    code("""
rebuild_result = db.rebuild_banner_details(normalizer, EXPORT_FROM, EXPORT_TO)
output = settings.export_dir / OUTPUT_FILENAME
banner_template = settings.banner_template_for_month(REPORT_MONTH)
if CAN_EXPORT:
    exported = export_excel(db, banner_template, output, EXPORT_FROM, EXPORT_TO)
    print('Rebuild:', rebuild_result)
    print('Template:', banner_template.resolve())
    print('ALL BANNER TRACKING EXCEL:', exported.resolve())
else:
    exported = None
    print('Workbook export skipped. Complete the missing Telegram coverage, then rerun.')
"""),
    markdown("## 8. Check the generated workbook"),
    code("""
if exported is None:
    print('Workbook check skipped because no workbook was exported.')
else:
    workbook = load_workbook(exported, read_only=True, data_only=False)
    print({'sheets': workbook.sheetnames,
           'rows_on_first_sheet': workbook[workbook.sheetnames[0]].max_row})
    deployed = workbook['Deployed_Telegram']
    support = workbook['_Banner_Formula_Data']
    support_total = sum(
        int(support.cell(row, column).value or 0)
        for row in range(2, support.max_row + 1)
        for column in range(4, support.max_column + 1)
    )
    row_counts_match = support.max_row - 1 == deployed.max_row - 2
    quality_status = 'PASS' if row_counts_match and support_total > 0 else 'WARNING'
    print({'quality_check': quality_status,
           'deployed_rows': deployed.max_row - 2,
           'support_rows': support.max_row - 1,
           'total_banner': support_total,
           'coverage_warnings': coverage_warnings})
    if not row_counts_match:
        print('WARNING: Deployed/support row counts differ; review the generated workbook.')
    if support_total <= 0:
        print('WARNING: Exported Banner total is zero for the selected period.')
    workbook.close()
"""),
    markdown("## 9. Disconnect safely"),
    code("""
if banner_tracker is not None:
    await banner_tracker.disconnect()
print('Telegram disconnected safely.')
"""),
]


outlet_cells = [
    markdown("""
# Outlet Visit — Automatic Monthly Mode

This notebook scrapes **Outlet Visit only** from the original **65 Execution groups**.
For one day, use `DATE_MODE = 'single_day'`. For a start-to-end scrape, use
`DATE_MODE = 'range'`. The selected historical rerun does not move the normal continuation checkpoints.
"""),
    markdown("## 1. Install packages"),
    code("%pip install -q -r requirements.txt"),
    markdown("## 2. Select the Outlet Visit scrape window"),
    code("""
REPORT_MONTH = '2026-09'
DATE_MODE = 'single_day'
SELECTED_DAY = '2026-09-17'
DATE_FROM = ''               # used only when DATE_MODE = 'range'
DATE_TO = ''                 # inclusive; used only when DATE_MODE = 'range'
FORCE_LIVE_SCRAPE = True
AUTO_RECOVER_MISSING_MONTH_DAYS = True
ALLOW_PARTIAL_EXPORT = True
""" + DATE_HELPER + """
SCRAPE_FROM, SCRAPE_TO = resolve_reporting_range(
    REPORT_MONTH, DATE_MODE, SELECTED_DAY, DATE_FROM, DATE_TO,
    earliest='2026-08-18',
)
EXPORT_FROM, EXPORT_TO = resolve_monthly_export_range(REPORT_MONTH, SCRAPE_TO, earliest='2026-08-18')
OUTPUT_FILENAME = monthly_filename('outlet_visit', REPORT_MONTH)
print({'report_month': REPORT_MONTH, 'scrape_from': SCRAPE_FROM,
       'scrape_to': SCRAPE_TO, 'output': OUTPUT_FILENAME})
"""),
    markdown("## 3. Load Outlet Visit settings"),
    code("""
from getpass import getpass
from openpyxl import load_workbook

from banner_tracker.database import Database
from banner_tracker.outlet_visit_exporter import export_outlet_visit
from banner_tracker.settings import Settings
from banner_tracker.telegram_service import TelegramBannerTracker, local_day_range

settings = Settings.load(require_telegram=True)
settings.ensure_directories()
db = Database(settings.database_path)
print({'database': str(settings.database_path), 'output': OUTPUT_FILENAME})
"""),
    markdown("## 4. Connect and validate all 65 Execution groups"),
    code("""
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
outlet_tracker = None
if not missing_ranges:
    print('FAST MODE: all selected Outlet Visit days are complete; Telegram login skipped.')
else:
    print({'outlet_ranges_to_scrape': missing_ranges})
    previous_tracker = globals().get('outlet_tracker')
    if previous_tracker is not None:
        try:
            await previous_tracker.disconnect()
        except Exception:
            pass
    outlet_tracker = TelegramBannerTracker(settings, db)
    await outlet_tracker.start(
        code_callback=lambda: input('Telegram login code: ').strip(),
        password_callback=lambda: getpass('Telegram 2FA password: '),
    )
    if len(db.groups()) != settings.expected_groups:
        discovery = await outlet_tracker.discover_groups()
        valid = [row for row in discovery if row.get('status') == 'OK']
        if len(valid) != settings.expected_groups:
            raise RuntimeError(f'Expected 65 valid Execution groups, found {len(valid)}.')
    print(f'Validated Execution groups: {len(db.groups())}')
"""),
    markdown("## 5. Scrape only Outlet Visit for the selected day or range"),
    code("""
scrape_result = {'ranges': len(missing_ranges), 'errors': 0, 'messages': 0}
for range_from, range_to in missing_ranges:
    telegram_from, telegram_to = local_day_range(range_from, range_to, settings.timezone)
    part = await outlet_tracker.backfill(
        telegram_from, telegram_to, force=True, track='OUTLET_VISIT', update_checkpoint=False,
    )
    scrape_result['errors'] += part.get('errors', 0)
    scrape_result['messages'] += part.get('messages', 0)
print(scrape_result)
if scrape_result.get('errors') and not ALLOW_PARTIAL_EXPORT:
    raise RuntimeError(f"Outlet Visit scrape had {scrape_result['errors']} group error(s).")
"""),
    markdown("## 6. Rebuild and export Outlet Visit"),
    code("""
rebuild_result = db.rebuild_outlet_visits(EXPORT_FROM, EXPORT_TO)
output = settings.export_dir / OUTPUT_FILENAME
exported = export_outlet_visit(
    db, output, EXPORT_FROM, EXPORT_TO, settings.staff_master_path
)
print('Rebuild:', rebuild_result)
print('OUTLET VISIT EXCEL:', exported.resolve())
"""),
    markdown("## 7. Check the generated workbook"),
    code("""
workbook = load_workbook(exported, read_only=True, data_only=False)
expected_sheets = ['Outlet_Visit', 'Detail Clean Data', 'Summary', 'Daily Summary', 'Summary By Date']
if workbook.sheetnames != expected_sheets:
    raise RuntimeError(f'Unexpected Outlet Visit sheets: {workbook.sheetnames}')
daily = workbook['Daily Summary']
by_date = workbook['Summary By Date']
summary = workbook['Summary']
daily_identity = [daily.cell(5, column).value for column in range(1, 9)]
by_date_identity = [by_date.cell(6, column).value for column in range(1, 6)]
if daily_identity != ['Date', 'Region', 'Dealer', 'Telegram Name', 'Name', 'ID', 'District', 'Commune']:
    raise RuntimeError(f'Unexpected Daily Summary columns: {daily_identity}')
if by_date_identity != ['Region', 'Dealer', 'Name', 'District', 'Commune']:
    raise RuntimeError(f'Unexpected Summary By Date columns: {by_date_identity}')
if by_date['A4'].value != 'WEEKLY PROGRESS':
    raise RuntimeError('Summary By Date is missing the visible WEEKLY PROGRESS row.')
grand_total_row = next(
    row for row in range(7, by_date.max_row + 1)
    if by_date.cell(row, 1).value == 'GRAND TOTAL'
)
requested_metrics = [
    'Emergency Outlet', 'Attacking Stock Outlet', 'Tour Program Outlet',
    'Key Wholesale', 'Water', 'C-Cola', 'Ize PET 300mL', 'Ize PET 1500mL',
]
for week_offset, week_label in enumerate(['W1', 'W2', 'W3', 'W4', 'W5']):
    start_column = 6 + week_offset * len(requested_metrics)
    if by_date.cell(5, start_column).value != week_label:
        raise RuntimeError(f'Summary By Date is missing {week_label}.')
    progress_formula = str(by_date.cell(4, start_column).value or '')
    if not progress_formula.startswith('=') or not progress_formula.endswith(str(grand_total_row)):
        raise RuntimeError(
            f'Progress for {week_label} is not linked to Grand Total: '
            f'{progress_formula}'
        )
    actual_metrics = [
        by_date.cell(6, start_column + offset).value
        for offset in range(len(requested_metrics))
    ]
    if actual_metrics != requested_metrics:
        raise RuntimeError(
            f'Wrong Summary By Date metrics for {week_label}: {actual_metrics}'
        )
daily_headers = [daily.cell(5, column).value for column in range(1, daily.max_column + 1)]
if 'Total' in daily_headers or 'Total Outlet' not in daily_headers:
    raise RuntimeError(f'Daily Summary must keep Total Outlet and remove Total: {daily_headers}')
if by_date.cell(6, by_date.max_column).value != 'Total Outlet':
    raise RuntimeError('Summary By Date must end with Total Outlet.')
if 'Remark Issues' in [by_date.cell(6, column).value for column in range(1, by_date.max_column + 1)]:
    raise RuntimeError('Summary By Date must not contain Remark Issues.')
summary_headers = [summary.cell(5, column).value for column in range(1, summary.max_column + 1)]
if summary_headers[-1] != 'Total Outlet' or 'Total' in summary_headers:
    raise RuntimeError(f'Summary must end with Total Outlet and remove Total: {summary_headers}')
summary_total_formula = str(summary.cell(6, summary.max_column).value or '')
if not summary_total_formula.startswith('=COUNTIFS') or '$P$2' not in summary_total_formula or '$Q$2' not in summary_total_formula:
    raise RuntimeError(f'Summary Total Outlet must count completed form + pin pairs: {summary_total_formula}')
for sheet, id_column, start_row in ((daily, 6, 6), (by_date, 5, 7)):
    blank_ids = sum(
        sheet.cell(row, id_column).value in (None, '')
        for row in range(start_row, sheet.max_row + 1)
        if not str(sheet.cell(row, 1).value or '').startswith('TOTAL')
        and sheet.cell(row, 1).value != 'GRAND TOTAL'
    )
    if blank_ids:
        raise RuntimeError(f'{sheet.title} has {blank_ids} blank Telegram IDs.')
print({'sheets': workbook.sheetnames, 'outlet_rows': max(0, workbook['Outlet_Visit'].max_row - 1)})
workbook.close()
"""),
    markdown("## 8. Disconnect safely"),
    code("""
if outlet_tracker is not None:
    await outlet_tracker.disconnect()
print('Telegram disconnected safely.')
"""),
]


product_cells = [
    markdown("""
# Product Display Track — 65 Execution Groups

Scrape all 65 dealer Execution groups for the selected month, day or range.
Detail includes the entered * Product Display value and Image links to verified photo messages or
albums in the original group. Image remains blank when no caption, album or
reply relation identifies a photo. Regional total rows are removed; GRAND TOTAL remains.
Keep FORCE_LIVE_SCRAPE=True for the first run to collect photo links.
"""),
    markdown("## 1. Install packages"),
    code("%pip install -q -r requirements.txt"),
    markdown("## 2. Select the Product Display scrape window"),
    code("""
REPORT_MONTH = '2026-09'
DATE_MODE = 'range'
SELECTED_DAY = ''
DATE_FROM = '2026-09-01'               # used only when DATE_MODE = 'range'
DATE_TO = '2026-09-30'                 # inclusive; used only when DATE_MODE = 'range'
FORCE_LIVE_SCRAPE = True
AUTO_RECOVER_MISSING_MONTH_DAYS = False
ALLOW_PARTIAL_EXPORT = True
""" + DATE_HELPER + """
SCRAPE_FROM, SCRAPE_TO = resolve_reporting_range(
    REPORT_MONTH, DATE_MODE, SELECTED_DAY, DATE_FROM, DATE_TO,
    earliest='2026-08-01',
)
EXPORT_FROM, EXPORT_TO = resolve_monthly_export_range(REPORT_MONTH, SCRAPE_TO, earliest='2026-08-01')
OUTPUT_FILENAME = monthly_filename('product_display', REPORT_MONTH)
print({'report_month': REPORT_MONTH, 'scrape_from': SCRAPE_FROM,
       'scrape_to': SCRAPE_TO, 'output': OUTPUT_FILENAME})
"""),
    markdown("## 3. Load Product Display settings"),
    code("""
from getpass import getpass
from openpyxl import load_workbook

from banner_tracker.database import Database
from banner_tracker.product_display_exporter import export_product_display
from banner_tracker.settings import Settings
from banner_tracker.telegram_service import TelegramBannerTracker, local_day_range

settings = Settings.load(require_telegram=True)
settings.ensure_directories()
db = Database(settings.database_path)
print({'required_execution_groups': 65, 'output': OUTPUT_FILENAME})
"""),
    markdown("## 4. Connect and validate all 65 Execution groups"),
    code("""
selected_ranges = db.missing_track_ranges(
    'PRODUCT_DISPLAY', SCRAPE_FROM, SCRAPE_TO, force=FORCE_LIVE_SCRAPE
)
recovery_ranges = (
    db.missing_track_ranges('PRODUCT_DISPLAY', EXPORT_FROM, EXPORT_TO)
    if AUTO_RECOVER_MISSING_MONTH_DAYS else []
)
missing_ranges = []
for required_range in recovery_ranges + selected_ranges:
    if required_range not in missing_ranges:
        missing_ranges.append(required_range)
product_tracker = None
if not missing_ranges:
    print('FAST MODE: all selected Product Display days are complete; Telegram login skipped.')
else:
    print({'product_display_ranges_to_scrape': missing_ranges})
    previous_tracker = globals().get('product_tracker')
    if previous_tracker is not None:
        try:
            await previous_tracker.disconnect()
        except Exception:
            pass
    product_tracker = TelegramBannerTracker(settings, db)
    await product_tracker.start(
        code_callback=lambda: input('Telegram login code: ').strip(),
        password_callback=lambda: getpass('Telegram 2FA password: '),
    )
    discovery = await product_tracker.discover_product_display_group()
    product_groups = [dict(row) for row in db.product_display_groups()]
    from banner_tracker.groups import EXPECTED_REGION_DEALERS
    actual = {(row['region'], row['dealer']) for row in product_groups}
    if len(product_groups) != 65 or actual != EXPECTED_REGION_DEALERS:
        raise RuntimeError(f"Expected all 65 Execution groups. Missing: {sorted(EXPECTED_REGION_DEALERS - actual)}")
    print({'validated_execution_groups': len(product_groups)})
"""),
    markdown("## 5. Scrape Product Display for the selected day or range"),
    code("""
scrape_result = {'ranges': len(missing_ranges), 'errors': 0, 'messages': 0}
for range_from, range_to in missing_ranges:
    telegram_from, telegram_to = local_day_range(range_from, range_to, settings.timezone)
    part = await product_tracker.backfill_product_display(
        telegram_from, telegram_to, force=True, update_checkpoint=False,
    )
    scrape_result['errors'] += part.get('errors', 0)
    scrape_result['messages'] += part.get('messages', 0)
print(scrape_result)
if scrape_result.get('errors') and not ALLOW_PARTIAL_EXPORT:
    raise RuntimeError('Product Display scrape had an error. Review the message above and rerun.')
"""),
    markdown("## 6. Rebuild and export Product Display totals"),
    code("""
rebuild_result = db.rebuild_product_display(EXPORT_FROM, EXPORT_TO)
gps_result = db.rebuild_product_display_gps_links(EXPORT_FROM, EXPORT_TO)
output = settings.export_dir / OUTPUT_FILENAME
template = settings.template_path.parent / 'Template_Product_Display.xlsx'
exported = export_product_display(
    db, template, output, EXPORT_FROM, EXPORT_TO, settings.staff_master_path
)
print('Rebuild:', rebuild_result)
print('GPS recovery:', gps_result)
print('PRODUCT DISPLAY EXCEL:', exported.resolve())
"""),
    markdown("## 7. Check * Product Display, Image, GPS and GRAND TOTAL"),
    code("""
workbook = load_workbook(exported, data_only=False, read_only=True)
required_labels = {'GRAND TOTAL'}
for sheet_name in ('Detail', 'Summary', 'Performance'):
    sheet = workbook[sheet_name]
    labels = {str(row[0].value or '').strip() for row in sheet.iter_rows()}
    missing = sorted(required_labels - labels)
    if missing:
        raise RuntimeError(f'{sheet_name} is missing total labels: {missing}')
    if any(label.startswith('TOTAL R') for label in labels):
        raise RuntimeError(f'{sheet_name} still contains regional total rows')
    print(f'{sheet_name}: GRAND TOTAL OK; regional totals removed')
performance = workbook['Performance']
performance_headers = [
    performance.cell(5, column).value
    for column in range(1, performance.max_column + 1)
]
expected_identity_headers = ['Region', 'Dealer', 'Telegram Name', 'Name', 'ID', 'Commune']
if performance_headers[:6] != expected_identity_headers or 'Username' in performance_headers:
    raise RuntimeError(f'Unexpected Performance identity columns: {performance_headers[:6]}')
blank_ids = sum(
    performance.cell(row, 5).value in (None, '')
    for row in range(6, performance.max_row + 1)
    if not str(performance.cell(row, 1).value or '').startswith('TOTAL')
    and performance.cell(row, 1).value != 'GRAND TOTAL'
)
if blank_ids:
    raise RuntimeError(f'Performance has {blank_ids} blank Telegram IDs.')
print('Performance columns: Telegram Name, Name, ID, Commune — OK')
detail = workbook['Detail']
if [detail.cell(1, c).value for c in (7, 8)] != ['* Product Display', 'Image']:
    raise RuntimeError('* Product Display and Image columns are missing')
detail_rows = list(detail.iter_rows(min_row=2, values_only=True))
data_rows = [row for row in detail_rows if hasattr(row[0], 'year')]
invalid_product_values = [row[5] for row in data_rows if row[5] != 1]
if invalid_product_values:
    raise RuntimeError(
        f'Product Display detail must contain numeric 1 only; found: '
        f'{sorted({str(value) for value in invalid_product_values})}'
    )
partial_gps = [row for row in data_rows if (row[8] is None) != (row[9] is None)]
if partial_gps:
    raise RuntimeError(f'Product Display has {len(partial_gps)} rows with only Lat or only Lon.')
with_gps = sum(row[8] is not None and row[9] is not None for row in data_rows)
print({'product_display_rows': len(data_rows), 'rows_with_lat_lon': with_gps,
       'rows_without_map_message': len(data_rows) - with_gps})
workbook.close()
"""),
    markdown("## 8. Disconnect safely"),
    code("""
if product_tracker is not None:
    await product_tracker.disconnect()
print('Telegram disconnected safely.')
"""),
]


combined_cells = [
    markdown("""
# Combined Tracking Summary — Automatic Monthly Mode

Run the three source notebooks first so their Excel files are current. This notebook does not
scrape Telegram. It automatically locates the Banner, Outlet Visit, and Product Display
workbooks for the selected `REPORT_MONTH`.
"""),
    markdown("## 1. Install packages"),
    code("%pip install -q -r requirements.txt"),
    markdown("## 2. Select the Combined Summary reporting window"),
    code("""
REPORT_MONTH = '2026-09'
DATE_MODE = 'single_day'
SELECTED_DAY = '2026-09-17'
DATE_FROM = ''               # used only when DATE_MODE = 'range'
DATE_TO = ''                 # inclusive; used only when DATE_MODE = 'range'
FORCE_LIVE_SCRAPE = True
AUTO_RECOVER_MISSING_MONTH_DAYS = True
ALLOW_PARTIAL_EXPORT = True
""" + DATE_HELPER + """
SCRAPE_FROM, SCRAPE_TO = resolve_reporting_range(
    REPORT_MONTH, DATE_MODE, SELECTED_DAY, DATE_FROM, DATE_TO,
    earliest='2026-08-01',
)
REPORT_FROM, REPORT_TO = resolve_monthly_export_range(REPORT_MONTH, SCRAPE_TO, earliest='2026-08-01')
BANNER_OUTPUT_FILENAME = monthly_filename('banner', REPORT_MONTH)
OUTLET_OUTPUT_FILENAME = monthly_filename('outlet_visit', REPORT_MONTH)
PRODUCT_OUTPUT_FILENAME = monthly_filename('product_display', REPORT_MONTH)
COMBINED_OUTPUT_FILENAME = monthly_filename('combined_summary', REPORT_MONTH)
print({'report_month': REPORT_MONTH, 'report_from': REPORT_FROM,
       'report_to': REPORT_TO, 'output': COMBINED_OUTPUT_FILENAME})
"""),
    markdown("## 3. Load settings and locate the three source workbooks"),
    code("""
from openpyxl import load_workbook

from banner_tracker.combined_summary_exporter import export_combined_summary
from banner_tracker.database import Database
from banner_tracker.settings import Settings

settings = Settings.load(require_telegram=False)
settings.ensure_directories()
db = Database(settings.database_path)
banner_source = settings.export_dir / BANNER_OUTPUT_FILENAME
outlet_source = settings.export_dir / OUTLET_OUTPUT_FILENAME
product_source = settings.export_dir / PRODUCT_OUTPUT_FILENAME
sources = [banner_source, outlet_source, product_source]
missing = [str(path) for path in sources if not path.is_file()]
if missing:
    raise FileNotFoundError(
        'Run the Banner, Outlet Visit, and Product Display notebooks first. Missing: '
        + ', '.join(missing)
    )
print('Source workbooks:')
for source_path in sources:
    print('  ', source_path.resolve())
"""),
    markdown("## 4. Export the Combined Tracking Summary"),
    code("""
output = settings.export_dir / COMBINED_OUTPUT_FILENAME
exported = export_combined_summary(
    db,
    output,
    REPORT_FROM,
    REPORT_TO,
    banner_start_date=REPORT_FROM,
    outlet_start_date=max(REPORT_FROM, '2026-08-18'),
    product_start_date=REPORT_FROM,
    banner_workbook=banner_source,
    outlet_workbook=outlet_source,
    product_workbook=product_source,
)
print('COMBINED TRACKING SUMMARY EXCEL:', exported.resolve())
"""),
    markdown("## 5. Check the generated workbook"),
    code("""
workbook = load_workbook(exported, read_only=True, data_only=False)
if workbook.sheetnames != ['Combined Summary']:
    raise RuntimeError(f'Unexpected Combined Summary sheets: {workbook.sheetnames}')
sheet = workbook['Combined Summary']
print({'sheet': sheet.title, 'rows': sheet.max_row, 'columns': sheet.max_column})
workbook.close()
"""),
]

market_cells = [
    markdown("""
# Nationwide P&SE Market Activities

This notebook scrapes only the exact Telegram group
`Nationwide_P&SE Team Activities, Market`. It exports `N.`, `Sender_Name`,
`Timestamp`, complete `Text`, `Dealer`, `Outlet Name`, `Latitude`, `Longitude`,
and `Product Display`, matching the supplied worksheet layout.
Location pins are matched by direct reply first, then same sender/time, then
one unambiguous pin inside the forwarded form bundle.
"""),
    markdown("## 1. Install packages"),
    code("%pip install -q -r requirements.txt"),
    markdown("## 2. Select the reporting window"),
    code("""
REPORT_MONTH = '2026-09'
DATE_MODE = 'month_to_date'  # 'month_to_date', 'single_day', or 'range'
SELECTED_DAY = ''
DATE_FROM = ''
DATE_TO = ''
GROUP_NAME = 'Nationwide_P&SE Team Activities, Market'
""" + DATE_HELPER + """
SCRAPE_FROM, SCRAPE_TO = resolve_reporting_range(
    REPORT_MONTH, DATE_MODE, SELECTED_DAY, DATE_FROM, DATE_TO,
    earliest='2026-09-01',
)
OUTPUT_FILENAME = f"Market Activities in {month_start(REPORT_MONTH):%b'%y}.xlsx"
print({'group': GROUP_NAME, 'scrape_from': SCRAPE_FROM,
       'scrape_to': SCRAPE_TO, 'output': OUTPUT_FILENAME})
"""),
    markdown("## 3. Connect to Telegram and find the exact group"),
    code("""
from getpass import getpass
from openpyxl import load_workbook

from banner_tracker.database import Database
from banner_tracker.market_activities import (
    MARKET_HEADERS, export_market_activities, find_exact_market_group,
    scrape_market_activities,
)
from banner_tracker.settings import Settings
from banner_tracker.telegram_service import TelegramBannerTracker, local_day_range

settings = Settings.load(require_telegram=True)
settings.ensure_directories()
db = Database(settings.database_path)
previous_tracker = globals().get('market_tracker')
if previous_tracker is not None:
    try:
        await previous_tracker.disconnect()
    except Exception:
        pass
market_tracker = TelegramBannerTracker(settings, db)
await market_tracker.start(
    code_callback=lambda: input('Telegram login code: ').strip(),
    password_callback=lambda: getpass('Telegram 2FA password: '),
)
market_group = await find_exact_market_group(market_tracker.client, GROUP_NAME)
print({'group_id': int(market_group.id), 'group_name': market_group.name})
"""),
    markdown("## 4. Scrape forms and match location pins"),
    code("""
telegram_from, telegram_to = local_day_range(SCRAPE_FROM, SCRAPE_TO, settings.timezone)
market_records = await scrape_market_activities(
    market_tracker.client, int(market_group.id), telegram_from, telegram_to,
    timezone_name=settings.timezone,
    gps_window_minutes=settings.gps_window_minutes,
)
print({
    'forms': len(market_records),
    'gps_matched': sum(record.latitude is not None for record in market_records),
    'gps_missing': sum(record.latitude is None for record in market_records),
})
"""),
    markdown("## 5. Export Excel"),
    code("""
output = settings.export_dir / OUTPUT_FILENAME
exported = export_market_activities(market_records, output)
print('MARKET ACTIVITIES EXCEL:', exported.resolve())
"""),
    markdown("## 6. Validate and disconnect"),
    code("""
workbook = load_workbook(exported, read_only=True, data_only=False)
sheet = workbook['Market Activities']
headers = [sheet.cell(1, column).value for column in range(1, 10)]
if headers != MARKET_HEADERS:
    raise RuntimeError(f'Unexpected Market Activities columns: {headers}')
if sheet.max_row != len(market_records) + 1:
    raise RuntimeError('Export row count does not match scraped form count.')
print({'sheet': sheet.title, 'data_rows': sheet.max_row - 1, 'columns': headers})
workbook.close()
await market_tracker.disconnect()
"""),
]


outputs = {
    "Banner_Tracking_Jupyter.ipynb": banner_cells,
    "Outlet_Visit_Jupyter.ipynb": outlet_cells,
    "Product_Display_Track_Jupyter.ipynb": product_cells,
    "Combined_Tracking_Summary_Jupyter.ipynb": combined_cells,
    "Market_Activities_Jupyter.ipynb": market_cells,
}

for filename, cells in outputs.items():
    path = ROOT / filename
    path.write_text(
        json.dumps(notebook(cells), ensure_ascii=False, indent=1) + "\n",
        encoding="utf-8",
    )
    print(path)

# Keep Report GP independently runnable and make sure Outlet Visit never owns
# the Report GP export path.
from update_outlet_report_gp_notebook import build_report_gp_notebook, split_outlet_notebook

split_outlet_notebook()
build_report_gp_notebook()
print(ROOT / "Report_GP_Jupyter.ipynb")
