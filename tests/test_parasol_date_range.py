import json
from pathlib import Path

import openpyxl
import pytest

from banner_tracker.parasol_exporter import export_parasol_workbook, load_parasol_reports_from_workbook
from banner_tracker.parasol_parser import ParasolReport

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / 'templates/Template_Parasol_Tracking.xlsx'


def report(day):
    return ParasolReport(region='R1', dealer='CA1', outlet_name=f'Shop {day}',
                         message_id=day, message_date=f'2026-11-{day:02d} 10:00:00',
                         day=str(day), month='Nov', posm='Parasol 1', total_parasol=1)


@pytest.mark.parametrize('mode, expected_start, merge', [
    ('range', '2026-12-01', False),
    ('single_day', '2026-12-01', True),
])
def test_notebook_export_window(mode, expected_start, merge):
    nb = json.loads((ROOT / 'Parasol_Tracking_Jupyter.ipynb').read_text(encoding='utf-8'))
    source = ''.join(nb['cells'][4]['source'])
    source = source.replace("DATE_MODE = 'range'", f"DATE_MODE = '{mode}'")
    source = source.replace("SELECTED_DAY = ''", "SELECTED_DAY = '2026-12-04'")
    scope = {}
    exec(source, scope)
    assert (scope['EXPORT_FROM'], scope['EXPORT_TO']) == (expected_start, '2026-12-04')
    assert scope['MERGE_EXISTING'] is merge
    assert 'merge_existing=MERGE_EXISTING' in ''.join(nb['cells'][12]['source'])


@pytest.mark.parametrize('explicit_export_bounds', [False, True])
def test_range_excludes_saved_and_incoming_day_18(tmp_path, explicit_export_bounds):
    output = tmp_path / 'selected.xlsx'
    export_parasol_workbook(TEMPLATE, output, [report(18)])
    bounds = dict(export_from='2026-11-26', export_to='2026-11-30') if explicit_export_bounds else {}
    export_parasol_workbook(TEMPLATE, output,
                            [report(d) for d in (18, 25, 26, 27, 28, 29, 30)] + [ParasolReport(dealer='CA1')],
                            date_from='2026-11-26', date_to='2026-11-30',
                            merge_existing=True, **bounds)
    loaded = load_parasol_reports_from_workbook(output)
    assert [r.message_id for r in loaded] == [26, 27, 28, 29, 30]
    wb = openpyxl.load_workbook(output)
    assert wb['Calendar(R1-R8)'].cell(4, 3).value == 'From 26/11/2026 ==> 30/11/2026'
    assert wb['_Banner_Formula_Data'].max_row == 6
    wb.close()


def test_empty_range_clears_template_rows(tmp_path):
    seeded = tmp_path / 'seeded.xlsx'
    export_parasol_workbook(TEMPLATE, seeded, [report(18)])
    output = tmp_path / 'empty.xlsx'
    export_parasol_workbook(seeded, output, [report(18)],
                            date_from='2026-11-26', date_to='2026-11-30')
    assert load_parasol_reports_from_workbook(output) == []
    wb = openpyxl.load_workbook(output)
    assert wb['_Banner_Formula_Data'].cell(2, 1).value is None
    wb.close()
