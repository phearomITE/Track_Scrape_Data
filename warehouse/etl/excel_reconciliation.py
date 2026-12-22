"""Compare the actual formula-backed workbook with warehouse message quantities."""
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
import re

from openpyxl import load_workbook

BRANDS = ['CBC', 'CB 4.4', 'CB Black', 'CB Lite', 'C-Cola', 'C-ED', 'C-Sport',
          'CB Wedding', 'Dazz', 'DAZZ ZERO', 'Exprez', 'Wurkz Ice', 'Wurkz', 'Water', 'IZE']


def workbook_quantities(path):
    wb = load_workbook(Path(path), read_only=False, data_only=False)
    try:
        ws = wb['Deployed_Telegram']
        header = next((r for r in range(1, 21)
                       if {'Dealer', 'Message ID', 'Message date'}.issubset(
                           {str(c.value).strip() for c in ws[r]})), None)
        if header is None:
            raise ValueError('Deployed_Telegram headers not found')
        columns = {str(c.value).strip(): c.column for c in ws[header]}
        support = wb['_Banner_Formula_Data'] if '_Banner_Formula_Data' in wb.sheetnames else None
        quantities = defaultdict(int)
        dates = []
        for r in range(header+1, ws.max_row+1):
            submitted = ws.cell(r, columns['Message date']).value
            dealer = str(ws.cell(r, columns['Dealer']).value or '').strip().upper()
            mid = ws.cell(r, columns['Message ID']).value
            if not submitted or not dealer or mid in (None, ''):
                continue
            day = submitted.date() if isinstance(submitted, datetime) else (
                submitted if isinstance(submitted, date) else date.fromisoformat(str(submitted)[:10]))
            dates.append(day)
            for brand in BRANDS:
                column = columns.get(brand) or columns.get('Dazz Zero' if brand == 'DAZZ ZERO' else brand)
                if column is None:
                    continue
                value = ws.cell(r, column).value
                if isinstance(value, str) and value.startswith('='):
                    ref = re.search(r"'_Banner_Formula_Data'!\$?([A-Z]+)\$?(\d+)", value)
                    if ref is None or support is None:
                        raise ValueError(f'Cannot resolve quantity formula at {ws.cell(r,column).coordinate}')
                    value = support[f'{ref.group(1)}{ref.group(2)}'].value
                if value in (None, ''):
                    continue
                quantity = int(value)
                if quantity:
                    quantities[(day.isoformat(), dealer, int(mid), brand)] += quantity
        if not dates:
            raise ValueError('Workbook has no dated Telegram reports')
        return dict(quantities), min(dates), max(dates)
    finally:
        wb.close()


def warehouse_quantities(rows):
    quantities = defaultdict(int)
    for row in rows:
        day = str(row['Date'])[:10]
        for brand in BRANDS:
            quantity = int(row.get(brand) or 0)
            if quantity:
                quantities[(day, str(row['Dealer']).strip().upper(), int(row['Message ID']), brand)] += quantity
    return dict(quantities)


def compare_quantities(expected, actual):
    differences = [dict(date=k[0], dealer=k[1], message_id=k[2], brand=k[3],
                        excel=expected.get(k,0), warehouse=actual.get(k,0))
                   for k in sorted(expected.keys() | actual.keys())
                   if expected.get(k,0) != actual.get(k,0)]
    return dict(status='FAIL' if differences else 'PASS', excel_total=sum(expected.values()),
                warehouse_total=sum(actual.values()), differences=differences)
