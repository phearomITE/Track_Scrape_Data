"""Repair an export without scraping Telegram or overwriting its source."""
from pathlib import Path
import argparse
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from banner_tracker.excel_link_repair import repair_workbook


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--file', required=True, type=Path)
    parser.add_argument('--database', type=Path, help='Existing SQLite cache; required to recover links already removed by Excel')
    parser.add_argument('--output', type=Path, help='Defaults to <original name>_Fixed.xlsx')
    args = parser.parse_args()
    output = args.output or args.file.with_name(args.file.stem + '_Fixed.xlsx')
    result = repair_workbook(args.file, output, args.database)
    print(result)
    print('FIXED EXCEL:', output.resolve())
    if result['unmatched_images_cleared']:
        print('Some photo IDs were unavailable. Re-scrape the selected dates to collect these links.')


if __name__ == '__main__':
    main()
