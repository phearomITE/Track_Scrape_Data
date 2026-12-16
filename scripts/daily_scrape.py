"""Export the four Telegram reports through the previous Cambodia day."""
import argparse
import asyncio
from datetime import datetime, timedelta
import json
from pathlib import Path
import subprocess
import sys
from zoneinfo import ZoneInfo

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))


def commands(today):
    report_day = today - timedelta(days=1)
    end = report_day.isoformat()
    start = report_day.replace(day=1).isoformat()
    month = end[:7]
    return [
        ('Banner scrape', ['main.py', 'scrape_banner_daily', '--report-date', end]),
        ('Banner export', ['main.py', 'export', '--from', start, '--to', end]),
        ('Calendar', ['calendar_scraper.py', '--report-month', month,
                      '--date-mode', 'month_to_date', '--date-to', end]),
        ('Parasol', ['parasol_scraper.py', '--from-date', start, '--to-date', end,
                     '--export-path', f'exports/CMFB_Parasol_2027_Tracking in {month}.xlsx']),
        ('Wall Banner', ['signage_scraper.py', '--from-date', start, '--to-date', end,
                         '--output', f'exports/CMFB_Signage_Wall_Banner in {month}.xlsx']),
    ]


async def check_session():
    from banner_tracker.settings import Settings
    from telethon import TelegramClient
    settings = Settings.load(require_telegram=True)
    client = TelegramClient(str(settings.session_path), settings.api_id, settings.api_hash)
    await client.connect()
    try:
        if not await client.is_user_authorized():
            raise RuntimeError('Telegram login required. Run main.py discover interactively first.')
    finally:
        await client.disconnect()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--dry-run', action='store_true')
    parser.add_argument('--check-session', action='store_true')
    args = parser.parse_args()
    today = datetime.now(ZoneInfo('Asia/Phnom_Penh')).date()
    plan = commands(today)
    if args.dry_run:
        print(json.dumps(plan, indent=2))
        return 0
    asyncio.run(check_session())
    if args.check_session:
        print('Telegram session is authorized.')
        return 0
    failures = []
    banner_failed = False
    for label, command in plan:
        if label == 'Banner export' and banner_failed:
            continue
        print(f'Running {label}', flush=True)
        try:
            result = subprocess.run([sys.executable, '-u', *command], cwd=ROOT,
                                    stdin=subprocess.DEVNULL, timeout=14400)
            failed = result.returncode != 0
        except (OSError, subprocess.TimeoutExpired) as exc:
            print(f'{label} failed. {exc}', flush=True)
            failed = True
        if failed:
            failures.append(label)
        if label == 'Banner scrape':
            banner_failed = failed
    if failures:
        print('Failed reports: ' + ', '.join(failures), flush=True)
        return 1
    print('All four reports exported successfully.', flush=True)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
