"""Export the scheduled Telegram reports through the previous Cambodia day."""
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
DAILY_LOCATION_REPORTS = {
    'Critical Location': 'critical_location_scraper.py',
    'Engagement Project': 'engagement_project_scraper.py',
}
LOCATION_PROGRESS = ROOT / 'data' / 'daily_location_progress.json'


def commands(today, location_progress=None):
    report_day = today - timedelta(days=1)
    end = report_day.isoformat()
    start = report_day.replace(day=1).isoformat()
    month = end[:7]
    plan = [
        ('Banner scrape', ['main.py', 'scrape_banner_daily', '--report-date', end]),
        ('Banner export', ['main.py', 'export', '--from', start, '--to', end]),
        ('Calendar', ['calendar_scraper.py', '--report-month', month,
                      '--date-mode', 'month_to_date', '--date-to', end]),
        ('Parasol', ['parasol_scraper.py', '--from-date', start, '--to-date', end,
                     '--export-path', f'exports/CMFB_Parasol_2027_Tracking in {month}.xlsx']),
        ('Wall Banner', ['signage_scraper.py', '--from-date', start, '--to-date', end,
                         '--output', f'exports/CMFB_Signage_Wall_Banner in {month}.xlsx']),
        ('Cooler Box 22L', ['cooler_box_scraper.py', '--from-date', start, '--to-date', end,
                            '--report-month', month,
                            '--output', f'exports/CMFB_Cooler_Box_22L_Tracking in {month}.xlsx']),
    ]
    for label, script in DAILY_LOCATION_REPORTS.items():
        day = report_day - timedelta(days=1)
        if location_progress and label in location_progress:
            last = datetime.fromisoformat(location_progress[label]).date()
            day = min(day, last + timedelta(days=1))
        while day <= report_day:
            plan.append((label, [script, '--live-locations', '--date', day.isoformat()]))
            day += timedelta(days=1)
    return plan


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
    progress = json.loads(LOCATION_PROGRESS.read_text(encoding='utf-8')) if LOCATION_PROGRESS.exists() else {}
    plan = commands(today, progress)
    if args.dry_run:
        print(json.dumps(plan, indent=2))
        return 0
    asyncio.run(check_session())
    if args.check_session:
        print('Telegram session is authorized.')
        return 0
    failures = []
    banner_failed = False
    location_failed = set()
    for label, command in plan:
        if label in DAILY_LOCATION_REPORTS:
            previous = datetime.fromisoformat(command[-1]).date() - timedelta(days=1)
            progress.setdefault(label, previous.isoformat())
    save_location_progress(progress)
    for label, command in plan:
        if label == 'Banner export' and banner_failed:
            continue
        is_location = label in DAILY_LOCATION_REPORTS
        report_label = f'{label} ({command[-1]})' if is_location else label
        print(f'Running {report_label}', flush=True)
        try:
            result = subprocess.run([sys.executable, '-u', *command], cwd=ROOT,
                                    stdin=subprocess.DEVNULL, timeout=14400)
            failed = result.returncode != 0
        except (OSError, subprocess.TimeoutExpired) as exc:
            print(f'{report_label} failed. {exc}', flush=True)
            failed = True
        if failed:
            failures.append(report_label)
            if is_location:
                location_failed.add(label)
                # Record the gap even if the first run fails before a checkpoint exists.
                previous = (datetime.fromisoformat(command[-1]).date() - timedelta(days=1)).isoformat()
                progress[label] = min(progress.get(label, previous), previous)
        elif is_location and label not in location_failed:
            progress[label] = max(progress.get(label, ''), command[-1])
        if is_location:
            save_location_progress(progress)
        if label == 'Banner scrape':
            banner_failed = failed
    if failures:
        print('Failed reports: ' + ', '.join(failures), flush=True)
        return 1
    print('All seven reports exported successfully.', flush=True)
    return 0


def save_location_progress(progress):
    LOCATION_PROGRESS.parent.mkdir(parents=True, exist_ok=True)
    staged = LOCATION_PROGRESS.with_suffix('.tmp')
    staged.write_text(json.dumps(progress, indent=2), encoding='utf-8')
    staged.replace(LOCATION_PROGRESS)


if __name__ == '__main__':
    raise SystemExit(main())
