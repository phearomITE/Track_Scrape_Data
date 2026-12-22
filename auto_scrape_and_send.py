"""Automated Telegram scraper and report delivery runner.

Designed for unattended execution in GitHub Actions (when your PC is off)
or local/VPS scheduled runs. Scrapes the configured reports sequentially
(preventing concurrent Telethon SQLite session locks), updates monthly
workbooks with MTD persistence, and delivers the generated ``.xlsx`` files
plus a status summary to a Telegram user/chat ID (default: ``5400514256``).
"""
from __future__ import annotations

import argparse
import asyncio
import json
import mimetypes
import os
import shutil
import subprocess
import sys
import time
import urllib.error
import urllib.request
import uuid
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Callable
from zoneinfo import ZoneInfo

from banner_tracker.database import Database
from banner_tracker.parasol_exporter import export_parasol_workbook
from banner_tracker.reporting_period import monthly_filename
from banner_tracker.settings import Settings

ROOT = Path(__file__).resolve().parent
DEFAULT_TELEGRAM_TO = "5400514256"

EVENING_REPORT_KEYS = (
    "banner",
    "calendar",
    "parasol",
    "wall_banner",
    "cooler_box",
    "critical_location",
    "engagement_project",
    "engagement_live",
    "posm_live",
)
ALL_REPORT_KEYS = (*EVENING_REPORT_KEYS, "report_gp")

REPORT_LABELS = {
    "banner": "Banner",
    "calendar": "Calendar",
    "parasol": "Parasol",
    "wall_banner": "Wall Banner",
    "cooler_box": "Cooler Box 22L",
    "critical_location": "POSM Critical Location",
    "engagement_project": "Engagement Project",
    "engagement_live": "Engagement Live Location",
    "posm_live": "POSM Critical Live Location",
    "report_gp": "Report GP",
}


@dataclass(slots=True)
class ReportRunResult:
    key: str
    label: str
    status: str  # "OK", "SKIPPED", "FAILED"
    output_path: Path | None = None
    detail: str = ""
    duration_seconds: float = 0.0


def parse_report_selection(raw: str | None) -> list[str]:
    """Parse ``all`` or a comma-separated list of report keys/names."""
    if not raw or raw.strip().lower() == "all":
        return list(ALL_REPORT_KEYS)
    if raw.strip().lower() == "evening":
        return list(EVENING_REPORT_KEYS)

    aliases = {
        "banner": "banner",
        "calendar": "calendar",
        "parasol": "parasol",
        "wall": "wall_banner",
        "wall_banner": "wall_banner",
        "wall banner": "wall_banner",
        "signage": "wall_banner",
        "cooler": "cooler_box",
        "cooler_box": "cooler_box",
        "cooler box": "cooler_box",
        "cooler box 22l": "cooler_box",
        "critical": "critical_location",
        "critical_location": "critical_location",
        "posm critical location": "critical_location",
        "engagement": "engagement_project",
        "engagement_project": "engagement_project",
        "engagement project": "engagement_project",
        "engagement_live": "engagement_live",
        "engagement live": "engagement_live",
        "engagement live location": "engagement_live",
        "posm_live": "posm_live",
        "posm live": "posm_live",
        "posm critical live": "posm_live",
        "posm critical live location": "posm_live",
        "report_gp": "report_gp",
        "report gp": "report_gp",
    }
    selected: list[str] = []
    for part in raw.split(","):
        norm = " ".join(part.strip().lower().replace("-", " ").split())
        if not norm:
            continue
        key = aliases.get(norm) or aliases.get(norm.replace(" ", "_"))
        if key is None:
            raise ValueError(
                f"Unknown report name '{part.strip()}'. Valid options: {', '.join(ALL_REPORT_KEYS)}"
            )
        if key not in selected:
            selected.append(key)
    return selected


def _run_subprocess(cmd: list[str], *, cwd: Path = ROOT) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        cmd,
        cwd=str(cwd),
        text=True,
        capture_output=True,
        encoding="utf-8",
        errors="replace",
    )


def _banner_needs_month_backfill(db: Database, month_prefix: str) -> bool:
    """Return True when local SQLite has no Banner rows yet for ``YYYY-MM``."""
    try:
        rows = db.conn.execute(
            "SELECT COUNT(*) FROM banner_reports WHERE local_date LIKE ?",
            (f"{month_prefix}-%",),
        ).fetchone()
        return int(rows[0]) == 0
    except Exception:
        return True


def _run_banner(
    *,
    python_exe: str,
    settings: Settings,
    month_start: date,
    scrape_from: date,
    scrape_to: date,
    lookback_days: int,
    auto_backfill_if_missing: bool,
) -> Path:
    report_month = month_start.strftime("%Y-%m")
    output_path = settings.export_dir / monthly_filename("banner", report_month)
    db = Database(settings.database_path)
    has_groups = bool(db.groups())
    needs_backfill = auto_backfill_if_missing and _banner_needs_month_backfill(db, report_month)

    if not has_groups:
        res = _run_subprocess([python_exe, "main.py", "discover"])
        if res.returncode != 0:
            raise RuntimeError(f"Banner discover failed:\n{res.stdout}\n{res.stderr}")

    if needs_backfill:
        res = _run_subprocess(
            [
                python_exe,
                "main.py",
                "rescrape_aug26",
                "--from",
                month_start.isoformat(),
                "--to",
                scrape_to.isoformat(),
            ]
        )
    else:
        res = _run_subprocess(
            [
                python_exe,
                "main.py",
                "scrape_banner_daily",
                "--report-date",
                scrape_to.isoformat(),
                "--lookback-days",
                str(max(0, min(lookback_days, 7))),
            ]
        )
    if res.returncode != 0:
        raise RuntimeError(f"Banner scrape failed:\n{res.stdout}\n{res.stderr}")

    exp = _run_subprocess(
        [
            python_exe,
            "main.py",
            "export",
            "--from",
            month_start.isoformat(),
            "--to",
            scrape_to.isoformat(),
            "--output",
            str(output_path),
        ]
    )
    if exp.returncode != 0:
        raise RuntimeError(f"Banner export failed:\n{exp.stdout}\n{exp.stderr}")
    return output_path


def _run_calendar(
    *,
    python_exe: str,
    settings: Settings,
    month_start: date,
    scrape_from: date,
    scrape_to: date,
    auto_backfill_if_missing: bool,
) -> Path:
    report_month = month_start.strftime("%Y-%m")
    output_path = settings.export_dir / monthly_filename("calendar", report_month)
    eff_from = (
        month_start
        if (auto_backfill_if_missing and not output_path.is_file())
        else scrape_from
    )
    res = _run_subprocess(
        [
            python_exe,
            "calendar_scraper.py",
            "--report-month",
            report_month,
            "--date-mode",
            "range",
            "--date-from",
            eff_from.isoformat(),
            "--date-to",
            scrape_to.isoformat(),
            "--output",
            str(output_path),
        ]
    )
    if res.returncode != 0:
        raise RuntimeError(f"Calendar failed:\n{res.stdout}\n{res.stderr}")
    return output_path


def _run_parasol(
    *,
    settings: Settings,
    month_start: date,
    scrape_from: date,
    scrape_to: date,
    auto_backfill_if_missing: bool,
) -> Path:
    from parasol_scraper import scrape_parasol_telegram

    report_month = month_start.strftime("%Y-%m")
    output_path = settings.export_dir / f"CMFB_Parasol_2027_Tracking in {report_month}.xlsx"
    template_path = ROOT / "templates" / "Template_Parasol_Tracking.xlsx"
    if not template_path.exists():
        template_path = ROOT / "templates" / "Template_Calendar_Tracking.xlsx"

    eff_from = (
        month_start
        if (auto_backfill_if_missing and not output_path.is_file())
        else scrape_from
    )
    reports = asyncio.run(
        scrape_parasol_telegram(
            from_date=eff_from,
            to_date=scrape_to,
            use_65_groups=True,
        )
    )
    exported = export_parasol_workbook(
        template_path=template_path,
        output_path=output_path,
        reports=reports,
        date_from=eff_from.isoformat(),
        date_to=scrape_to.isoformat(),
        report_month=report_month,
        merge_existing=True,
        export_from=month_start.isoformat(),
        export_to=scrape_to.isoformat(),
    )
    canonical = settings.export_dir / "CMFB_Parasol_2027_Tracking.xlsx"
    if canonical.resolve() != exported.resolve():
        shutil.copy2(exported, canonical)
    return exported


def _run_wall_banner(
    *,
    python_exe: str,
    settings: Settings,
    month_start: date,
    scrape_from: date,
    scrape_to: date,
    auto_backfill_if_missing: bool,
) -> Path:
    report_month = month_start.strftime("%Y-%m")
    output_path = settings.export_dir / f"CMFB_Signage_Wall_Banner in {report_month}.xlsx"
    eff_from = (
        month_start
        if (auto_backfill_if_missing and not output_path.is_file())
        else scrape_from
    )
    res = _run_subprocess(
        [
            python_exe,
            "signage_scraper.py",
            "--from-date",
            eff_from.isoformat(),
            "--to-date",
            scrape_to.isoformat(),
            "--output",
            str(output_path),
        ]
    )
    if res.returncode != 0:
        raise RuntimeError(f"Wall Banner failed:\n{res.stdout}\n{res.stderr}")
    return output_path


def _run_cooler_box(
    *,
    python_exe: str,
    settings: Settings,
    month_start: date,
    scrape_from: date,
    scrape_to: date,
    auto_backfill_if_missing: bool,
) -> Path:
    report_month = month_start.strftime("%Y-%m")
    output_path = settings.export_dir / f"CMFB_Cooler_Box_22L_Tracking in {report_month}.xlsx"
    eff_from = (
        month_start
        if (auto_backfill_if_missing and not output_path.is_file())
        else scrape_from
    )
    res = _run_subprocess(
        [
            python_exe,
            "cooler_box_scraper.py",
            "--from-date",
            eff_from.isoformat(),
            "--to-date",
            scrape_to.isoformat(),
            "--report-month",
            report_month,
            "--output",
            str(output_path),
        ]
    )
    if res.returncode != 0:
        raise RuntimeError(f"Cooler Box 22L failed:\n{res.stdout}\n{res.stderr}")
    return output_path


def _run_critical_location(
    *,
    python_exe: str,
    settings: Settings,
    month_start: date,
    scrape_from: date,
    scrape_to: date,
    auto_backfill_if_missing: bool,
) -> Path:
    report_month = month_start.strftime("%Y-%m")
    output_path = settings.export_dir / f"CMFB_POSM_Critical_Location in {report_month}.xlsx"
    eff_from = (
        month_start
        if (auto_backfill_if_missing and not output_path.is_file())
        else scrape_from
    )
    res = _run_subprocess(
        [
            python_exe,
            "critical_location_scraper.py",
            "--from-date",
            eff_from.isoformat(),
            "--to-date",
            scrape_to.isoformat(),
            "--output",
            str(output_path),
        ]
    )
    if res.returncode != 0:
        raise RuntimeError(f"POSM Critical Location failed:\n{res.stdout}\n{res.stderr}")
    return output_path


def _run_engagement_project(
    *,
    python_exe: str,
    settings: Settings,
    scrape_to: date,
) -> ReportRunResult:
    output_path = settings.export_dir / f"Engagement_Project_{scrape_to.isoformat()}.xlsx"
    priority_file = ROOT / "reference" / "Commune_Priority.xlsx"
    location_file = ROOT / "reference" / "Location_All.xlsx"
    cmd = [
        python_exe,
        "engagement_project_scraper.py",
        "--date",
        scrape_to.isoformat(),
        "--output",
        str(output_path),
    ]
    if priority_file.is_file():
        cmd.extend(["--priority-file", str(priority_file)])
    if location_file.is_file():
        cmd.extend(["--location-file", str(location_file)])

    res = _run_subprocess(cmd)
    if res.returncode != 0:
        combined = f"{res.stdout}\n{res.stderr}".strip()
        if "No messages found for" in combined:
            return ReportRunResult(
                key="engagement_project",
                label=REPORT_LABELS["engagement_project"],
                status="SKIPPED",
                detail=f"No Engagement Project messages on {scrape_to.isoformat()}",
            )
        raise RuntimeError(f"Engagement Project failed:\n{combined}")
    return ReportRunResult(
        key="engagement_project",
        label=REPORT_LABELS["engagement_project"],
        status="OK",
        output_path=output_path,
        detail=res.stdout.strip().splitlines()[-1] if res.stdout.strip() else "Exported",
    )


def _run_live_location(
    *,
    key: str,
    script_name: str,
    prefix: str,
    python_exe: str,
    settings: Settings,
    scrape_from: date,
    scrape_to: date,
    use_range: bool,
) -> ReportRunResult:
    if use_range and scrape_from != scrape_to:
        period = f"{scrape_from.isoformat()}_to_{scrape_to.isoformat()}"
        date_args = ["--from-date", scrape_from.isoformat(), "--to-date", scrape_to.isoformat()]
    else:
        period = scrape_to.isoformat()
        date_args = ["--date", scrape_to.isoformat()]
    output_path = settings.export_dir / f"{prefix}_{period}_live.xlsx"
    cmd = [
        python_exe,
        script_name,
        "--live-locations",
        *date_args,
        "--output",
        str(output_path),
    ]
    res = _run_subprocess(cmd)
    if res.returncode != 0:
        combined = f"{res.stdout}\n{res.stderr}".strip()
        if "No messages found for" in combined:
            return ReportRunResult(
                key=key,
                label=REPORT_LABELS[key],
                status="SKIPPED",
                detail=f"No messages on {period}",
            )
        raise RuntimeError(f"{REPORT_LABELS[key]} failed:\n{combined}")
    return ReportRunResult(
        key=key,
        label=REPORT_LABELS[key],
        status="OK" if output_path.is_file() else "FAILED",
        output_path=output_path if output_path.is_file() else None,
        detail=output_path.name,
    )


def _run_report_gp(*, python_exe: str, settings: Settings, report_day: date) -> Path:
    """Refresh the roster, scan the selected day, and export the GP snapshot."""
    day = report_day.isoformat()
    output = settings.export_dir / f"report_gp_{day}.xlsx"
    stages = (
        ("Refreshing Telegram group membership", ["refresh_gp_members"]),
        ("Scanning outlet visits", ["scrape_outlet_visit", "--from", day, "--to", day]),
        ("Exporting Excel workbook", [
            "export_report_gp", "--from", day, "--to", day,
            "--include-today", "--output", str(output),
        ]),
    )
    for label, command in stages:
        print(f"Report GP: {label} ({day})", flush=True)
        started = time.monotonic()
        result = _run_subprocess([python_exe, "main.py", *command])
        if result.returncode:
            raise RuntimeError(f"Report GP {command[0]} failed:\n{result.stdout}\n{result.stderr}")
        print(f"Report GP: finished in {time.monotonic() - started:.1f}s", flush=True)
    return output


def run_reports(
    report_keys: list[str],
    *,
    settings: Settings,
    scrape_from: date,
    scrape_to: date,
    lookback_days: int = 1,
    auto_backfill_if_missing: bool = True,
    live_use_range: bool = False,
    python_exe: str = sys.executable,
) -> list[ReportRunResult]:
    """Execute each requested report sequentially and collect outcomes."""
    settings.ensure_directories()
    month_start = scrape_to.replace(day=1)
    results: list[ReportRunResult] = []

    runners: dict[str, Callable[[], ReportRunResult | Path]] = {
        "report_gp": lambda: _run_report_gp(
            python_exe=python_exe, settings=settings, report_day=scrape_to,
        ),
        "banner": lambda: _run_banner(
            python_exe=python_exe,
            settings=settings,
            month_start=month_start,
            scrape_from=scrape_from,
            scrape_to=scrape_to,
            lookback_days=lookback_days,
            auto_backfill_if_missing=auto_backfill_if_missing,
        ),
        "calendar": lambda: _run_calendar(
            python_exe=python_exe,
            settings=settings,
            month_start=month_start,
            scrape_from=scrape_from,
            scrape_to=scrape_to,
            auto_backfill_if_missing=auto_backfill_if_missing,
        ),
        "parasol": lambda: _run_parasol(
            settings=settings,
            month_start=month_start,
            scrape_from=scrape_from,
            scrape_to=scrape_to,
            auto_backfill_if_missing=auto_backfill_if_missing,
        ),
        "wall_banner": lambda: _run_wall_banner(
            python_exe=python_exe,
            settings=settings,
            month_start=month_start,
            scrape_from=scrape_from,
            scrape_to=scrape_to,
            auto_backfill_if_missing=auto_backfill_if_missing,
        ),
        "cooler_box": lambda: _run_cooler_box(
            python_exe=python_exe,
            settings=settings,
            month_start=month_start,
            scrape_from=scrape_from,
            scrape_to=scrape_to,
            auto_backfill_if_missing=auto_backfill_if_missing,
        ),
        "critical_location": lambda: _run_critical_location(
            python_exe=python_exe,
            settings=settings,
            month_start=month_start,
            scrape_from=scrape_from,
            scrape_to=scrape_to,
            auto_backfill_if_missing=auto_backfill_if_missing,
        ),
        "engagement_project": lambda: _run_engagement_project(
            python_exe=python_exe,
            settings=settings,
            scrape_to=scrape_to,
        ),
        "engagement_live": lambda: _run_live_location(
            key="engagement_live",
            script_name="engagement_project_scraper.py",
            prefix="Engagement_Project",
            python_exe=python_exe,
            settings=settings,
            scrape_from=scrape_from,
            scrape_to=scrape_to,
            use_range=live_use_range,
        ),
        "posm_live": lambda: _run_live_location(
            key="posm_live",
            script_name="critical_location_scraper.py",
            prefix="CMFB_POSM_Critical_Location",
            python_exe=python_exe,
            settings=settings,
            scrape_from=scrape_from,
            scrape_to=scrape_to,
            use_range=live_use_range,
        ),
    }

    for key in report_keys:
        label = REPORT_LABELS[key]
        t0 = time.monotonic()
        print(f"\n=== Running [{label}] ({scrape_from} -> {scrape_to}) ===")
        try:
            outcome = runners[key]()
            elapsed = round(time.monotonic() - t0, 1)
            if isinstance(outcome, ReportRunResult):
                outcome.duration_seconds = elapsed
                results.append(outcome)
            else:
                results.append(
                    ReportRunResult(
                        key=key,
                        label=label,
                        status="OK" if outcome.is_file() else "FAILED",
                        output_path=outcome if outcome.is_file() else None,
                        detail=outcome.name,
                        duration_seconds=elapsed,
                    )
                )
        except Exception as exc:
            elapsed = round(time.monotonic() - t0, 1)
            err_msg = str(exc).strip().splitlines()[-1] if str(exc).strip() else repr(exc)
            print(f"ERROR in {label}: {exc}")
            results.append(
                ReportRunResult(
                    key=key,
                    label=label,
                    status="FAILED",
                    detail=err_msg[:200],
                    duration_seconds=elapsed,
                )
            )
    return results


def build_summary_message(
    results: list[ReportRunResult],
    *,
    scrape_from: date,
    scrape_to: date,
    timezone_name: str,
) -> str:
    now_str = datetime.now(ZoneInfo(timezone_name)).strftime("%Y-%m-%d %H:%M")
    ok_n = sum(1 for r in results if r.status == "OK")
    lines = [
        f"CMFB Auto Scrape Report ({now_str})",
        f"Range: {scrape_from.isoformat()} -> {scrape_to.isoformat()} | {ok_n}/{len(results)} exported",
        "",
    ]
    for r in results:
        icon = {"OK": "[OK]", "SKIPPED": "[SKIP]", "FAILED": "[FAIL]"}.get(r.status, r.status)
        detail = f" - {r.detail}" if r.detail else ""
        lines.append(f"{icon} {r.label} ({r.duration_seconds:.0f}s){detail}")
    return "\n".join(lines)


def _bot_api_post_multipart(
    bot_token: str,
    method: str,
    fields: dict[str, str],
    file_field: tuple[str, Path] | None = None,
) -> dict:
    url = f"https://api.telegram.org/bot{bot_token}/{method}"
    boundary = f"----CodexBoundary{uuid.uuid4().hex}"
    body = bytearray()

    for key, val in fields.items():
        body.extend(f"--{boundary}\r\n".encode())
        body.extend(f'Content-Disposition: form-data; name="{key}"\r\n\r\n'.encode())
        body.extend(str(val).encode("utf-8"))
        body.extend(b"\r\n")

    if file_field is not None:
        field_name, path = file_field
        ctype = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        body.extend(f"--{boundary}\r\n".encode())
        body.extend(
            f'Content-Disposition: form-data; name="{field_name}"; filename="{path.name}"\r\n'.encode()
        )
        body.extend(f"Content-Type: {ctype}\r\n\r\n".encode())
        body.extend(path.read_bytes())
        body.extend(b"\r\n")

    body.extend(f"--{boundary}--\r\n".encode())
    req = urllib.request.Request(
        url,
        data=bytes(body),
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=120) as resp:
        return json.loads(resp.read().decode("utf-8"))


def send_via_bot_api(
    bot_token: str,
    chat_id: str,
    summary_text: str,
    files: list[tuple[str, Path]],
) -> None:
    """Send summary + Excel files using Telegram Bot API."""
    _bot_api_post_multipart(
        bot_token,
        "sendMessage",
        {"chat_id": str(chat_id), "text": summary_text},
    )
    for label, path in files:
        if not path.is_file():
            continue
        _bot_api_post_multipart(
            bot_token,
            "sendDocument",
            {"chat_id": str(chat_id), "caption": f"{label}: {path.name}"},
            file_field=("document", path),
        )


async def send_via_telethon(
    settings: Settings,
    chat_id: str | int,
    summary_text: str,
    files: list[tuple[str, Path]],
) -> None:
    """Send summary + Excel files directly through the configured Telethon session."""
    from telethon import TelegramClient
    from telethon.network.connection.tcpabridged import ConnectionTcpAbridged

    target: int | str = int(chat_id) if str(chat_id).lstrip("-").isdigit() else str(chat_id)
    client = TelegramClient(
        str(settings.session_path),
        settings.api_id,
        settings.api_hash,
        connection=ConnectionTcpAbridged,
        timeout=settings.telegram_connect_timeout,
        request_retries=settings.telegram_request_retries,
        connection_retries=settings.telegram_connection_retries,
        retry_delay=settings.telegram_retry_delay,
        auto_reconnect=True,
    )
    await client.start()
    try:
        try:
            entity = await client.get_input_entity(target)
        except Exception:
            # Populate Telethon dialog/user cache if user ID wasn't cached yet
            async for _ in client.iter_dialogs():
                pass
            entity = await client.get_input_entity(target)

        await client.send_message(entity, summary_text)
        for label, path in files:
            if not path.is_file():
                continue
            await client.send_file(entity, str(path), caption=f"{label}: {path.name}")
    finally:
        await client.disconnect()


def deliver_results_to_telegram(
    *,
    settings: Settings,
    chat_id: str,
    summary_text: str,
    results: list[ReportRunResult],
) -> None:
    files = [(r.label, r.output_path) for r in results if r.output_path and r.output_path.is_file()]
    bot_token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
    if bot_token:
        try:
            send_via_bot_api(bot_token, chat_id, summary_text, files)
            print(f"Delivered {len(files)} Excel file(s) to Telegram {chat_id} via Bot API.")
            return
        except (urllib.error.URLError, Exception) as exc:
            print(f"Bot API delivery failed ({exc}); falling back to Telethon session...")

    asyncio.run(send_via_telethon(settings, chat_id, summary_text, files))
    print(f"Delivered {len(files)} Excel file(s) to Telegram {chat_id} via Telethon session.")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Auto-scrape CMFB reports and send Excel workbooks to Telegram."
    )
    parser.add_argument(
        "--reports",
        default="all",
        help="Select 'all', the nine-report 'evening' bundle, or comma-separated report keys including report_gp.",
    )
    parser.add_argument(
        "--date-mode",
        default="daily",
        choices=["daily", "month_to_date"],
        help="'daily' scrapes today - lookback_days through today; 'month_to_date' scrapes from day 1.",
    )
    parser.add_argument("--from-date", default="", help="Override start date YYYY-MM-DD.")
    parser.add_argument("--to-date", default="", help="Override end date YYYY-MM-DD.")
    parser.add_argument("--lookback-days", type=int, default=1, help="Days before today to include in daily mode (default: 1).")
    parser.add_argument("--no-auto-backfill", action="store_true", help="Do not backfill from day 1 when monthly Excel file is missing.")
    parser.add_argument("--telegram-to", default=DEFAULT_TELEGRAM_TO, help="Destination Telegram user/chat ID (default: 5400514256).")
    parser.add_argument("--no-send", action="store_true", help="Skip sending Excel files to Telegram.")
    args = parser.parse_args(argv)

    settings = Settings.load(require_telegram=not args.no_send)
    local_today = datetime.now(ZoneInfo(settings.timezone)).date()
    scrape_to = date.fromisoformat(args.to_date) if args.to_date else local_today
    if args.from_date:
        scrape_from = date.fromisoformat(args.from_date)
    elif args.date_mode == "month_to_date":
        scrape_from = scrape_to.replace(day=1)
    else:
        scrape_from = max(
            scrape_to.replace(day=1),
            scrape_to - timedelta(days=max(0, args.lookback_days)),
        )

    selected_keys = parse_report_selection(args.reports)
    results = run_reports(
        selected_keys,
        settings=settings,
        scrape_from=scrape_from,
        scrape_to=scrape_to,
        lookback_days=args.lookback_days,
        auto_backfill_if_missing=not args.no_auto_backfill,
        live_use_range=bool(args.from_date or args.date_mode == "month_to_date"),
    )

    summary = build_summary_message(
        results,
        scrape_from=scrape_from,
        scrape_to=scrape_to,
        timezone_name=settings.timezone,
    )
    print("\n" + summary)

    if not args.no_send and args.telegram_to:
        deliver_results_to_telegram(
            settings=settings,
            chat_id=args.telegram_to,
            summary_text=summary,
            results=results,
        )

    # Exit non-zero only if every requested report failed (so partial runs still deliver working workbooks)
    if results and all(r.status == "FAILED" for r in results):
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
