"""Tests for unified 7-report auto-scraper & Telegram delivery."""
from __future__ import annotations

from datetime import date
from pathlib import Path
from unittest.mock import patch

import pytest

import auto_scrape_and_send as ass
from banner_tracker.settings import Settings


def test_parse_report_selection_all_and_aliases():
    assert ass.parse_report_selection("all") == list(ass.ALL_REPORT_KEYS)
    assert ass.parse_report_selection("") == list(ass.ALL_REPORT_KEYS)
    assert len(ass.parse_report_selection("all")) == 8
    assert len(ass.parse_report_selection("evening")) == 7
    assert ass.parse_report_selection(
        "Banner, Wall Banner, Cooler Box 22L, POSM Critical Location, Engagement Project, Engagement Live, POSM Live"
    ) == [
        "banner",
        "wall_banner",
        "cooler_box",
        "critical_location",
        "engagement_project",
        "engagement_live",
        "posm_live",
    ]
    with pytest.raises(ValueError):
        ass.parse_report_selection("unknown_report")
    for disabled in ("calendar", "parasol"):
        with pytest.raises(ValueError):
            ass.parse_report_selection(disabled)


def test_run_reports_isolates_failures_and_builds_summary(tmp_path: Path):
    base_settings = Settings.load(require_telegram=False)
    settings = Settings(
        **{
            **base_settings.__dict__,
            "export_dir": tmp_path / "exports",
            "database_path": tmp_path / "data" / "banner_tracking.db",
        }
    )
    settings.ensure_directories()

    out_wb = settings.export_dir / "CMFB_Signage_Wall_Banner in 2026-12.xlsx"
    out_cb = settings.export_dir / "CMFB_Cooler_Box_22L_Tracking in 2026-12.xlsx"
    out_cl = settings.export_dir / "CMFB_POSM_Critical_Location in 2026-12.xlsx"
    out_eng_live = settings.export_dir / "Engagement_Project_2026-12-22_live.xlsx"
    out_posm_live = settings.export_dir / "CMFB_POSM_Critical_Location_2026-12-22_live.xlsx"
    out_gp = settings.export_dir / "report_gp_2026-12-22.xlsx"

    def fake_run_subprocess(cmd, *, cwd=ass.ROOT):
        script = cmd[1] if len(cmd) > 1 else ""
        class Res:
            returncode = 0
            stdout = "ok"
            stderr = ""
        if script == "main.py":
            if "discover" in cmd:
                Res.returncode = 1
                Res.stderr = "network glitch"
                return Res
            if "export_report_gp" in cmd:
                assert cmd[cmd.index("--from") + 1] == cmd[cmd.index("--to") + 1] == "2026-12-22"
                assert Path(cmd[cmd.index("--output") + 1]) == out_gp
                out_gp.write_bytes(b"gp")
        elif script == "signage_scraper.py":
            out_wb.write_bytes(b"wb")
        elif script == "cooler_box_scraper.py":
            out_cb.write_bytes(b"cb")
        elif script == "critical_location_scraper.py":
            if "--live-locations" in cmd:
                out_posm_live.write_bytes(b"posm_live")
            else:
                out_cl.write_bytes(b"cl")
        elif script == "engagement_project_scraper.py":
            if "--live-locations" in cmd:
                out_eng_live.write_bytes(b"eng_live")
            else:
                Res.returncode = 2
                Res.stderr = "error: No messages found for 2026-12-22 in Engagement Project."
        return Res

    with patch.object(ass, "_run_subprocess", side_effect=fake_run_subprocess):
        results = ass.run_reports(
            list(ass.ALL_REPORT_KEYS),
            settings=settings,
            scrape_from=date(2026, 12, 21),
            scrape_to=date(2026, 12, 22),
            auto_backfill_if_missing=True,
        )

    by_key = {r.key: r for r in results}
    assert by_key["banner"].status == "FAILED"
    assert "network glitch" in by_key["banner"].detail
    assert by_key["wall_banner"].status == "OK"
    assert by_key["cooler_box"].status == "OK"
    assert by_key["critical_location"].status == "OK"
    assert by_key["engagement_project"].status == "SKIPPED"
    assert by_key["engagement_live"].status == "OK"
    assert by_key["posm_live"].status == "OK"
    assert by_key["report_gp"].status == "OK"

    summary = ass.build_summary_message(
        results,
        scrape_from=date(2026, 12, 21),
        scrape_to=date(2026, 12, 22),
        timezone_name="Asia/Phnom_Penh",
    )
    assert "6/8 exported" in summary
    assert "[FAIL] Banner" in summary
    assert "[OK] Cooler Box 22L" in summary
    assert "[SKIP] Engagement Project" in summary


def test_deliver_results_uses_bot_api_when_token_set(tmp_path: Path, monkeypatch):
    base_settings = Settings.load(require_telegram=False)
    f1 = tmp_path / "Report1.xlsx"
    f1.write_bytes(b"xlsx-bytes")

    results = [
        ass.ReportRunResult(key="banner", label="Banner", status="OK", output_path=f1)
    ]
    calls = []

    def fake_bot_send(token, chat_id, summary_text, files):
        calls.append((token, chat_id, summary_text, files))

    monkeypatch.setenv("TELEGRAM_BOT_TOKEN", "12345:TEST_TOKEN")
    with patch.object(ass, "send_via_bot_api", side_effect=fake_bot_send):
        ass.deliver_results_to_telegram(
            settings=base_settings,
            chat_id="5400514256",
            summary_text="Summary OK",
            results=results,
        )

    assert len(calls) == 1
    assert calls[0][0] == "12345:TEST_TOKEN"
    assert calls[0][1] == "5400514256"
    assert calls[0][3] == [("Banner", f1)]


def test_main_uses_previous_day_when_delayed_past_midnight():
    from datetime import datetime as real_datetime
    from zoneinfo import ZoneInfo

    class EarlyMorningDatetime(real_datetime):
        @classmethod
        def now(cls, tz=None):
            return real_datetime(2026, 12, 23, 3, 55, 0, tzinfo=tz or ZoneInfo("Asia/Phnom_Penh"))

    captured = {}

    def fake_run_reports(keys, **kwargs):
        captured["keys"] = keys
        captured["scrape_from"] = kwargs["scrape_from"]
        captured["scrape_to"] = kwargs["scrape_to"]
        return [ass.ReportRunResult(key="banner", label="Banner", status="OK")]

    with (
        patch.object(ass, "datetime", EarlyMorningDatetime),
        patch.object(ass, "run_reports", side_effect=fake_run_reports),
    ):
        rc = ass.main(["--reports", "banner", "--date-mode", "daily", "--no-send"])

    assert rc == 0
    assert captured["scrape_to"] == date(2026, 12, 22)
    assert captured["scrape_from"] == date(2026, 12, 21)
