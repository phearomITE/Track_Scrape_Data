"""Tests for CMFB x Special Block from Field (បៀរក្រហម) parser, exporter, and scraper."""
from __future__ import annotations

import asyncio
from datetime import datetime, timezone
from pathlib import Path
from types import SimpleNamespace

from openpyxl import load_workbook

from banner_tracker.special_block_exporter import (
    export_special_block_workbook,
    load_special_block_reports_from_workbook,
)
from banner_tracker.special_block_parser import (
    is_special_block_report,
    parse_special_block_report,
)
from special_block_scraper import SAMPLE_MESSAGE, _extract_from_messages


def test_parse_exact_red_beer_template_and_typos():
    assert is_special_block_report(SAMPLE_MESSAGE)
    rep = parse_special_block_report(
        SAMPLE_MESSAGE,
        sender="Ork Kry KB TPG2",
        telegram_id="5687353756",
        message_date=datetime(2026, 12, 15, 10, 0, 0),
        message_id="101",
        photo_count=1,
        image_url="https://t.me/c/999000111/101",
    )
    assert rep is not None
    assert (rep.region, rep.dealer) == ("R3", "TPG2")
    assert rep.outlet_name == "Hea Chomroeun"
    assert rep.phone == "0977000538"
    assert rep.volume_gb_original == 500
    assert rep.movement_gb_original == 10
    assert rep.volume_cb_premium == 0
    assert rep.movement_cb_premium == 0
    assert rep.telegram_id == "5687353756"
    assert rep.has_status == "No GPS"

    assert not is_special_block_report("Hi bong, please check")


def test_extract_from_messages_with_topic_and_geo():
    t0 = datetime(2026, 12, 15, 3, 0, tzinfo=timezone.utc)
    t1 = datetime(2026, 12, 15, 3, 1, tzinfo=timezone.utc)
    m1 = SimpleNamespace(
        id=201,
        grouped_id=None,
        photo=object(),
        media=None,
        geo=None,
        text=SAMPLE_MESSAGE,
        date=t0,
        sender_id=5687353756,
        sender=SimpleNamespace(first_name="Ork", last_name="Kry"),
        fwd_from=None,
        reply_to=None,
    )
    m_geo = SimpleNamespace(
        id=202,
        grouped_id=None,
        photo=None,
        media=None,
        geo=SimpleNamespace(lat=11.5564, long=104.9282),
        text="",
        date=t1,
        sender_id=5687353756,
        sender=None,
        fwd_from=None,
        reply_to=None,
    )
    dialog = SimpleNamespace(id=-100999000111, entity=SimpleNamespace(id=999000111, username=""))
    reports = asyncio.run(
        _extract_from_messages(
            messages=[m1, m_geo],
            dialog=dialog,
            topic_id=None,
            topic_name="",
            from_date=None,
            to_date=None,
            tz=timezone.utc,
            client=None,
            sender_cache={},
            geo_resolver=None,
        )
    )
    assert len(reports) == 1
    r = reports[0]
    assert (r.region, r.dealer) == ("R3", "TPG2")
    assert r.latitude == 11.5564 and r.longitude == 104.9282
    assert r.has_status == "Yes"
    assert r.telegram_id == "5687353756"


def test_export_and_reload_roundtrip(tmp_path: Path):
    rep = parse_special_block_report(
        SAMPLE_MESSAGE,
        sender="Ork Kry KB TPG2",
        telegram_id="5687353756",
        message_date=datetime(2026, 12, 15, 10, 0, 0),
        message_id="101",
        image_url="https://t.me/c/999000111/101",
        photo_count=1,
    )
    assert rep is not None
    out = tmp_path / "CMFB_Special_Block_Field.xlsx"
    saved, final_reports = export_special_block_workbook([rep], out, merge_existing=False)
    assert len(final_reports) == 1

    wb = load_workbook(saved, data_only=False)
    assert wb.sheetnames == [
        "Special Block Summary (R1-R8)",
        "Performance by District",
        "Deployed_Telegram",
    ]
    ws_dep = wb["Deployed_Telegram"]
    assert ws_dep["G2"].value == "Volume GB Original / Month"
    assert ws_dep["H2"].value == "Movement GB Original"
    assert ws_dep["I2"].value == "Volume CB Premium / Month"
    assert ws_dep["J2"].value == "Movement CB Premium"
    assert ws_dep["W2"].value == "Month"
    assert ws_dep["X2"].value == "Telegram ID"
    assert "Raw" not in [ws_dep.cell(2, c).value for c in range(1, ws_dep.max_column + 1)]
    assert ws_dep["G3"].value == 500
    assert ws_dep["H3"].value == 10
    assert ws_dep["X3"].value == "5687353756"
    wb.close()

    reloaded = load_special_block_reports_from_workbook(saved)
    assert len(reloaded) == 1
    assert reloaded[0].volume_gb_original == 500
    assert reloaded[0].movement_gb_original == 10
    assert reloaded[0].telegram_id == "5687353756"
