"""Scrape and Track CMFB Signage-Structure Wall Banner Telegram Reports.

Usage:
  # With sample data (including R1-CA7 screenshot example):
  python signage_scraper.py --sample-data

  # Live scraping from Telegram group "Signage-Structure Wall Banner":
  python signage_scraper.py --from-date 2026-11-01 --to-date 2026-12-31

  # From an exported chat text file:
  python signage_scraper.py --chat-file exported_signage_chat.txt
"""
from __future__ import annotations

import argparse
import asyncio
import os
import re
import sys
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

from banner_tracker.pin_geography import default_pin_geography
from banner_tracker.settings import Settings
from banner_tracker.signage_exporter import export_signage_workbook
from banner_tracker.signage_parser import (
    SignageReport,
    deduplicate_signage_reports,
    is_signage_report,
    parse_signage_chat_transcript,
    parse_signage_json_export,
    parse_signage_report,
)

DEFAULT_GROUP_NAME = "Signage-Structure Wall Banner"

SAMPLE_TRANSCRIPT = """
[2026-11-17 12:15] [Topic: R1-CA7] BOEURN POV (R1-CA7): Photo: https://t.me/c/999000111/101
Region:R1
Dealer:CA7
DMS Code: 9062967
Outlet Name: ស្រី នាង
Telephone:012853957
Outlet Type:D/S
Request Type: change skin
Signage Type: Banner Signage
Brand: Wurkz
Face:1
Village:
Commune: បែកចាន
District: អង្គស្នួល
Province:កណ្តាល
[2026-11-17 12:17] [Topic: R1-CA7] BOEURN POV (R1-CA7): Location: 11.5312, 104.7654
[2026-11-18 09:30] [Topic: R5-PUK7] NHOV Bunnoeun: Photo: https://t.me/c/999000111/102
DMS Code៖ 9088123
Outlet Name： ហាង មាស សុខា
Phone: 0971234567
Outlet Type: W/S
Request Type: New Install
Signage Type: Wall Banner
Brand: Cambodia Beer
Face: 2
Commune: ស្វាយដង្គំ
District: សៀមរាប
Province: សៀមរាប
[2026-11-18 09:32] [Topic: R5-PUK7] NHOV Bunnoeun: Location: 13.3521, 103.8562
[2026-11-19 14:10] [Topic: R2-TAK2] Bann dith: Photo: https://t.me/c/999000111/103
Outlet Code: 9055441
Shop Name: ចាន់ ធី
Tel: 015998877
Outlet Type: RT
Request Type: Repair
Signage Type: Banner Signage
Brand: Expresso
Face: 1
Province: តាកែវ
"""


def _format_entity_name(entity: Any) -> str:
    if entity is None:
        return ""
    first = str(getattr(entity, "first_name", "") or "").strip()
    last = str(getattr(entity, "last_name", "") or "").strip()
    full = " ".join(p for p in (first, last) if p)
    if full:
        return full
    title = str(getattr(entity, "title", "") or "").strip()
    if title:
        return title
    username = str(getattr(entity, "username", "") or "").strip()
    if username:
        return f"@{username}"
    return ""


def _is_bot_entity(entity: Any, name: str = "") -> bool:
    if entity is not None and getattr(entity, "bot", False):
        return True
    low = (name or "").casefold()
    return low.endswith("bot") or "_bot" in low


def _peer_numeric_id(peer: Any) -> int | None:
    if peer is None:
        return None
    for attr in ("user_id", "channel_id", "chat_id"):
        val = getattr(peer, attr, None)
        if val is not None:
            return int(val)
    return None


def _original_sender_key(msg: Any) -> str:
    fwd = getattr(msg, "fwd_from", None)
    if fwd is not None:
        pid = _peer_numeric_id(getattr(fwd, "from_id", None))
        if pid is not None:
            return f"fwd:{pid}"
        fname = str(getattr(fwd, "from_name", "") or "").strip()
        if fname:
            return f"fwdname:{fname.casefold()}"
    sid = getattr(msg, "sender_id", None)
    return f"sender:{sid}" if sid is not None else ""


def _resolve_original_sender_id(msg: Any) -> str:
    fwd = getattr(msg, "fwd_from", None)
    if fwd is not None:
        pid = _peer_numeric_id(getattr(fwd, "from_id", None))
        if pid is not None:
            return str(pid)
    sid = getattr(msg, "sender_id", None)
    if sid is None:
        sender = getattr(msg, "sender", None)
        sid = getattr(sender, "id", None) if sender is not None else None
    return str(int(sid)) if sid is not None else ""


async def _resolve_original_sender_name(
    msg: Any,
    client: Any,
    sender_cache: dict[int, str],
) -> str:
    fwd = getattr(msg, "fwd_from", None)
    if fwd is not None:
        from_name = str(getattr(fwd, "from_name", "") or "").strip()
        if from_name and not _is_bot_entity(None, from_name):
            return from_name
        pid = _peer_numeric_id(getattr(fwd, "from_id", None))
        if pid is not None and pid in sender_cache and sender_cache[pid]:
            return sender_cache[pid]
        if client is not None and getattr(fwd, "from_id", None) is not None:
            try:
                ent = await client.get_entity(fwd.from_id)
                name = _format_entity_name(ent)
                if name and not _is_bot_entity(ent, name):
                    if pid is not None:
                        sender_cache[pid] = name
                    return name
            except Exception:
                pass
        post_author = str(getattr(fwd, "post_author", "") or "").strip()
        if post_author:
            return post_author
        if pid is not None:
            return f"User {pid}"

    sid = getattr(msg, "sender_id", None)
    if sid is not None and int(sid) in sender_cache and sender_cache[int(sid)]:
        return sender_cache[int(sid)]
    sender = getattr(msg, "sender", None)
    name = _format_entity_name(sender)
    if name:
        if sid is not None:
            sender_cache[int(sid)] = name
        return name
    if client is not None and sid is not None:
        try:
            ent = await client.get_entity(sid)
            name = _format_entity_name(ent)
            if name:
                sender_cache[int(sid)] = name
                return name
        except Exception:
            pass
    return ""


def _build_telegram_url(dialog: Any, msg_id: int, topic_id: int | None = None) -> str:
    entity = getattr(dialog, "entity", None)
    username = str(getattr(entity, "username", "") or "").strip()
    if username:
        if topic_id:
            return f"https://t.me/{username}/{topic_id}/{msg_id}"
        return f"https://t.me/{username}/{msg_id}"
    chat_id = getattr(entity, "id", None) or getattr(dialog, "id", None)
    if chat_id is None:
        return ""
    raw = str(abs(int(chat_id)))
    if raw.startswith("100") and len(raw) > 10:
        raw = raw[3:]
    if topic_id:
        return f"https://t.me/c/{raw}/{topic_id}/{msg_id}"
    return f"https://t.me/c/{raw}/{msg_id}"


def _extract_geo(msg: Any) -> tuple[float, float] | None:
    geo = getattr(msg, "geo", None)
    if geo is None:
        media = getattr(msg, "media", None)
        geo = getattr(media, "geo", None) if media is not None else None
    if geo is None:
        return None
    lat = getattr(geo, "lat", None)
    lon = getattr(geo, "long", None)
    if lat is None or lon is None:
        return None
    return float(lat), float(lon)


def _has_photo(msg: Any) -> bool:
    if getattr(msg, "photo", None) is not None or getattr(msg, "video", None) is not None:
        return True
    media = getattr(msg, "media", None)
    if media is None:
        return False
    return (
        getattr(media, "photo", None) is not None
        or getattr(media, "document", None) is not None
    )


async def _fetch_all_forum_topics(client: Any, entity: Any) -> list[tuple[int, str]]:
    """Fetch ALL forum topics with pagination so no topic is missed."""
    topics: list[tuple[int, str]] = []
    seen_ids: set[int] = set()
    offset_date = None
    offset_id = 0
    offset_topic = 0

    while True:
        try:
            try:
                from telethon.tl.functions.messages import GetForumTopicsRequest
                res = await client(
                    GetForumTopicsRequest(
                        peer=entity,
                        offset_date=offset_date,
                        offset_id=offset_id,
                        offset_topic=offset_topic,
                        limit=100,
                    )
                )
            except ImportError:
                from telethon.tl.functions.channels import GetForumTopicsRequest
                res = await client(
                    GetForumTopicsRequest(
                        channel=entity,
                        offset_date=offset_date,
                        offset_id=offset_id,
                        offset_topic=offset_topic,
                        limit=100,
                    )
                )
        except Exception as exc:
            print(f"Warning: GetForumTopicsRequest failed ({exc}); falling back to full message scan.")
            return []

        batch = getattr(res, "topics", []) or []
        if not batch:
            break

        added = 0
        for t in batch:
            tid = getattr(t, "id", None)
            title = str(getattr(t, "title", "") or "").strip()
            if tid is not None and tid not in seen_ids:
                seen_ids.add(tid)
                topics.append((int(tid), title))
                added += 1

        if len(batch) < 100 or added == 0:
            break
        last_t = batch[-1]
        offset_topic = getattr(last_t, "id", 0) or 0
        offset_id = getattr(last_t, "top_message", 0) or 0
        offset_date = getattr(last_t, "date", None)

    return topics


async def _extract_from_messages(
    *,
    messages: list[Any],
    dialog: Any,
    topic_id: int | None,
    topic_name: str,
    from_date: date | None,
    to_date: date | None,
    tz: ZoneInfo,
    client: Any,
    sender_cache: dict[int, str],
    geo_resolver: Any,
) -> list[SignageReport]:
    """Pass 1: index albums & GPS pins; Pass 2: pair & parse 100% of Signage forms."""
    # Sort chronologically ascending
    msgs_asc = sorted(messages, key=lambda m: (getattr(m, "date", None) or datetime.min, getattr(m, "id", 0)))

    album_photo_counts: dict[int, int] = {}
    album_texts: dict[int, list[str]] = {}
    album_msg_ids: dict[int, list[int]] = {}
    album_caption_id: dict[int, int] = {}
    geo_by_id: dict[int, Any] = {}
    geo_by_reply_to: dict[int, Any] = {}
    geos_by_orig_key: dict[str, list[Any]] = {}
    geos_by_sender: dict[int, list[Any]] = {}
    media_by_orig_key: dict[str, list[Any]] = {}
    media_by_sender: dict[int, list[Any]] = {}

    for m in msgs_asc:
        mid = int(getattr(m, "id", 0) or 0)
        mg_id = getattr(m, "grouped_id", None)
        txt = str(getattr(m, "text", "") or getattr(m, "message", "") or "").strip()
        if mg_id is not None:
            album_msg_ids.setdefault(mg_id, []).append(mid)
            if _has_photo(m):
                album_photo_counts[mg_id] = album_photo_counts.get(mg_id, 0) + 1
            if txt:
                album_texts.setdefault(mg_id, []).append(txt)
                album_caption_id.setdefault(mg_id, mid)

        coords = _extract_geo(m)
        if coords is not None:
            geo_by_id[mid] = m
            rep = getattr(m, "reply_to", None)
            rep_id = getattr(rep, "reply_to_msg_id", None) if rep is not None else None
            if rep_id is not None:
                geo_by_reply_to.setdefault(int(rep_id), m)
            okey = _original_sender_key(m)
            if okey:
                geos_by_orig_key.setdefault(okey, []).append(m)
            sid = getattr(m, "sender_id", None)
            if sid is not None:
                geos_by_sender.setdefault(int(sid), []).append(m)
        elif _has_photo(m) and not txt:
            okey = _original_sender_key(m)
            if okey:
                media_by_orig_key.setdefault(okey, []).append(m)
            sid = getattr(m, "sender_id", None)
            if sid is not None:
                media_by_sender.setdefault(int(sid), []).append(m)

    used_geo_ids: set[int] = set()
    used_media_ids: set[int] = set()
    seen_albums: set[int] = set()
    results: list[SignageReport] = []

    for m in msgs_asc:
        mg_id = getattr(m, "grouped_id", None)
        if mg_id is not None:
            if mg_id in seen_albums:
                continue
            combined_txt = "\n".join(album_texts.get(mg_id, [])).strip()
            if not is_signage_report(combined_txt):
                continue
            seen_albums.add(mg_id)
            text = combined_txt
            photo_count = album_photo_counts.get(mg_id, 0)
            candidate_ids = list(album_msg_ids.get(mg_id, [int(m.id)]))
            msg_id = album_caption_id.get(mg_id, int(m.id))
            used_media_ids.update(candidate_ids)
        else:
            text = str(getattr(m, "text", "") or getattr(m, "message", "") or "").strip()
            if not is_signage_report(text):
                continue
            photo_count = 1 if _has_photo(m) else 0
            msg_id = int(getattr(m, "id", 0) or 0)
            candidate_ids = [msg_id]

            # Pair nearby same-sender media (±3 min) when user sends photos first, then text form
            raw_dt_check = getattr(m, "date", None)
            if photo_count == 0 and raw_dt_check is not None:
                okey = _original_sender_key(m)
                sid = getattr(m, "sender_id", None)
                pool = media_by_orig_key.get(okey, []) or (media_by_sender.get(int(sid), []) if sid is not None else [])
                for pm in pool:
                    pmid = int(getattr(pm, "id", 0) or 0)
                    pm_mg = getattr(pm, "grouped_id", None)
                    if pmid in used_media_ids or (pm_mg is not None and pm_mg in seen_albums):
                        continue
                    pm_dt = getattr(pm, "date", None)
                    if pm_dt is not None and abs((pm_dt - raw_dt_check).total_seconds()) <= 180.0:
                        photo_count += 1
                        candidate_ids.append(pmid)
                        used_media_ids.add(pmid)

        raw_dt = getattr(m, "date", None)
        local_dt = raw_dt.astimezone(tz).replace(tzinfo=None) if raw_dt is not None else None
        if local_dt is not None:
            if from_date is not None and local_dt.date() < from_date:
                continue
            if to_date is not None and local_dt.date() > to_date:
                continue

        # 1-to-1 GPS pin pairing
        paired_geo = None
        # (a) Message itself replies to a geo pin
        rep = getattr(m, "reply_to", None)
        rep_id = getattr(rep, "reply_to_msg_id", None) if rep is not None else None
        if rep_id is not None and int(rep_id) in geo_by_id and int(rep_id) not in used_geo_ids:
            paired_geo = geo_by_id[int(rep_id)]

        # (b) A geo pin replies to this message (or any photo in this album)
        if paired_geo is None:
            for cid in candidate_ids:
                g = geo_by_reply_to.get(cid)
                if g is not None and int(g.id) not in used_geo_ids:
                    paired_geo = g
                    break

        # (c) Same original forwarded sender within ±10 minutes
        if paired_geo is None and raw_dt is not None:
            okey = _original_sender_key(m)
            best_diff = 601.0
            for g in geos_by_orig_key.get(okey, []):
                gid = int(g.id)
                if gid in used_geo_ids or getattr(g, "date", None) is None:
                    continue
                diff = abs((g.date - raw_dt).total_seconds())
                if diff <= 600.0 and diff < best_diff:
                    best_diff = diff
                    paired_geo = g

        # (d) Same direct sender within ±10 minutes
        if paired_geo is None and raw_dt is not None:
            sid = getattr(m, "sender_id", None)
            if sid is not None:
                best_diff = 601.0
                for g in geos_by_sender.get(int(sid), []):
                    gid = int(g.id)
                    if gid in used_geo_ids or getattr(g, "date", None) is None:
                        continue
                    diff = abs((g.date - raw_dt).total_seconds())
                    if diff <= 600.0 and diff < best_diff:
                        best_diff = diff
                        paired_geo = g

        lat: float | None = None
        lon: float | None = None
        if paired_geo is not None:
            used_geo_ids.add(int(paired_geo.id))
            coords = _extract_geo(paired_geo)
            if coords is not None:
                lat, lon = coords

        sender_name = await _resolve_original_sender_name(m, client, sender_cache)
        telegram_id = _resolve_original_sender_id(m)
        image_url = _build_telegram_url(dialog, msg_id, topic_id=topic_id)

        report = parse_signage_report(
            text,
            topic_name=topic_name,
            sender=sender_name,
            telegram_id=telegram_id,
            message_date=local_dt,
            message_id=str(msg_id),
            latitude=lat,
            longitude=lon,
            image_url=image_url,
            photo_count=photo_count,
            geo_resolver=geo_resolver,
        )
        if report is not None:
            results.append(report)

    return results


async def scrape_signage_telegram(
    *,
    settings: Settings,
    group_name: str = DEFAULT_GROUP_NAME,
    topic_filter: str = "",
    from_date: date | None = None,
    to_date: date | None = None,
    limit: int | None = None,
    geo_resolver: Any = None,
) -> list[SignageReport]:
    """Live Telethon scraper for Signage-Structure Wall Banner (all forum topics)."""
    try:
        from telethon import TelegramClient
        from telethon.errors import FloodWaitError
    except ImportError as exc:
        raise RuntimeError("Telethon is required for live Telegram scraping.") from exc

    tz = ZoneInfo(settings.timezone)
    fetch_min_dt = (
        datetime.combine(from_date - timedelta(days=1), time.min, tzinfo=tz)
        if from_date is not None
        else None
    )
    fetch_max_dt = (
        datetime.combine(to_date + timedelta(days=1), time.max, tzinfo=tz)
        if to_date is not None
        else None
    )

    if geo_resolver is None:
        try:
            geo_resolver = default_pin_geography()
        except Exception:
            geo_resolver = None

    sender_cache: dict[int, str] = {}
    all_reports: list[SignageReport] = []

    client = TelegramClient(str(settings.session_path), settings.api_id, settings.api_hash)
    await client.start()
    try:
        target_dialog = None
        async for dialog in client.iter_dialogs():
            title = str(getattr(dialog, "name", "") or getattr(dialog, "title", "") or "")
            if group_name.casefold() in title.casefold():
                target_dialog = dialog
                break

        if target_dialog is None:
            raise RuntimeError(f"Telegram group containing '{group_name}' was not found in dialogs.")

        is_forum = bool(getattr(target_dialog.entity, "forum", False))
        topics: list[tuple[int | None, str]] = []
        if is_forum:
            fetched_topics = await _fetch_all_forum_topics(client, target_dialog.entity)
            if topic_filter:
                fetched_topics = [
                    (tid, tname)
                    for tid, tname in fetched_topics
                    if topic_filter.casefold() in tname.casefold()
                ]
            topics = [(tid, tname) for tid, tname in fetched_topics]

        if not topics:
            topics = [(None, "")]

        print(f"Scanning '{target_dialog.name}' across {len(topics)} topic(s)...")

        for tid, tname in topics:
            iter_kwargs: dict[str, Any] = {"limit": limit}
            if tid is not None:
                iter_kwargs["reply_to"] = tid
            if fetch_max_dt is not None:
                iter_kwargs["offset_date"] = fetch_max_dt

            topic_msgs: list[Any] = []
            for attempt in range(3):
                try:
                    topic_msgs.clear()
                    async for msg in client.iter_messages(target_dialog.entity, **iter_kwargs):
                        m_dt = getattr(msg, "date", None)
                        if fetch_min_dt is not None and m_dt is not None and m_dt < fetch_min_dt:
                            break
                        topic_msgs.append(msg)
                    break
                except FloodWaitError as fw:
                    wait_s = int(getattr(fw, "seconds", 5)) + 1
                    print(f"FloodWait ({wait_s}s) on topic '{tname or 'All'}'...")
                    await asyncio.sleep(wait_s)
                except Exception as exc:
                    if attempt == 2:
                        print(f"Warning: failed topic '{tname or 'All'}': {exc}")
                    await asyncio.sleep(1)

            extracted = await _extract_from_messages(
                messages=topic_msgs,
                dialog=target_dialog,
                topic_id=tid,
                topic_name=tname,
                from_date=from_date,
                to_date=to_date,
                tz=tz,
                client=client,
                sender_cache=sender_cache,
                geo_resolver=geo_resolver,
            )
            print(f"  Topic '{tname or 'All'}': {len(topic_msgs)} msgs -> {len(extracted)} signage reports")
            all_reports.extend(extracted)
    finally:
        await client.disconnect()

    return deduplicate_signage_reports(all_reports)


def _parse_date(val: str | None) -> date | None:
    if not val:
        return None
    return datetime.strptime(val.strip(), "%Y-%m-%d").date()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Scrape Signage-Structure Wall Banner Telegram reports.")
    parser.add_argument("--sample-data", action="store_true", help="Run with built-in sample transcript.")
    parser.add_argument("--chat-file", type=str, default="", help="Path to exported chat text file.")
    parser.add_argument("--json-file", type=str, default="", help="Path to Telegram Desktop result.json export.")
    parser.add_argument("--group-name", type=str, default=DEFAULT_GROUP_NAME, help="Telegram group name.")
    parser.add_argument("--topic", type=str, default="", help="Optional forum topic filter.")
    parser.add_argument("--from-date", type=str, default="", help="Start date YYYY-MM-DD.")
    parser.add_argument("--to-date", type=str, default="", help="End date YYYY-MM-DD.")
    parser.add_argument("--limit", type=int, default=None, help="Max messages per topic.")
    parser.add_argument(
        "--output",
        type=str,
        default="exports/CMFB_Signage_Wall_Banner.xlsx",
        help="Output Excel workbook path.",
    )
    parser.add_argument("--no-merge", action="store_true", help="Overwrite instead of merging existing workbook.")
    args = parser.parse_args(argv)

    try:
        geo_resolver = default_pin_geography()
    except Exception:
        geo_resolver = None

    from_d = _parse_date(args.from_date)
    to_d = _parse_date(args.to_date)

    if args.sample_data:
        reports = parse_signage_chat_transcript(SAMPLE_TRANSCRIPT, geo_resolver=geo_resolver)
    elif args.json_file:
        reports = parse_signage_json_export(
            args.json_file,
            from_date=from_d,
            to_date=to_d,
            topic_filter=args.topic,
            geo_resolver=geo_resolver,
        )
    elif args.chat_file:
        text = Path(args.chat_file).read_text(encoding="utf-8")
        reports = parse_signage_chat_transcript(text, geo_resolver=geo_resolver)
    else:
        settings = Settings.load(require_telegram=True)
        reports = asyncio.run(
            scrape_signage_telegram(
                settings=settings,
                group_name=args.group_name,
                topic_filter=args.topic,
                from_date=from_d,
                to_date=to_d,
                limit=args.limit,
                geo_resolver=geo_resolver,
            )
        )

    out_path, final_reports = export_signage_workbook(
        reports,
        args.output,
        merge_existing=not args.no_merge,
    )
    print(f"Exported {len(final_reports)} signage report(s) to {out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
