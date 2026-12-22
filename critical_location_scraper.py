"""Scrape and Track CMFB POSM Support Critical Location Reports.

Usage:
  # Live scraping from Telegram forum group "POSM Support Critical Location" (all topics):
  python critical_location_scraper.py --from-date 2026-12-01 --to-date 2026-12-18

  # From a Telegram Desktop ChatExport result.json file:
  python critical_location_scraper.py --json-file "path/to/result.json"
"""
from __future__ import annotations

import argparse
import asyncio
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

from banner_tracker.commune_priority import (
    CommunePriorityLookup,
    default_commune_priority,
)
from banner_tracker.critical_location_exporter import export_critical_location_workbook
from banner_tracker.critical_location_parser import (
    CriticalLocationReport,
    deduplicate_critical_location_reports,
    is_critical_location_report,
    parse_critical_location_json_export,
    parse_critical_location_report,
)
from banner_tracker.settings import Settings

DEFAULT_GROUP_NAME = "POSM Support Critical Location"
DEFAULT_CHAT_ID = -1004402111118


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
    return f"@{username}" if username else ""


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
        if from_name:
            return from_name
        pid = _peer_numeric_id(getattr(fwd, "from_id", None))
        if pid is not None:
            if pid in sender_cache:
                return sender_cache[pid]
            if client is not None:
                try:
                    ent = await client.get_entity(pid)
                    name = _format_entity_name(ent)
                    if name:
                        sender_cache[pid] = name
                        return name
                except Exception:
                    pass
    name = _format_entity_name(getattr(msg, "sender", None))
    if name:
        return name
    sid = getattr(msg, "sender_id", None)
    if sid is not None:
        if int(sid) in sender_cache:
            return sender_cache[int(sid)]
        if client is not None:
            try:
                ent = await client.get_entity(int(sid))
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
        return (
            f"https://t.me/{username}/{topic_id}/{msg_id}"
            if topic_id
            else f"https://t.me/{username}/{msg_id}"
        )
    chat_id = getattr(entity, "id", None) or getattr(dialog, "id", None)
    if chat_id is None:
        return ""
    raw = str(abs(int(chat_id)))
    if raw.startswith("100") and len(raw) > 10:
        raw = raw[3:]
    return (
        f"https://t.me/c/{raw}/{topic_id}/{msg_id}"
        if topic_id
        else f"https://t.me/c/{raw}/{msg_id}"
    )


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


def _has_media(msg: Any) -> bool:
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
            print(
                f"Warning: GetForumTopicsRequest failed ({exc}); falling back to full scan."
            )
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
    priority_lookup: CommunePriorityLookup,
) -> list[CriticalLocationReport]:
    msgs_asc = sorted(
        messages,
        key=lambda m: (getattr(m, "date", None) or datetime.min, getattr(m, "id", 0)),
    )

    album_media_counts: dict[int, int] = {}
    album_texts: dict[int, list[str]] = {}
    album_msg_ids: dict[int, list[int]] = {}
    album_caption_id: dict[int, int] = {}
    geo_by_id: dict[int, Any] = {}
    geo_by_reply_to: dict[int, Any] = {}
    geos_by_orig_key: dict[str, list[Any]] = {}
    geos_by_sender: dict[int, list[Any]] = {}
    media_by_sender: dict[int, list[tuple[datetime, int]]] = {}

    for m in msgs_asc:
        mid = int(getattr(m, "id", 0) or 0)
        mg_id = getattr(m, "grouped_id", None)
        if mg_id is not None:
            album_msg_ids.setdefault(mg_id, []).append(mid)
            if _has_media(m):
                album_media_counts[mg_id] = album_media_counts.get(mg_id, 0) + 1
            txt = str(getattr(m, "text", "") or getattr(m, "message", "") or "").strip()
            if txt:
                album_texts.setdefault(mg_id, []).append(txt)
                album_caption_id.setdefault(mg_id, mid)

        if _has_media(m) and getattr(m, "sender_id", None) is not None and getattr(m, "date", None) is not None:
            media_by_sender.setdefault(int(m.sender_id), []).append((m.date, mid))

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

    used_geo_ids: set[int] = set()
    seen_albums: set[int] = set()
    results: list[CriticalLocationReport] = []

    for m in msgs_asc:
        mg_id = getattr(m, "grouped_id", None)
        if mg_id is not None:
            if mg_id in seen_albums:
                continue
            combined_txt = "\n".join(album_texts.get(mg_id, [])).strip()
            if not is_critical_location_report(combined_txt):
                continue
            seen_albums.add(mg_id)
            text = combined_txt
            photo_count = album_media_counts.get(mg_id, 0)
            candidate_ids = album_msg_ids.get(mg_id, [int(m.id)])
        else:
            text = str(getattr(m, "text", "") or getattr(m, "message", "") or "").strip()
            if not is_critical_location_report(text):
                continue
            photo_count = 1 if _has_media(m) else 0
            candidate_ids = [int(m.id)]
            raw_dt_tmp = getattr(m, "date", None)
            sid_tmp = getattr(m, "sender_id", None)
            if photo_count == 0 and raw_dt_tmp is not None and sid_tmp is not None:
                for m_dt, _m_id in media_by_sender.get(int(sid_tmp), []):
                    if abs((m_dt - raw_dt_tmp).total_seconds()) <= 90.0:
                        photo_count = 1
                        break

        raw_dt = getattr(m, "date", None)
        local_dt = (
            raw_dt.astimezone(tz).replace(tzinfo=None) if raw_dt is not None else None
        )
        if local_dt is not None:
            if from_date is not None and local_dt.date() < from_date:
                continue
            if to_date is not None and local_dt.date() > to_date:
                continue

        # 1-to-1 GPS pin pairing
        paired_geo = None
        rep = getattr(m, "reply_to", None)
        rep_id = getattr(rep, "reply_to_msg_id", None) if rep is not None else None
        if rep_id is not None and int(rep_id) in geo_by_id and int(rep_id) not in used_geo_ids:
            paired_geo = geo_by_id[int(rep_id)]
        if paired_geo is None:
            for cid in candidate_ids:
                g = geo_by_reply_to.get(cid)
                if g is not None and int(g.id) not in used_geo_ids:
                    paired_geo = g
                    break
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
        msg_id = (
            album_caption_id.get(mg_id, int(getattr(m, "id", 0) or 0))
            if mg_id is not None
            else int(getattr(m, "id", 0) or 0)
        )
        image_url = (
            _build_telegram_url(dialog, msg_id, topic_id=topic_id)
            if photo_count > 0
            else ""
        )

        report = parse_critical_location_report(
            text,
            topic_name=topic_name,
            sender_name=sender_name,
            telegram_id=telegram_id,
            message_date=local_dt.strftime("%Y-%m-%d %H:%M:%S") if local_dt else "",
            message_id=msg_id,
            image_url=image_url,
            latitude=lat,
            longitude=lon,
            priority_lookup=priority_lookup,
            default_has_status="Yes" if photo_count > 0 else "No",
        )
        if report is not None:
            results.append(report)

    return results


async def scrape_critical_location_telegram(
    *,
    settings: Settings,
    group_name: str = DEFAULT_GROUP_NAME,
    target_chat_id: int | None = DEFAULT_CHAT_ID,
    topic_filter: str = "",
    from_date: date | None = None,
    to_date: date | None = None,
    limit: int | None = None,
    priority_lookup: CommunePriorityLookup | None = None,
) -> list[CriticalLocationReport]:
    """Live Telethon scraper for POSM Support Critical Location (all forum topics)."""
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

    lookup = priority_lookup or default_commune_priority()
    sender_cache: dict[int, str] = {}
    all_reports: list[CriticalLocationReport] = []

    client = TelegramClient(
        str(settings.session_path), settings.api_id, settings.api_hash
    )
    await client.start()
    try:
        target_dialog = None
        async for dialog in client.iter_dialogs():
            did = getattr(dialog, "id", None)
            title = str(
                getattr(dialog, "name", "") or getattr(dialog, "title", "") or ""
            )
            if (target_chat_id is not None and did == target_chat_id) or (
                group_name and group_name.casefold() in title.casefold()
            ):
                target_dialog = dialog
                break

        if target_dialog is None:
            raise RuntimeError(
                f"Telegram group '{group_name}' was not found in dialogs."
            )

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
                    async for msg in client.iter_messages(
                        target_dialog.entity, **iter_kwargs
                    ):
                        m_dt = getattr(msg, "date", None)
                        if (
                            fetch_min_dt is not None
                            and m_dt is not None
                            and m_dt < fetch_min_dt
                        ):
                            break
                        topic_msgs.append(msg)
                    break
                except FloodWaitError as fw:
                    print(f"FloodWait ({fw.seconds}s) on topic {tname or 'General'}...")
                    await asyncio.sleep(fw.seconds + 1)
                except Exception as exc:
                    if attempt == 2:
                        print(f"Warning on topic {tname or 'General'}: {exc}")
                    await asyncio.sleep(1)

            if topic_msgs:
                parsed = await _extract_from_messages(
                    messages=topic_msgs,
                    dialog=target_dialog,
                    topic_id=tid,
                    topic_name=tname,
                    from_date=from_date,
                    to_date=to_date,
                    tz=tz,
                    client=client,
                    sender_cache=sender_cache,
                    priority_lookup=lookup,
                )
                all_reports.extend(parsed)
    finally:
        await client.disconnect()

    return deduplicate_critical_location_reports(all_reports)


def build_sample_reports(
    priority_lookup: CommunePriorityLookup | None = None,
) -> list[CriticalLocationReport]:
    lookup = priority_lookup or default_commune_priority()
    samples = [
        {
            "text": (
                "Dealer: CA1\n"
                "Outlet Name: ម៉ី ម៉ី\n"
                "Phone: 012345678\n"
                "Outlet Type: R/T\n"
                "Banner Type: Parasol\n"
                "POSM: Parasol 1\n"
                "PROGRAM: Critical Location\n"
                "* Product Display: Yes\n"
                "*Remark Issues: OK"
            ),
            "topic": "R1_CA1",
            "sender": "MOEUN RATANA",
            "tid": "621498173",
            "date": "2026-12-18 09:10:00",
            "mid": 90001,
            "lat": 11.517266,
            "lon": 104.862429,
        },
        {
            "text": (
                "Dealer: KTL6\n"
                "Outlet Name: ចែ ដា\n"
                "Phone: 097111222\n"
                "Outlet Type: RT\n"
                "Banner Type:\n"
                "POSM: Cap 1, T-Shirt 1\n"
                "PROGRAM:\n"
                "* Product Display: Yes"
            ),
            "topic": "R3_KTL6",
            "sender": "KET IENG",
            "tid": "1414522247",
            "date": "2026-12-18 10:15:00",
            "mid": 90002,
            "lat": 13.0957,
            "lon": 103.2022,
        },
    ]
    out: list[CriticalLocationReport] = []
    for s in samples:
        rep = parse_critical_location_report(
            s["text"],
            topic_name=s["topic"],
            sender_name=s["sender"],
            telegram_id=s["tid"],
            message_date=s["date"],
            message_id=s["mid"],
            latitude=s["lat"],
            longitude=s["lon"],
            image_url=f"https://t.me/c/4402111118/{s['mid']}",
            priority_lookup=lookup,
            default_has_status="Yes",
        )
        if rep is not None:
            out.append(rep)
    return out


def _parse_date_arg(val: str | None) -> date | None:
    if not val:
        return None
    return datetime.strptime(val.strip(), "%Y-%m-%d").date()


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Scrape CMFB POSM Support Critical Location reports and export Excel."
    )
    parser.add_argument("--group-name", default=DEFAULT_GROUP_NAME)
    parser.add_argument("--topic-filter", default="")
    parser.add_argument("--from-date", default=None, help="YYYY-MM-DD")
    parser.add_argument("--to-date", default=None, help="YYYY-MM-DD")
    parser.add_argument("--json-file", default=None, help="Telegram Desktop result.json")
    parser.add_argument(
        "--output",
        default="exports/CMFB_POSM_Critical_Location_Tracking.xlsx",
    )
    parser.add_argument("--no-merge", action="store_true")
    parser.add_argument("--sample-data", action="store_true")
    args = parser.parse_args()

    from_d = _parse_date_arg(args.from_date)
    to_d = _parse_date_arg(args.to_date)
    lookup = default_commune_priority()

    if args.sample_data:
        reports = build_sample_reports(lookup)
    elif args.json_file:
        reports = parse_critical_location_json_export(
            Path(args.json_file),
            from_date=from_d,
            to_date=to_d,
            topic_filter=args.topic_filter,
            priority_lookup=lookup,
        )
    else:
        settings = Settings.load()
        reports = asyncio.run(
            scrape_critical_location_telegram(
                settings=settings,
                group_name=args.group_name,
                topic_filter=args.topic_filter,
                from_date=from_d,
                to_date=to_d,
                priority_lookup=lookup,
            )
        )

    out_path = export_critical_location_workbook(
        reports,
        Path(args.output),
        merge_existing=not args.no_merge,
        priority_lookup=lookup,
    )
    print(f"Exported {len(reports)} Critical Location report(s) -> {out_path}")
    return 0


if __name__ == "__main__":
    import sys
    if "--live-locations" in sys.argv:
        from live_location_tracking import POSM_ID, location_cli
        location_cli(POSM_ID)
        raise SystemExit(0)
    raise SystemExit(main())
