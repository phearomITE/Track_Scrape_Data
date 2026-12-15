"""Scrape and Track CMFB Calendar 2027 Telegram Reports.

Usage:
  # With sample data provided in user prompt:
  python calendar_scraper.py --sample-data

  # Live scraping from Telegram (requires network outside sandbox):
  python calendar_scraper.py --group-name "CMFB_Calendar 2027" --from-date 2026-11-14 --to-date 2026-12-31

  # From an exported text file:
  python calendar_scraper.py --chat-file exported_chat.txt
"""
from __future__ import annotations

import argparse
import asyncio
import os
import re
import sys
from datetime import date, datetime, time, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

from banner_tracker.calendar_exporter import export_calendar_workbook
from banner_tracker.calendar_parser import (
    CalendarReport,
    deduplicate_calendar_reports,
    extract_coordinates,
    extract_posm_calendar_count,
    is_calendar_report,
    parse_calendar_report,
    parse_chat_transcript,
)
from banner_tracker.pin_geography import default_pin_geography
from banner_tracker.reporting_period import (
    month_start,
    monthly_filename,
    resolve_monthly_export_range,
    resolve_reporting_range,
)
from banner_tracker.settings import Settings

ROOT = Path(__file__).resolve().parent

SAMPLE_TRANSCRIPT = """[18/11/2026 08:58] ផៃ មករា - Phai Makara: [ 3 photos ]

Dealer: CA1
Outlet Name: Touch Channy 
Phone : +85578868637
Outlet Type: DS
Banner Type :  
POSM: Calendar 1 
PROGRAM:
Emergency Outlet: 
Attacking Stock: 
Tour Program: 1
Key Wholesale: 1
Water:
C-Cola : 
Ize PET 300mL:
Ize PET 1500mL:
* Product Display :  
*Remark Issues:
[18/11/2026 08:58] ផៃ មករា - Phai Makara in reply to ផៃ មករា - Phai Makara:
> Photo
[ Location ]
https://maps.google.com/maps?q=11.664322,104.779886&ll=11.664322,104.779886&z=16
[18/11/2026 09:20] ផៃ មករា - Phai Makara: [ 3 photos ]

Dealer: CA1
Outlet Name: Che Chanthou 
Phone : +855963733081
Outlet Type: WS
Banner Type : 
POSM: Calendar 1
PROGRAM: 
Emergency Outlet: 
Attacking Stock: 
Tour Program: 1
Key Wholesale: 1
Water: 
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : yes
*Remark Issues:
[18/11/2026 09:20] ផៃ មករា - Phai Makara in reply to ផៃ មករា - Phai Makara:
> Dealer: CA1 Outlet Name: Che Chanthou  Phone :...
[ Location ]
https://maps.google.com/maps?q=11.678721,104.781615&ll=11.678721,104.781615&z=16
[18/11/2026 09:34] MOEUN RATANA: [ 5 photos ]

Dealer: CA1
Outlet Name: Depo E Houy
Phone : 016888558
Outlet Type: DS
Banner Type : 
POSM:Calendar 1
PROGRAM: 
Emergency Outlet: 
Attacking Stock: 
Tour Program: 
Key Wholesale: 
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues:
[18/11/2026 09:34] MOEUN RATANA in reply to MOEUN RATANA:
> Dealer: CA1 Outlet Name: Depo E Houy Phone :...
[ Location ]
https://maps.google.com/maps?q=11.654313,104.866937&ll=11.654313,104.866937&z=16
[18/11/2026 09:36] Heng Kimhong in reply to MOEUN RATANA:
> Dealer: CA1 Outlet Name: Depo E Houy Phone :...
បងបានបិតឬភ្ជួរប្រតិទិនជួនម៉ូយឬអត់ អតើឃើញរូបភាព?🙏
[18/11/2026 09:37] ផៃ មករា - Phai Makara: [ 3 photos ]

Dealer: CA1
Outlet Name: Sare Rany 
Phone : 093892495
Outlet Type: DS
Banner Type :
POSM: Calendar 1 
PROGRAM: 
Emergency Outlet: 
Attacking Stock: 
Tour Program: 1
Key Wholesale: 
Water: 
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : yes
*Remark Issues:
[18/11/2026 09:37] MOEUN RATANA in reply to Heng Kimhong:
> បងបានបិតឬភ្ជួរប្រតិទិនជួនម៉ូយឬអត់ អតើឃើញរូបភាព?🙏
[ Photo ]
[18/11/2026 09:37] ផៃ មករា - Phai Makara in reply to ផៃ មករា - Phai Makara:
> Photo
[ Location ]
https://maps.google.com/maps?q=11.683221,104.781231&ll=11.683221,104.781231&z=16
[18/11/2026 09:45] MOEUN RATANA: [ 3 photos ]

Dealer: CA1
Outlet Name: Ha Chheng 
Phone : 012710079
Outlet Type: DS
Banner Type : 
POSM:Calendar 1
PROGRAM: 
Emergency Outlet: 
Attacking Stock:
Tour Program: 
Key Wholesale: 
Water: 
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues:
[18/11/2026 09:45] MOEUN RATANA in reply to MOEUN RATANA:
> Dealer: CA1 Outlet Name: Ha Chheng  Phone :...
[ Location ]
https://maps.google.com/maps?q=11.651217,104.869238&ll=11.651217,104.869238&z=16
[18/11/2026 09:58] ផៃ មករា - Phai Makara: [ 3 photos ]

Dealer: CA1
Outlet Name: Puthea Sokna 
Phone : 068904440
Outlet Type: DS
Banner Type : 
POSM: Calendar 1 
PROGRAM: 
Emergency Outlet: 
Attacking Stock: 
Tour Program: 1
Key Wholesale: 1
Water: 1
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues:
[18/11/2026 09:58] ផៃ មករា - Phai Makara in reply to ផៃ មករា - Phai Makara:
> Photo
[ Location ]
https://maps.google.com/maps?q=11.691782,104.781039&ll=11.691782,104.781039&z=16
[18/11/2026 10:01] MOEUN RATANA: [ 3 photos ]

Dealer: CA1
Outlet Name: Srey Roth
Phone : 086607059
Outlet Type: DS
Banner Type : 
POSM: Calendar 1
PROGRAM: 
Emergency Outlet: 
Attacking Stock: 
Tour Program: 
Key Wholesale: 
Water: 
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues:
[18/11/2026 10:01] MOEUN RATANA in reply to MOEUN RATANA:
> Dealer: CA1 Outlet Name: Srey Roth Phone :...
[ Location ]
https://maps.google.com/maps?q=11.649257,104.870701&ll=11.649257,104.870701&z=16
[18/11/2026 10:11] MOEUN RATANA: [ 3 photos ]

Dealer: CA1
Outlet Name: Keo Dara 
Phone : 0888806767
Outlet Type: WS
Banner Type : 
POSM: Calendar 1
PROGRAM: 
Emergency Outlet:
Attacking Stock: 
Tour Program: 1
Key Wholesale: 1
Water:
C-Cola: 
Ize PET 300mL:
Ize PET 1500mL: 
* Product Display: yes
*Remark Issues:
[18/11/2026 10:11] MOEUN RATANA in reply to MOEUN RATANA:
> Dealer: CA1 Outlet Name: Keo Dara  Phone :...
[ Location ]
https://maps.google.com/maps?q=11.647275,104.872245&ll=11.647275,104.872245&z=16
[18/11/2026 10:18] ផៃ មករា - Phai Makara: [ 3 photos ]

Dealer: CA1
Outlet Name: Borun VouchEng 
Phone : 089388816
Outlet Type: WS
Banner Type :  
POSM: Calendar 1 
PROGRAM:
Emergency Outlet: 
Attacking Stock: 
Tour Program: 1
Key Wholesale: 1
Water:
C-Cola : 
Ize PET 300mL: 
Ize PET 1500mL: 
* Product Display : Yes
*Remark Issues:
[18/11/2026 10:18] ផៃ មករា - Phai Makara in reply to ផៃ មករា - Phai Makara:
> Photo
[ Location ]
https://maps.google.com/maps?q=11.724827,104.784235&ll=11.724827,104.784235&z=16
[18/11/2026 10:26] MOEUN RATANA: [ 3 photos ]

Dealer: CA1
Outlet Name: Sochan Rith 
Phone : 012619876
Outlet Type: WS
Banner Type : 
POSM: Calendar 1
PROGRAM: 
Emergency Outlet: 
Attacking Stock: 
Tour Program: 
Key Wholesale: 
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues:
[18/11/2026 10:27] MOEUN RATANA in reply to MOEUN RATANA:
> Dealer: CA1 Outlet Name: Sochan Rith  Phone :...
[ Location ]
https://maps.google.com/maps?q=11.637939,104.884298&ll=11.637939,104.884298&z=16
[18/11/2026 11:03] ផៃ មករា - Phai Makara: [ 3 photos ]

Dealer: CA1
Outlet Name: Kong Makara 
Phone : 015508039
Outlet Type: WS
Banner Type : 
POSM: Calendar 1 
PROGRAM: 
Emergency Outlet: 
Attacking Stock: 
Tour Program: 1
Key Wholesale:1
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues:
[18/11/2026 11:03] MOEUN RATANA: [ 3 photos ]

Dealer: CA1
Outlet Name: Mak ahlyza
Phone : 092129414
Outlet Type: DS
Banner Type : 
POSM: Calendar 1
PROGRAM: 
Emergency Outlet:
Attacking Stock: 
Tour Program: 
Key Wholesale: 
Water:
C-Cola:
Ize PET 300mL: 
Ize PET 1500mL: 
* Product Display :  
*Remark Issues:
[18/11/2026 11:03] MOEUN RATANA in reply to MOEUN RATANA:
> Dealer: CA1 Outlet Name: Mak ahlyza Phone :...
[ Location ]
https://maps.google.com/maps?q=11.605577,104.900635&ll=11.605577,104.900635&z=16
[18/11/2026 11:03] ផៃ មករា - Phai Makara in reply to ផៃ មករា - Phai Makara:
> Photo
[ Location ]
https://maps.google.com/maps?q=11.723204,104.786505&ll=11.723204,104.786505&z=16
[18/11/2026 11:17] MOEUN RATANA: [ 3 photos ]

Dealer: CA1
Outlet Name: Srey Mom 
Phone : 098448168
Outlet Type: Ws
Banner Type : 
POSM: Calendar 1
PROGRAM: 
Emergency Outlet: 
Attacking Stock: 
Tour Program: 1
Key Wholesale: 1
Water:  
C-Cola:
Ize PET 300mL:
Ize PET 1500mL: 
* Product Display :   yes 
*Remark Issues:
[18/11/2026 11:17] MOEUN RATANA in reply to MOEUN RATANA:
> Dealer: CA1 Outlet Name: Srey Mom  Phone :...
[ Location ]
https://maps.google.com/maps?q=11.605559,104.900509&ll=11.605559,104.900509&z=16
[18/11/2026 11:23] ផៃ មករា - Phai Makara: [ 3 photos ]

Dealer: CA1
Outlet Name: Rotha Mary 
Phone : +85570563849
Outlet Type: WS
Banner Type : 
POSM: Calendar 1 
PROGRAM: 
Emergency Outlet: 
Attacking Stock: 
Tour Program: 1
Key Wholesale: 1
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues:
[18/11/2026 11:23] ផៃ មករា - Phai Makara in reply to ផៃ មករា - Phai Makara:
> Photo
[ Location ]
https://maps.google.com/maps?q=11.706671,104.772868&ll=11.706671,104.772868&z=16
[18/11/2026 11:29] MOEUN RATANA: [ 3 photos ]

Dealer: CA1
Outlet Name: Sok Sovan 
Phone : 010351333
Outlet Type: Ds 
Banner Type : 
POSM: Calendar 1
PROGRAM: 
Emergency Outlet: 
Attacking Stock: 
Tour Program: 
Key Wholesale: 
Water:  
C-Cola:
Ize PET 300mL:
Ize PET 1500mL: 
* Product Display :   
*Remark Issues:
[18/11/2026 11:29] MOEUN RATANA in reply to MOEUN RATANA:
> Dealer: CA1 Outlet Name: Sok Sovan  Phone :...
[ Location ]
https://maps.google.com/maps?q=11.605617,104.900611&ll=11.605617,104.900611&z=16
[18/11/2026 11:38] ផៃ មករា - Phai Makara: [ 3 photos ]

Dealer: CA1
Outlet Name: Phal Im
Phone : +855965952238
Outlet Type: WS
Banner Type :
POSM: Calendar 1 
PROGRAM: 
Emergency Outlet:
Attacking Stock: 
Tour Program: 1
Key Wholesale: 1
Water:
C-Cola:
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues:
[18/11/2026 11:38] ផៃ មករា - Phai Makara in reply to ផៃ មករា - Phai Makara:
> Photo
[ Location ]
https://maps.google.com/maps?q=11.704573,104.768885&ll=11.704573,104.768885&z=16
[18/11/2026 13:22] ផៃ មករា - Phai Makara: [ 3 photos ]

Dealer: CA1
Outlet Name: Touch Ret 
Phone : 092684907
Outlet Type: WS
Banner Type : 
POSM: Calendar 1 
PROGRAM:
Emergency Outlet: 
Attacking Stock: 
Tour Program: 1
Key Wholesale: 1
Water: 
C-Cola: 
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : 
*Remark Issues:
[18/11/2026 13:22] ផៃ មករា - Phai Makara in reply to ផៃ មករា - Phai Makara:
> Photo
[ Location ]
https://maps.google.com/maps?q=11.696035,104.767992&ll=11.696035,104.767992&z=16
[18/11/2026 13:42] ផៃ មករា - Phai Makara: [ 3 photos ]

Dealer: CA1
Outlet Name: Sokha Sreymon
Phone : 087313943
Outlet Type: DS
Banner Type : 
POSM: Calendar 1 
PROGRAM:
Emergency Outlet: 
Attacking Stock: 
Tour Program: 1
Key Wholesale: 1
Water: 
C-Cola: 
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes 
*Remark Issues:
[18/11/2026 13:42] ផៃ មករា - Phai Makara in reply to ផៃ មករា - Phai Makara:
> Photo
[ Location ]
https://maps.google.com/maps?q=11.692639,104.773775&ll=11.692639,104.773775&z=16"""


async def scrape_calendar_telegram(
    group_name: str = "CMFB_Calendar 2027",
    from_date: date | None = None,
    to_date: date | None = None,
    limit: int | None = None,
) -> list[CalendarReport]:
    """Connect to Telegram via Telethon and extract Calendar reports and location pins."""
    try:
        from telethon import TelegramClient
        from telethon.tl.types import MessageMediaGeo, PeerChannel, PeerChat
    except ImportError:
        print("Telethon is required for live scraping. Install with: pip install telethon")
        return []

    settings = Settings.load(require_telegram=True)
    geo_resolver = default_pin_geography()
    client = TelegramClient(str(settings.session_path), settings.api_id, settings.api_hash)

    print(f"Connecting to Telegram with session {settings.session_path.name}...")
    await client.connect()
    if not await client.is_user_authorized():
        print("Telegram session not authorized. Please log in first.")
        await client.disconnect()
        return []

    me = await client.get_me()
    print(f"Logged in as: {me.first_name} (@{me.username or 'none'})")

    # Find the target group
    target_dialog = None
    async for dialog in client.iter_dialogs():
        if group_name.casefold() in dialog.title.casefold():
            target_dialog = dialog
            break

    if not target_dialog:
        print(f"Group matching '{group_name}' not found. Available dialogs:")
        async for dialog in client.iter_dialogs(limit=25):
            print(f"  - {dialog.title} (ID: {dialog.id})")
        await client.disconnect()
        return []

    print(f"Found target group: {target_dialog.title} (ID: {target_dialog.id})")

    tz = ZoneInfo(settings.timezone)
    min_dt = datetime.combine(from_date, time.min).replace(tzinfo=tz) if from_date else None
    max_dt = datetime.combine(to_date, time.max).replace(tzinfo=tz) if to_date else None
    # 30-minute buffer around window so midnight-adjacent pins/photos are never missed
    fetch_min_dt = (min_dt - timedelta(minutes=30)) if min_dt else None
    fetch_max_dt = (max_dt + timedelta(minutes=30)) if max_dt else None

    is_forum = getattr(target_dialog.entity, "forum", False)
    topics_map: dict[int, str] = {}
    if is_forum:
        print("Detected Telegram Forum topics. Discovering all topics...")
        try:
            try:
                from telethon.tl.functions.messages import GetForumTopicsRequest
                res = await client(GetForumTopicsRequest(
                    peer=target_dialog.entity,
                    offset_date=None,
                    offset_id=0,
                    offset_topic=0,
                    limit=100,
                ))
            except ImportError:
                from telethon.tl.functions.channels import GetForumTopicsRequest
                res = await client(GetForumTopicsRequest(
                    channel=target_dialog.entity,
                    offset_date=None,
                    offset_id=0,
                    offset_topic=0,
                    limit=100,
                ))
            for t in getattr(res, "topics", []):
                t_id = getattr(t, "id", None)
                t_title = getattr(t, "title", "")
                if t_id and t_title:
                    topics_map[t_id] = t_title
                    print(f"  - Topic: {t_title} (ID: {t_id})")
        except Exception as e:
            print(f"  Note on topic discovery: {e}")

    # Fetch messages and collect reports and pins (unlimited down to fetch_min_dt)
    raw_messages_dict: dict[int, Any] = {}
    message_topics: dict[int, str] = {}

    if is_forum and topics_map:
        for t_id, t_title in topics_map.items():
            print(f"Fetching messages in topic '{t_title}'...")
            try:
                async for message in client.iter_messages(target_dialog.entity, reply_to=t_id, limit=limit):
                    if fetch_min_dt and message.date < fetch_min_dt:
                        break
                    if fetch_max_dt and message.date > fetch_max_dt:
                        continue
                    raw_messages_dict[message.id] = message
                    message_topics[message.id] = t_title
            except Exception as e:
                print(f"Error fetching topic {t_title}: {e}")

    print("Fetching supergroup messages...")
    async for message in client.iter_messages(target_dialog.entity, limit=limit):
        if fetch_min_dt and message.date < fetch_min_dt:
            break
        if fetch_max_dt and message.date > fetch_max_dt:
            continue
        if message.id not in raw_messages_dict:
            raw_messages_dict[message.id] = message

    print(f"Retrieved {len(raw_messages_dict)} total messages.")

    # Sort chronological
    raw_messages = sorted(raw_messages_dict.values(), key=lambda m: m.date)

    reports_by_id: dict[int, CalendarReport] = {}
    reports_meta: dict[int, dict[str, Any]] = {}
    geos: list[dict[str, Any]] = []
    photos: list[dict[str, Any]] = []
    msg_by_id: dict[int, Any] = {m.id: m for m in raw_messages}

    sender_cache: dict[int, str] = {}
    fwd_cache: dict[Any, str] = {}

    for msg in raw_messages:
        text = msg.text or ""
        sender_id = getattr(msg, "sender_id", None)
        sender_name = sender_cache.get(sender_id, "")
        if not sender_name:
            sender = getattr(msg, "sender", None)
            if sender:
                first = getattr(sender, "first_name", "") or ""
                last = getattr(sender, "last_name", "") or ""
                sender_name = f"{first} {last}".strip()
                if sender_id and sender_name:
                    sender_cache[sender_id] = sender_name

        # If forwarded from another user or channel, extract forward author
        fwd_from = getattr(msg, "fwd_from", None)
        if fwd_from:
            fwd_name = getattr(fwd_from, "from_name", "") or ""
            if not fwd_name and hasattr(fwd_from, "from_id") and fwd_from.from_id:
                fwd_id = getattr(fwd_from.from_id, "user_id", None) or fwd_from.from_id
                fwd_name = fwd_cache.get(fwd_id, "")
                if not fwd_name and is_calendar_report(text):
                    try:
                        fwd_entity = await client.get_entity(fwd_from.from_id)
                        f_first = getattr(fwd_entity, "first_name", "") or ""
                        f_last = getattr(fwd_entity, "last_name", "") or ""
                        f_title = getattr(fwd_entity, "title", "") or ""
                        fwd_name = f"{f_first} {f_last}".strip() or f_title
                        if fwd_name:
                            fwd_cache[fwd_id] = fwd_name
                    except Exception:
                        pass
            if fwd_name:
                sender_name = fwd_name

        dt_local = msg.date.astimezone(tz).replace(tzinfo=None)
        reply_to = getattr(msg, "reply_to_msg_id", None)
        top_id = getattr(getattr(msg, "reply_to", None), "reply_to_top_id", None)
        topic_id = top_id or (reply_to if getattr(msg, "reply_to", None) else None)

        # Check for photo media
        has_photo = bool(getattr(msg, "photo", None) or (hasattr(msg, "media") and type(msg.media).__name__ in ("MessageMediaPhoto", "MessageMediaDocument")))
        if has_photo:
            photos.append({
                "id": msg.id,
                "sender_id": sender_id,
                "date": dt_local,
                "reply_to": reply_to,
                "topic_id": topic_id,
            })

        # Check for location media (MessageMediaGeo, MessageMediaVenue, MessageMediaGeoLive) or URL
        coords = None
        media_geo = getattr(getattr(msg, "media", None), "geo", None)
        if media_geo is not None and hasattr(media_geo, "lat") and hasattr(media_geo, "long"):
            coords = (float(media_geo.lat), float(media_geo.long))
        elif hasattr(msg, "geo") and msg.geo and hasattr(msg.geo, "lat") and hasattr(msg.geo, "long"):
            coords = (float(msg.geo.lat), float(msg.geo.long))
        else:
            coords = extract_coordinates(text)

        if coords:
            lat, lon = coords
            geos.append({
                "id": msg.id,
                "lat": lat,
                "lon": lon,
                "sender_id": sender_id,
                "sender_name": sender_name,
                "date": dt_local,
                "reply_to": reply_to,
                "topic_id": topic_id,
            })

        # Check for report
        if is_calendar_report(text):
            t_id = topic_id
            t_title = message_topics.get(msg.id, "")
            if not t_title and t_id in topics_map:
                t_title = topics_map[t_id]

            report = parse_calendar_report(
                text=text,
                submitted_at=dt_local,
                sender_name=sender_name,
                sender_id=sender_id,
                message_id=msg.id,
                image_message_id=msg.id if has_photo else None,
                group_id=target_dialog.id,
                topic_id=t_id,
                topic_title=t_title,
                latitude=coords[0] if coords else None,
                longitude=coords[1] if coords else None,
                geo_resolver=geo_resolver,
            )
            reports_by_id[msg.id] = report
            reports_meta[msg.id] = {
                "has_photo": has_photo,
                "reply_to": reply_to,
                "topic_id": t_id,
                "msg_dt_tz": msg.date.astimezone(tz),
            }

    # Multi-pass matching so high-confidence explicit replies are NEVER stolen by earlier proximity fallbacks
    used_geo_ids: set[int] = set()
    matched_geo_by_report: dict[int, dict[str, Any]] = {}

    def _assign_geo(report: CalendarReport, g: dict[str, Any], consume: bool = True) -> None:
        if consume:
            used_geo_ids.add(g["id"])
        matched_geo_by_report[report.message_id] = g
        report.latitude = g["lat"]
        report.longitude = g["lon"]
        report.has = "Yes"
        res = geo_resolver.resolve(g["lat"], g["lon"])
        report.province = res.province or ""
        report.district = res.district or ""
        report.commune = res.commune or ""
        report.commune_code = res.com_code or ""

    # Pre-mark embedded coordinates
    for r_id, report in reports_by_id.items():
        if report.latitude is not None and report.longitude is not None:
            report.has = "Yes"
            if not report.district or not report.province:
                res = geo_resolver.resolve(report.latitude, report.longitude)
                report.province = res.province or report.province
                report.district = res.district or report.district
                report.commune = res.commune or report.commune
                report.commune_code = res.com_code or report.commune_code

    # PASS 1: Explicit direct replies (Geo -> Report, or Report -> Geo) across ALL reports first
    for r_id, report in reports_by_id.items():
        if report.latitude is not None and report.longitude is not None:
            continue
        r_reply_to = reports_meta.get(r_id, {}).get("reply_to")
        for g in geos:
            if g["id"] not in used_geo_ids and g["reply_to"] == r_id:
                _assign_geo(report, g)
                break
        if report.latitude is None and r_reply_to:
            for g in geos:
                if g["id"] not in used_geo_ids and g["id"] == r_reply_to:
                    _assign_geo(report, g)
                    break

    # PASS 2: Reply chains (Geo -> Photo/Parent -> Report)
    for r_id, report in reports_by_id.items():
        if report.latitude is not None and report.longitude is not None:
            continue
        for g in geos:
            if g["id"] in used_geo_ids or not g["reply_to"]:
                continue
            parent = msg_by_id.get(g["reply_to"])
            if parent and getattr(parent, "reply_to_msg_id", None) == r_id:
                _assign_geo(report, g)
                break

    # Reserve any remaining geos that explicitly reply to a report ID (cannot be stolen by other reports)
    explicit_report_geos = {
        g["id"] for g in geos if g["reply_to"] in reports_by_id
    }

    # PASS 3: Message bundle proximity (same sender, same topic preferred, |id_diff| <= 20, |time_diff| <= 300s)
    for r_id, report in reports_by_id.items():
        if report.latitude is not None and report.longitude is not None:
            continue
        r_topic_id = reports_meta.get(r_id, {}).get("topic_id")
        candidates = []
        for g in geos:
            if g["id"] in used_geo_ids or g["id"] in explicit_report_geos:
                continue
            if g["sender_id"] == report.sender_id:
                id_diff = abs(g["id"] - report.message_id)
                time_diff = abs((g["date"] - report.submitted_at).total_seconds())
                same_topic = (g["topic_id"] == r_topic_id)
                if id_diff <= 20 and time_diff <= 300:
                    candidates.append((0 if same_topic else 1, id_diff, time_diff, g))
        if candidates:
            candidates.sort(key=lambda c: (c[0], c[1], c[2]))
            _assign_geo(report, candidates[0][3])

    # PASS 4: Proximity fallback (same sender, closest in time <= 900s / 15m)
    for r_id, report in reports_by_id.items():
        if report.latitude is not None and report.longitude is not None:
            continue
        r_topic_id = reports_meta.get(r_id, {}).get("topic_id")
        candidates = []
        for g in geos:
            if g["id"] in used_geo_ids or g["id"] in explicit_report_geos:
                continue
            if g["sender_id"] == report.sender_id:
                time_diff = abs((g["date"] - report.submitted_at).total_seconds())
                same_topic = (g["topic_id"] == r_topic_id)
                if time_diff <= 900:
                    candidates.append((0 if same_topic else 1, time_diff, g))
        if candidates:
            candidates.sort(key=lambda c: (c[0], c[1]))
            _assign_geo(report, candidates[0][2])

    # PASS 4b: Correction replies (Report -> Earlier Report) inherit parent report's resolved location
    for r_id, report in reports_by_id.items():
        if report.latitude is not None and report.longitude is not None:
            continue
        r_reply_to = reports_meta.get(r_id, {}).get("reply_to")
        if r_reply_to and r_reply_to in reports_by_id:
            parent_rep = reports_by_id[r_reply_to]
            if parent_rep.latitude is not None and parent_rep.longitude is not None:
                report.latitude = parent_rep.latitude
                report.longitude = parent_rep.longitude
                report.has = "Yes"
                report.province = parent_rep.province
                report.district = parent_rep.district
                report.commune = parent_rep.commune
                report.commune_code = parent_rep.commune_code

    # PASS 5: Match photo for Image link (report.image_message_id)
    for r_id, report in reports_by_id.items():
        if not report.image_message_id:
            for p in photos:
                if p["reply_to"] == r_id:
                    report.image_message_id = p["id"]
                    break
            matched_geo = matched_geo_by_report.get(r_id)
            if not report.image_message_id and matched_geo and matched_geo.get("reply_to"):
                p_id = matched_geo["reply_to"]
                if any(p["id"] == p_id for p in photos):
                    report.image_message_id = p_id
            if not report.image_message_id:
                p_cands = [p for p in photos if p["sender_id"] == report.sender_id and abs(p["id"] - report.message_id) <= 15]
                if p_cands:
                    p_cands.sort(key=lambda p: abs(p["id"] - report.message_id))
                    report.image_message_id = p_cands[0]["id"]

    # Keep only reports inside the requested [min_dt, max_dt] window (excluding buffer-only reports)
    results = []
    for r_id, report in reports_by_id.items():
        msg_dt_tz = reports_meta.get(r_id, {}).get("msg_dt_tz")
        if msg_dt_tz is not None:
            if min_dt and msg_dt_tz < min_dt:
                continue
            if max_dt and msg_dt_tz > max_dt:
                continue
        results.append(report)
    print(f"Scraped and matched {len(results)} Calendar reports ({sum(1 for r in results if r.has == 'Yes')} with locations).")
    deduped = deduplicate_calendar_reports(results)
    if len(deduped) < len(results):
        print(f"Removed {len(results) - len(deduped)} duplicate reports (counted only one based on Region, Dealer, Outlet Name, Phone, Lat Lon, Sender).")
    print(f"Final unique outlets: {len(deduped)} | Total Calendar: {sum(r.total_calendar for r in deduped)}")
    try:
        await client.disconnect()
    except Exception:
        pass
    return deduped


def main() -> None:
    parser = argparse.ArgumentParser(description="Scrape and track CMFB Calendar 2027 reports")
    parser.add_argument("--group-name", default="CMFB_Calendar 2027", help="Telegram group title")
    parser.add_argument("--report-month", default="2026-11", help="Reporting month (YYYY-MM)")
    parser.add_argument("--date-mode", default="single_day", choices=["single_day", "range", "month_to_date"], help="Date mode: single_day, range, or month_to_date")
    parser.add_argument("--selected-day", default="2026-11-18", help="Selected day when date-mode=single_day (YYYY-MM-DD)")
    parser.add_argument("--date-from", "--from-date", default="", dest="date_from", help="Start date (YYYY-MM-DD)")
    parser.add_argument("--date-to", "--to-date", default="", dest="date_to", help="End date (YYYY-MM-DD)")
    parser.add_argument("--sample-data", action="store_true", help="Process and export built-in sample reports")
    parser.add_argument("--chat-file", help="Parse reports from an exported text file")
    parser.add_argument("--template", default=str(ROOT / "templates" / "Template_Calendar_Tracking.xlsx"), help="Template workbook path")
    parser.add_argument("--output", default="", help="Output workbook path (defaults to CMFB Calendar 2027 Tracking in Month.xlsx)")
    parser.add_argument("--master-outlets-dir", default="", help="Directory containing Master Outlet Excel files (R1_Outlet.xlsx..R8_Outlet.xlsx)")
    parser.add_argument("--gps-boundary", type=float, default=30.0, help="GPS matching boundary in meters (default: 30.0)")
    parser.add_argument("--no-merge", action="store_true", help="Do not merge with existing month-to-date reports")
    args = parser.parse_args()

    # Resolve reporting and export range
    scrape_from, scrape_to = resolve_reporting_range(
        report_month=args.report_month,
        mode=args.date_mode,
        selected_day=args.selected_day,
        date_from=args.date_from,
        date_to=args.date_to,
        earliest="2026-11-14",
    )
    export_from, export_to = resolve_monthly_export_range(
        report_month=args.report_month,
        scrape_to=scrape_to,
        earliest="2026-11-14",
    )
    output_filename = args.output or monthly_filename("calendar", args.report_month)
    output_path = Path(output_filename) if Path(output_filename).is_absolute() else (ROOT / "exports" / output_filename)

    print(f"Date Mode: {args.date_mode} | Report Month: {args.report_month}")
    print(f"Scrape Window: {scrape_from} to {scrape_to}")
    print(f"Export Window (MTD): {export_from} to {export_to}")
    print(f"Target Output: {output_path}")

    template_path = Path(args.template)
    if not template_path.exists():
        candidate = Path(r"C:\Users\User\.gemini\antigravity\brain\2c57e7e2-4c1c-4bc9-acf1-bdefb59e2a17\.user_uploaded\media_1794984112536_43a6dafa.xlsx")
        if candidate.exists():
            template_path = candidate
        else:
            sys.exit(f"Template workbook not found: {template_path}")

    geo_resolver = default_pin_geography()
    reports: list[CalendarReport] = []

    if args.sample_data:
        print("Processing built-in sample reports from prompt...")
        reports = parse_chat_transcript(SAMPLE_TRANSCRIPT, geo_resolver=geo_resolver)
    elif args.chat_file:
        file_path = Path(args.chat_file)
        if not file_path.exists():
            sys.exit(f"Chat file not found: {file_path}")
        print(f"Parsing chat transcript from: {file_path}")
        text = file_path.read_text(encoding="utf-8", errors="replace")
        reports = parse_chat_transcript(text, geo_resolver=geo_resolver)
    else:
        # Live Telegram scrape for the resolved scrape range
        from_d = datetime.strptime(scrape_from, "%Y-%m-%d").date()
        to_d = datetime.strptime(scrape_to, "%Y-%m-%d").date()
        reports = asyncio.run(
            scrape_calendar_telegram(
                group_name=args.group_name,
                from_date=from_d,
                to_date=to_d,
            )
        )
        if not reports:
            print("No reports retrieved from live scrape. Loading existing or sample reports...")
            canonical = ROOT / "exports" / "CMFB_Calendar_2027_Tracking.xlsx"
            if canonical.is_file():
                from banner_tracker.calendar_exporter import load_calendar_reports_from_workbook
                reports = load_calendar_reports_from_workbook(canonical)
            else:
                reports = parse_chat_transcript(SAMPLE_TRANSCRIPT, geo_resolver=geo_resolver)

    # Ensure deduplication strictly based on Region, Dealer, Outlet Name, Phone, Lat Lon, Sender
    reports = deduplicate_calendar_reports(reports)
    print(f"\nScraped Outlets: {len(reports)} (Counted only one per Region, Dealer, Outlet Name, Phone, Lat Lon, Sender)")
    print(f"Scraped Calendar: {sum(r.total_calendar for r in reports)}")

    print(f"\nExporting to {output_path} (merge_existing={not args.no_merge}, export_from={export_from}, export_to={export_to})...")
    master_dir = Path(args.master_outlets_dir) if args.master_outlets_dir else None
    saved_path = export_calendar_workbook(
        template_path=template_path,
        output_path=output_path,
        reports=reports,
        merge_existing=not args.no_merge,
        export_from=export_from,
        export_to=export_to,
        master_outlets_dir=master_dir,
        gps_boundary_m=args.gps_boundary,
    )
    print(f"SUCCESS! Calendar tracking workbook generated at: {saved_path}")

    # Also keep exports/CMFB_Calendar_2027_Tracking.xlsx synchronized if output is monthly filename
    canonical_export = ROOT / "exports" / "CMFB_Calendar_2027_Tracking.xlsx"
    if canonical_export.resolve() != saved_path.resolve():
        import shutil
        try:
            shutil.copy2(saved_path, canonical_export)
            print(f"Synchronized canonical workbook at: {canonical_export}")
        except Exception as e:
            print(f"Note: Could not update canonical copy ({e})")

    # Summary of parsed results
    by_dealer: dict[str, int] = {}
    by_dist: dict[str, int] = {}
    for r in reports:
        by_dealer[r.dealer] = by_dealer.get(r.dealer, 0) + r.total_calendar
        key = f"{r.province} - {r.district}" if r.district else "Unresolved Location"
        by_dist[key] = by_dist.get(key, 0) + r.total_calendar

    print("\nSummary by Dealer:")
    for d, count in sorted(by_dealer.items()):
        print(f"  {d}: {count} calendars")

    print("\nSummary by District:")
    for dist, count in sorted(by_dist.items()):
        print(f"  {dist}: {count} calendars")


if __name__ == "__main__":
    main()
