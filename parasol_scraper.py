"""Scrape and Track CMFB Parasol 2027 Telegram Reports.

Usage:
  # With sample data provided in user prompt:
  python parasol_scraper.py --sample-data

  # Live scraping from Telegram Group_SO_Controll (Topic: Parasol):
  python parasol_scraper.py --from-date 2026-11-01 --to-date 2026-11-30

  # From an exported chat text file:
  python parasol_scraper.py --chat-file exported_chat.txt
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

from banner_tracker.groups import EXPECTED_REGION_DEALERS
from banner_tracker.parasol_exporter import export_parasol_workbook
from banner_tracker.parasol_parser import (
    PARASOL_BRANDS,
    ParasolReport,
    deduplicate_parasol_reports,
    extract_coordinates,
    extract_posm_parasol_count,
    is_parasol_report,
    parse_parasol_chat_transcript,
    parse_parasol_report,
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

SAMPLE_TRANSCRIPT = """[18/11/2026 08:58] Phai Makara: [ 3 photos ]

Dealer: CA1
Outlet Name: Touch Channy
Phone : +85578868637
Outlet Type: DS
Banner Type :
POSM: Parasol 1
PROGRAM:
Emergency Outlet:
Attacking Stock:
Tour Program: 1
Key Wholesale: 1
Water: 1
C-Cola: 1
CB ED: 1
Exprez: 1
Ize PET 300mL:
Ize PET 1500mL:
* Product Display :
*Remark Issues:
[18/11/2026 08:58] Phai Makara in reply to Phai Makara:
> Photo
[ Location ]
https://maps.google.com/maps?q=11.664322,104.779886&ll=11.664322,104.779886&z=16
[18/11/2026 09:20] Phai Makara: [ 3 photos ]

Dealer: CA1
Outlet Name: Che Chanthou
Phone : +855963733081
Outlet Type: WS
Banner Type :
POSM: Water Parasol 1
PROGRAM:
Emergency Outlet:
Attacking Stock:
Tour Program: 1
Key Wholesale: 1
Water: 1
C-Cola: 1
CB ED: 1
Exprez: 1
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : yes
*Remark Issues:
[18/11/2026 09:20] Phai Makara in reply to Phai Makara:
> Dealer: CA1 Outlet Name: Che Chanthou  Phone :...
[ Location ]
https://maps.google.com/maps?q=11.678721,104.781615&ll=11.678721,104.781615&z=16
[18/11/2026 09:34] MOEUN RATANA: [ 5 photos ]

Dealer: CA1
Outlet Name: Depo E Houy
Phone : 016888558
Outlet Type: DS
Banner Type :
POSM: Wurkz Parasol 1
PROGRAM:
Emergency Outlet:
Attacking Stock:
Tour Program:
Key Wholesale:
Water: 1
C-Cola: 1
CB ED: 1
Exprez: 1
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues:
[18/11/2026 09:34] MOEUN RATANA in reply to MOEUN RATANA:
> Dealer: CA1 Outlet Name: Depo E Houy Phone :...
[ Location ]
https://maps.google.com/maps?q=11.654313,104.866937&ll=11.654313,104.866937&z=16
[18/11/2026 09:45] MOEUN RATANA: [ 3 photos ]

Dealer: CA1
Outlet Name: Ha Chheng
Phone : 012710079
Outlet Type: DS
Banner Type :
POSM: Dazz Parasol 1
PROGRAM:
Emergency Outlet:
Attacking Stock:
Tour Program:
Key Wholesale:
Water: 1
C-Cola: 1
CB ED: 1
Exprez: 1
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues:
[18/11/2026 09:45] MOEUN RATANA in reply to MOEUN RATANA:
> Dealer: CA1 Outlet Name: Ha Chheng  Phone :...
[ Location ]
https://maps.google.com/maps?q=11.651217,104.869238&ll=11.651217,104.869238&z=16
[18/11/2026 10:01] MOEUN RATANA: [ 3 photos ]

Dealer: CA1
Outlet Name: Srey Roth
Phone : 086607059
Outlet Type: DS
Banner Type :
POSM: Exprez Parasol 1
PROGRAM:
Emergency Outlet:
Attacking Stock:
Tour Program:
Key Wholesale:
Water: 1
C-Cola: 1
CB ED: 1
Exprez: 1
Ize PET 300mL:
Ize PET 1500mL:
* Product Display : Yes
*Remark Issues:
[18/11/2026 10:01] MOEUN RATANA in reply to MOEUN RATANA:
> Dealer: CA1 Outlet Name: Srey Roth Phone :...
[ Location ]
https://maps.google.com/maps?q=11.649257,104.870701&ll=11.649257,104.870701&z=16
"""


def _extract_fwd_peer_id(msg: Any) -> int | None:
    """Extract numeric peer ID from a Telethon message's fwd_from.from_id."""
    fwd_from = getattr(msg, "fwd_from", None)
    original_peer = getattr(fwd_from, "from_id", None) if fwd_from else None
    if original_peer is None:
        return None
    for attr in ("user_id", "channel_id", "chat_id"):
        val = getattr(original_peer, attr, None)
        if val is not None:
            try:
                return int(val)
            except (TypeError, ValueError):
                pass
    try:
        return int(original_peer)
    except (TypeError, ValueError):
        return None


def _format_entity_name(entity: Any) -> str:
    """Format a Telethon User/Channel/Chat entity into a clean display name."""
    if entity is None:
        return ""
    first = str(getattr(entity, "first_name", "") or "").strip()
    last = str(getattr(entity, "last_name", "") or "").strip()
    full = f"{first} {last}".strip()
    if full:
        return full
    title = str(getattr(entity, "title", "") or "").strip()
    if title:
        return title
    username = str(getattr(entity, "username", "") or "").strip().lstrip("@")
    return username


def _is_bot_entity(entity: Any, name: str = "") -> bool:
    """Return True if entity or display name represents a Telegram bot (e.g. SO_Controller_Bot)."""
    if entity is not None:
        if getattr(entity, "bot", False):
            return True
        username = str(getattr(entity, "username", "") or "").strip().lower()
        if username.endswith("bot") or "controller_bot" in username:
            return True
    cleaned = (name or "").strip().lower()
    if cleaned.endswith("_bot") or cleaned == "so_controller_bot":
        return True
    return False


def _load_known_sender_names(db_path: Path) -> dict[int, str]:
    """Pre-load known Telegram user ID -> display name from local SQLite database."""
    cache: dict[int, str] = {}
    if not db_path or not db_path.exists():
        return cache
    try:
        import sqlite3
        con = sqlite3.connect(db_path, timeout=10)
        try:
            for query in (
                "SELECT sender_id, sender_name FROM banner_forms WHERE sender_id IS NOT NULL AND sender_name != '' GROUP BY sender_id",
                "SELECT sender_id, sender_name FROM outlet_visits WHERE sender_id IS NOT NULL AND sender_name != '' GROUP BY sender_id",
                "SELECT telegram_id, telegram_name FROM telegram_group_members WHERE telegram_id IS NOT NULL AND telegram_name != '' GROUP BY telegram_id",
                "SELECT sender_id, sender_name FROM gp_sender_activity WHERE sender_id IS NOT NULL AND sender_name != '' GROUP BY sender_id",
            ):
                try:
                    for row in con.execute(query):
                        uid = int(row[0])
                        name = str(row[1] or "").strip()
                        if uid > 0 and name and not _is_bot_entity(None, name) and uid not in cache:
                            cache[uid] = name
                except Exception:
                    pass
        finally:
            con.close()
    except Exception:
        pass
    return cache


def _original_sender_key(msg: Any) -> Any:
    """Return a stable key representing the original author (forwarded author if forwarded)."""
    fwd_from = getattr(msg, "fwd_from", None)
    if fwd_from:
        fwd_peer_id = _extract_fwd_peer_id(msg)
        if fwd_peer_id is not None:
            return ("fwd_id", fwd_peer_id)
        fwd_name = str(getattr(fwd_from, "from_name", "") or "").strip()
        if fwd_name:
            return ("fwd_name", fwd_name.casefold())
    return ("sender_id", getattr(msg, "sender_id", None))


async def _resolve_original_sender_name(
    msg: Any,
    client: Any,
    sender_cache: dict[int, str],
) -> str:
    """Resolve the original forwarded author (e.g. 'BO Vannoy') instead of the forwarding bot ('SO_Controller_Bot')."""
    fwd_from = getattr(msg, "fwd_from", None)
    if fwd_from is not None:
        # 1. Privacy-hidden forwards carry the visible author directly in from_name
        fwd_name = str(getattr(fwd_from, "from_name", "") or "").strip()
        if fwd_name and not _is_bot_entity(None, fwd_name):
            return fwd_name

        # 2. Public forwards carry from_id (PeerUser / PeerChannel / PeerChat)
        fwd_peer_id = _extract_fwd_peer_id(msg)
        if fwd_peer_id is not None and fwd_peer_id in sender_cache:
            cached = sender_cache[fwd_peer_id]
            if cached and not _is_bot_entity(None, cached):
                return cached

        # 3. Telethon's msg.forward helper often has the cached entity already loaded from getHistory
        fwd_obj = getattr(msg, "forward", None)
        if fwd_obj is not None:
            fwd_entity = getattr(fwd_obj, "sender", None) or getattr(fwd_obj, "chat", None)
            name = _format_entity_name(fwd_entity)
            if name and not _is_bot_entity(fwd_entity, name):
                if fwd_peer_id is not None:
                    sender_cache[fwd_peer_id] = name
                return name
            if client is not None:
                for getter_name in ("get_sender", "get_chat"):
                    getter = getattr(fwd_obj, getter_name, None)
                    if getter is None:
                        continue
                    try:
                        fwd_entity = await getter()
                        name = _format_entity_name(fwd_entity)
                        if name and not _is_bot_entity(fwd_entity, name):
                            if fwd_peer_id is not None:
                                sender_cache[fwd_peer_id] = name
                            return name
                    except Exception:
                        pass

        # 4. Direct Telethon entity lookup via client.get_entity(fwd_from.from_id) and numeric peer ID
        original_peer = getattr(fwd_from, "from_id", None)
        if client is not None:
            for lookup_target in (original_peer, fwd_peer_id):
                if lookup_target is None:
                    continue
                try:
                    entity = await client.get_entity(lookup_target)
                    name = _format_entity_name(entity)
                    if name and not _is_bot_entity(entity, name):
                        if fwd_peer_id is not None:
                            sender_cache[fwd_peer_id] = name
                        return name
                except Exception:
                    pass

        # 5. Channel post_author fallback if present
        post_author = str(getattr(fwd_from, "post_author", "") or "").strip()
        if post_author and not _is_bot_entity(None, post_author):
            if fwd_peer_id is not None:
                sender_cache[fwd_peer_id] = post_author
            return post_author

        # Cache negative lookup so we don't repeat RPCs for an unresolvable peer
        if fwd_peer_id is not None and fwd_peer_id not in sender_cache:
            sender_cache[fwd_peer_id] = ""

        # IMPORTANT: Never fall back to SO_Controller_Bot when the message is forwarded!
        if fwd_peer_id is not None:
            return f"User {fwd_peer_id}"
        return ""

    # Fallback: direct sender (only when message is NOT forwarded)
    sender_id = getattr(msg, "sender_id", None)
    if sender_id is not None and int(sender_id) in sender_cache and sender_cache[int(sender_id)]:
        return sender_cache[int(sender_id)]

    sender = getattr(msg, "sender", None)
    name = _format_entity_name(sender)
    if name:
        if sender_id is not None:
            sender_cache[int(sender_id)] = name
        return name
    return ""


GROUP_NAME_RE = re.compile(r"(?i)\b(R[1-8])\s*[-_ ]\s*([A-Z]{2,5}\d+)\b")


async def _discover_65_dealer_groups(client: Any, settings: Settings) -> list[tuple[str, str, Any]]:
    """Discover the exact 65 dealer Execution groups (R1-R8), identical to Banner Tracking."""
    keyword = settings.group_keyword.casefold()
    seen: set[tuple[str, str]] = set()
    groups: list[tuple[str, str, Any]] = []
    async for dialog in client.iter_dialogs():
        if not getattr(dialog, "is_group", False):
            continue
        title = str(getattr(dialog, "name", "") or getattr(dialog, "title", "") or "")
        if keyword not in title.casefold():
            continue
        match = GROUP_NAME_RE.search(title)
        if not match:
            continue
        region, dealer = match.group(1).upper(), match.group(2).upper()
        if (region, dealer) not in EXPECTED_REGION_DEALERS:
            continue
        if (region, dealer) in seen:
            continue
        seen.add((region, dealer))
        groups.append((region, dealer, dialog))
    groups.sort(key=lambda item: (item[0], item[1]))
    return groups


async def _extract_reports_from_dialog(
    *,
    client: Any,
    dialog: Any,
    group_region: str,
    group_dealer: str,
    topic_name: str,
    from_date: date | None,
    to_date: date | None,
    fetch_min_dt: datetime | None,
    fetch_max_dt: datetime | None,
    tz: ZoneInfo,
    limit: int | None,
    sender_cache: dict[int, str],
    geo_resolver: Any,
    require_parasol_keyword: bool,
    semaphore: asyncio.Semaphore,
    index_label: str,
) -> list[ParasolReport]:
    """Fetch and parse Parasol reports from a single Telegram group/topic."""
    try:
        from telethon.errors import FloodWaitError
    except ImportError:
        FloodWaitError = Exception  # type: ignore[misc,assignment]

    async with semaphore:
        is_forum = getattr(dialog.entity, "forum", False)
        topic_id = None
        if is_forum and topic_name:
            try:
                try:
                    from telethon.tl.functions.messages import GetForumTopicsRequest
                    res = await client(GetForumTopicsRequest(
                        peer=dialog.entity,
                        offset_date=None,
                        offset_id=0,
                        offset_topic=0,
                        limit=100,
                    ))
                except ImportError:
                    from telethon.tl.functions.channels import GetForumTopicsRequest
                    res = await client(GetForumTopicsRequest(
                        channel=dialog.entity,
                        offset_date=None,
                        offset_id=0,
                        offset_topic=0,
                        limit=100,
                    ))
                for t in getattr(res, "topics", []):
                    t_title = getattr(t, "title", "")
                    if topic_name.casefold() in t_title.casefold():
                        topic_id = getattr(t, "id", None)
                        break
            except Exception:
                pass

        group_messages: list[Any] = []
        iter_kwargs: dict[str, Any] = {"limit": limit}
        if topic_id:
            iter_kwargs["reply_to"] = topic_id

        for attempt in range(3):
            try:
                group_messages.clear()
                async for msg in client.iter_messages(dialog.entity, **iter_kwargs):
                    if fetch_min_dt and msg.date < fetch_min_dt:
                        break
                    if fetch_max_dt and msg.date > fetch_max_dt:
                        continue
                    group_messages.append(msg)
                break
            except FloodWaitError as exc:
                wait_s = getattr(exc, "seconds", 5) + 1
                print(f"  {index_label} FloodWait {wait_s}s; waiting...")
                await asyncio.sleep(wait_s)
            except Exception as exc:
                if attempt == 2:
                    print(f"  {index_label} Error fetching messages: {exc}")
                else:
                    await asyncio.sleep(2)

        if not group_messages:
            return []

        group_messages.sort(key=lambda m: m.date)

        # Pass 1: Identify photos, album counts, and GPS pins within this group
        photos_by_mid: dict[int, int] = {}
        album_photo_counts: dict[int, int] = {}
        geos: list[dict[str, Any]] = []

        for msg in group_messages:
            text = msg.text or ""
            sender_id = getattr(msg, "sender_id", None)
            orig_key = _original_sender_key(msg)
            dt_local = msg.date.astimezone(tz).replace(tzinfo=None)
            reply_to = getattr(msg, "reply_to_msg_id", None)
            mg_id = getattr(msg, "grouped_id", None)

            has_photo = bool(
                getattr(msg, "photo", None)
                or (hasattr(msg, "media") and type(msg.media).__name__ in ("MessageMediaPhoto", "MessageMediaDocument"))
            )
            if has_photo:
                photos_by_mid[msg.id] = 1
                if mg_id is not None:
                    album_photo_counts[mg_id] = album_photo_counts.get(mg_id, 0) + 1

            coords = None
            media_geo = getattr(getattr(msg, "media", None), "geo", None)
            if media_geo is not None and hasattr(media_geo, "lat") and hasattr(media_geo, "long"):
                coords = (float(media_geo.lat), float(media_geo.long))
            elif hasattr(msg, "geo") and msg.geo and hasattr(msg.geo, "lat") and hasattr(msg.geo, "long"):
                coords = (float(msg.geo.lat), float(msg.geo.long))
            else:
                coords = extract_coordinates(text)

            if coords:
                geos.append({
                    "id": msg.id,
                    "lat": coords[0],
                    "lon": coords[1],
                    "sender_id": sender_id,
                    "orig_key": orig_key,
                    "date": dt_local,
                    "reply_to": reply_to,
                })

        # Pass 2: Parse Parasol reports and pair GPS pins strictly within this group
        group_reports: list[ParasolReport] = []
        used_geos: set[int] = set()
        seen_albums: set[int] = set()

        for msg in group_messages:
            text = msg.text or ""
            if not is_parasol_report(text, require_parasol_keyword=require_parasol_keyword):
                continue

            mg_id = getattr(msg, "grouped_id", None)
            if mg_id is not None and mg_id in seen_albums:
                continue

            sender_id = getattr(msg, "sender_id", None)
            orig_key = _original_sender_key(msg)
            dt_local = msg.date.astimezone(tz).replace(tzinfo=None)
            reply_to = getattr(msg, "reply_to_msg_id", None)

            # Enforce strict date window on report date (buffer was only for adjacent pins)
            if from_date and dt_local.date() < from_date:
                continue
            if to_date and dt_local.date() > to_date:
                continue

            sender_name = await _resolve_original_sender_name(msg, client, sender_cache)

            # Find paired GPS coordinate (1-to-1, never reused)
            matched_lat = None
            matched_lon = None

            # Priority 1: Direct reply between form and GPS pin
            for g in geos:
                if g["id"] in used_geos:
                    continue
                if g["reply_to"] == msg.id or reply_to == g["id"]:
                    matched_lat = g["lat"]
                    matched_lon = g["lon"]
                    used_geos.add(g["id"])
                    break

            # Priority 2a: Nearest GPS pin from exact same original author within +-5 minutes
            if matched_lat is None:
                best_g = None
                best_diff = 301.0
                for g in geos:
                    if g["id"] in used_geos:
                        continue
                    if g["orig_key"] == orig_key:
                        diff_secs = abs((g["date"] - dt_local).total_seconds())
                        if diff_secs <= 300 and diff_secs < best_diff:
                            best_diff = diff_secs
                            best_g = g
                if best_g is not None:
                    matched_lat = best_g["lat"]
                    matched_lon = best_g["lon"]
                    used_geos.add(best_g["id"])

            # Priority 2b: Fallback to nearest same-posting-sender GPS pin within +-5 minutes
            if matched_lat is None:
                best_g = None
                best_diff = 301.0
                for g in geos:
                    if g["id"] in used_geos:
                        continue
                    if g["sender_id"] == sender_id:
                        diff_secs = abs((g["date"] - dt_local).total_seconds())
                        if diff_secs <= 300 and diff_secs < best_diff:
                            best_diff = diff_secs
                            best_g = g
                if best_g is not None:
                    matched_lat = best_g["lat"]
                    matched_lon = best_g["lon"]
                    used_geos.add(best_g["id"])

            # Priority 3: Coordinates inside report text
            if matched_lat is None:
                in_text = extract_coordinates(text)
                if in_text:
                    matched_lat, matched_lon = in_text

            photo_cnt = album_photo_counts.get(mg_id, 0) if mg_id is not None else photos_by_mid.get(msg.id, 0)
            if photo_cnt <= 0:
                photo_cnt = 1  # text-only or adjacent photo fallback

            rep = parse_parasol_report(
                text,
                message_id=msg.id,
                message_date=dt_local,
                sender=sender_name,
                latitude=matched_lat,
                longitude=matched_lon,
                photo_count=photo_cnt,
                media_group_id=mg_id,
                pin_geo=geo_resolver,
                group_dealer=group_dealer,
                group_region=group_region,
                chat_id=int(dialog.id),
                require_parasol_keyword=require_parasol_keyword,
            )
            if rep:
                if mg_id is not None:
                    seen_albums.add(mg_id)
                group_reports.append(rep)

        if group_reports:
            print(f"  {index_label} {group_region}-{group_dealer or dialog.title}: {len(group_messages)} msgs -> {len(group_reports)} Parasol reports")
        return group_reports


async def scrape_parasol_telegram(
    group_name: str = "Group_SO_Controll",
    target_chat_id: int = -1003887339884,
    topic_name: str = "Parasol",
    from_date: date | None = None,
    to_date: date | None = None,
    limit: int | None = None,
    use_65_groups: bool = True,
) -> list[ParasolReport]:
    """Connect to Telegram via Telethon and extract Parasol reports.

    By default (``use_65_groups=True``), discovers and scrapes the exact 65 dealer
    Execution groups (R1-R8) concurrently — identical to Banner Tracking.
    Set ``use_65_groups=False`` to scrape from ``Group_SO_Controll`` (Topic: Parasol).
    """
    try:
        from telethon import TelegramClient
        from telethon.network.connection.tcpabridged import ConnectionTcpAbridged
    except ImportError:
        print("Telethon is required for live scraping. Install with: pip install telethon")
        return []

    settings = Settings.load(require_telegram=True)
    geo_resolver = default_pin_geography()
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

    print(f"Connecting to Telegram with session {settings.session_path.name}...")
    await client.connect()
    if not await client.is_user_authorized():
        print("Telegram session not authorized. Please log in first.")
        await client.disconnect()
        return []

    me = await client.get_me()
    print(f"Logged in as: {me.first_name} (@{getattr(me, 'username', '') or 'none'})")

    tz = ZoneInfo(settings.timezone)
    min_dt = datetime.combine(from_date, time.min).replace(tzinfo=tz) if from_date else None
    max_dt = datetime.combine(to_date, time.max).replace(tzinfo=tz) if to_date else None
    fetch_min_dt = (min_dt - timedelta(minutes=30)) if min_dt else None
    fetch_max_dt = (max_dt + timedelta(minutes=30)) if max_dt else None

    # Pre-load known SO sender names from local SQLite DB so sender lookups are instant
    sender_cache = _load_known_sender_names(settings.database_path)
    print(f"Pre-loaded {len(sender_cache)} known SO sender names from local DB.")

    all_reports: list[ParasolReport] = []
    semaphore = asyncio.Semaphore(max(1, settings.scrape_concurrency))

    try:
        if use_65_groups:
            dealer_groups = await _discover_65_dealer_groups(client, settings)
            print(
                f"Discovered {len(dealer_groups)}/{settings.expected_groups} dealer Execution groups "
                f"(concurrency={settings.scrape_concurrency})."
            )
            if not dealer_groups:
                print(f"No dealer groups matched keyword '{settings.group_keyword}'.")
                return []

            tasks = [
                _extract_reports_from_dialog(
                    client=client,
                    dialog=dlg,
                    group_region=reg,
                    group_dealer=dlr,
                    topic_name="",
                    from_date=from_date,
                    to_date=to_date,
                    fetch_min_dt=fetch_min_dt,
                    fetch_max_dt=fetch_max_dt,
                    tz=tz,
                    limit=limit,
                    sender_cache=sender_cache,
                    geo_resolver=geo_resolver,
                    require_parasol_keyword=True,
                    semaphore=semaphore,
                    index_label=f"[{idx}/{len(dealer_groups)}]",
                )
                for idx, (reg, dlr, dlg) in enumerate(dealer_groups, start=1)
            ]
            results = await asyncio.gather(*tasks)
            for group_reps in results:
                all_reports.extend(group_reps)
        else:
            target_dialog = None
            async for dialog in client.iter_dialogs():
                if dialog.id == target_chat_id or (
                    target_chat_id and str(dialog.id).endswith(str(abs(target_chat_id))[-10:])
                ):
                    target_dialog = dialog
                    break
                if group_name and group_name.casefold() in dialog.title.casefold():
                    target_dialog = dialog
                    break

            if not target_dialog:
                print(f"No matching dialog found for group_name='{group_name}' or chat_id={target_chat_id}.")
                return []

            print(f"Found target group: {target_dialog.title} (ID: {target_dialog.id})")
            all_reports = await _extract_reports_from_dialog(
                client=client,
                dialog=target_dialog,
                group_region="",
                group_dealer="",
                topic_name=topic_name,
                from_date=from_date,
                to_date=to_date,
                fetch_min_dt=fetch_min_dt,
                fetch_max_dt=fetch_max_dt,
                tz=tz,
                limit=limit,
                sender_cache=sender_cache,
                geo_resolver=geo_resolver,
                require_parasol_keyword=False,
                semaphore=semaphore,
                index_label="[1/1]",
            )
    finally:
        await client.disconnect()

    all_reports.sort(key=lambda r: (r.message_date, r.dealer, str(r.message_id)))
    deduped = deduplicate_parasol_reports(all_reports)
    bot_count = sum(1 for r in deduped if _is_bot_entity(None, r.sender))
    unresolved_count = sum(1 for r in deduped if not r.sender or r.sender.startswith("User "))
    print(
        f"Sender resolution summary: {len(deduped) - bot_count - unresolved_count}/{len(deduped)} resolved to SO names "
        f"({unresolved_count} unresolved IDs, {bot_count} bot names)."
    )
    return deduped


def main():
    parser = argparse.ArgumentParser(description="CMFB Parasol 2027 Scraper & Exporter")
    parser.add_argument("--from-date", help="Start date (YYYY-MM-DD)")
    parser.add_argument("--to-date", help="End date (YYYY-MM-DD)")
    parser.add_argument("--use-so-group", action="store_true", help="Scrape from Group_SO_Controll (Topic: Parasol) instead of the 65 dealer groups")
    parser.add_argument("--group-name", default="Group_SO_Controll", help="Target Telegram Group (when --use-so-group is set)")
    parser.add_argument("--chat-id", type=int, default=-1003887339884, help="Target Telegram Chat ID (when --use-so-group is set)")
    parser.add_argument("--topic-name", default="Parasol", help="Target Forum Topic (when --use-so-group is set)")
    parser.add_argument("--chat-file", help="Exported chat transcript text file")
    parser.add_argument("--sample-data", action="store_true", help="Run with built-in sample transcript")
    parser.add_argument("--export-path", help="Path to save output Excel file")
    parser.add_argument("--template-path", help="Path to Parasol template Excel file")
    args = parser.parse_args()

    geo_resolver = default_pin_geography()
    template_file = Path(args.template_path or "templates/Template_Parasol_Tracking.xlsx")
    if not template_file.exists():
        template_file = Path("templates/Template_Calendar_Tracking.xlsx")

    output_dir = Path("exports")
    output_dir.mkdir(parents=True, exist_ok=True)
    canonical_output = output_dir / "CMFB_Parasol_2027_Tracking.xlsx"
    target_output = Path(args.export_path) if args.export_path else canonical_output

    reports: list[ParasolReport] = []
    f_date_str = args.from_date or ""
    t_date_str = args.to_date or ""

    if args.sample_data:
        print("Running with sample Parasol chat transcript...")
        reports = parse_parasol_chat_transcript(SAMPLE_TRANSCRIPT, pin_geo=geo_resolver)
    elif args.chat_file:
        chat_path = Path(args.chat_file)
        if not chat_path.exists():
            print(f"Chat file not found: {chat_path}")
            sys.exit(1)
        print(f"Reading chat file: {chat_path}...")
        content = chat_path.read_text(encoding="utf-8", errors="ignore")
        reports = parse_parasol_chat_transcript(content, pin_geo=geo_resolver)
    else:
        # Live Telegram scrape
        f_date = datetime.strptime(args.from_date, "%Y-%m-%d").date() if args.from_date else date.today()
        t_date = datetime.strptime(args.to_date, "%Y-%m-%d").date() if args.to_date else date.today()
        f_date_str = f_date.isoformat()
        t_date_str = t_date.isoformat()
        mode_label = "Group_SO_Controll (Topic: Parasol)" if args.use_so_group else "65 Dealer Execution Groups (R1-R8)"
        print(f"Scraping live Telegram [{mode_label}]: {f_date} to {t_date}...")
        reports = asyncio.run(scrape_parasol_telegram(
            group_name=args.group_name,
            target_chat_id=args.chat_id,
            topic_name=args.topic_name,
            from_date=f_date,
            to_date=t_date,
            use_65_groups=not args.use_so_group,
        ))

    print(f"Extracted {len(reports)} valid Parasol reports.")
    total_qty = sum(r.total_parasol for r in reports)
    print(f"Total Parasol Quantity: {total_qty}")

    # Export to Excel
    exported = export_parasol_workbook(
        template_path=template_file,
        output_path=target_output,
        reports=reports,
        date_from=f_date_str,
        date_to=t_date_str,
    )
    print(f"SUCCESS! Exported Parasol Tracking Workbook: {exported.resolve()}")


if __name__ == "__main__":
    main()
