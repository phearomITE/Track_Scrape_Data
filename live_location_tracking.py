"""Live location tracking for the two project notebooks."""
import json
import re
from hashlib import sha256
from shutil import copyfile
from collections import defaultdict
from dataclasses import asdict, replace
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook
from banner_tracker.commune import CommuneResolver
from banner_tracker.location_report_layout import finalize_location_layout
from banner_tracker.location_blocks import LocationBlock, add_block_totals, excluded_sender
from banner_tracker.posm_usage import add_activity_sheets, parasol_usage
from banner_tracker.critical_location_parser import (
    CriticalLocationReport, _extract_fields, extract_coordinates_from_text, infer_region_dealer,
)
from engagement_project_scraper import (
    GROUP_ID, GROUP_NAME, fetch_live, load_engagement_priority, local_time,
    style_table, write_workbook, append_text_row,
)

POSM_ID = 4402111118
BOUNDARY = Path(__file__).resolve().parent / "reference" / "Commune_Boundary.kml"
ENG_HEADERS = ["No.", "Sender_Name", "Telegram_ID", "Timestamp", "Region", "Dealer", "Latitude", "Longitude", "COM_CODE"]
POSM_HEADERS = ["No", "Sender_Name", "Timestamp", "Region", "Dealer", "Text", "Outlet Name", "Phone", "POSM", "Amount", "Latitude", "Longitude", "COM_CODE"]


def date_window(mode, selected, first, last):
    if mode == "single_day":
        start = end = date.fromisoformat(selected)
    elif mode == "range":
        start, end = date.fromisoformat(first), date.fromisoformat(last)
    else:
        raise ValueError("Choose single_day or range.")
    if end < start:
        raise ValueError("The end date precedes the start date.")
    return start, end


def author_id(message):
    if message.get("forwarded_from") or message.get("forwarded_from_id"):
        return str(message.get("forwarded_from_id") or "")
    return str(message.get("from_id") or "")


def telegram_sender_id(message):
    """Account that posted into this group, distinct from a forwarded author."""
    return str(message.get("from_id") or message.get("forwarded_from_id") or "")


def location_sender_key(message):
    forwarded_author = author_id(message) or message.get("forwarded_from") or ""
    return telegram_sender_id(message), forwarded_author


def posm_amount(value):
    # Keep compound product descriptions intact; assign a quantity only when explicit.
    match = re.fullmatch(r"\s*([^\d+;&\n]+?)\s*[:=xX*\-]?\s*(\d+)\s*(?:pcs?|units?)?\s*", value, re.I)
    return (match[1].strip(), int(match[2])) if match else (value, None)


async def recover_photo_locations(group_id, messages, captions, pins, linked, resolver, seed=None):
    from telethon import TelegramClient
    from banner_tracker.settings import Settings
    from banner_tracker.photo_coordinates import photo_coordinates

    photos = defaultdict(list)
    for message in messages:
        if message.get("photo"):
            photos[message.get("album_id") or message["id"]].append(message)
    by_id = {m["id"]: m for m in messages}
    # Fill missing pin/report links. Explicit parent links win; otherwise only
    # accept a unique, mutual nearest candidate from the same sender and topic.
    used_captions = set(linked.values())
    for pid in pins.keys() - linked.keys():
        pin = by_id[pid]
        parent = by_id.get(pin.get("reply_to_message_id"), {})
        parent_album = parent.get("album_id")
        album_captions = [m["id"] for m in photos.get(parent_album, []) if m["id"] in captions]
        target = parent["id"] if parent.get("id") in captions else album_captions[0] if len(album_captions) == 1 else None
        if target is not None and target not in used_captions:
            linked[pid] = target
            used_captions.add(target)
    choices = {}
    reverse = defaultdict(list)
    for pid in pins.keys() - linked.keys():
        pin = by_id[pid]
        candidates = [cid for cid in captions.keys() - used_captions
                      if telegram_sender_id(pin) and location_sender_key(pin) == location_sender_key(by_id[cid])
                      and pin.get("topic_id") == by_id[cid].get("topic_id")
                      and abs((local_time(pin)-local_time(by_id[cid])).total_seconds()) <= 120]
        choices[pid] = candidates
        for cid in candidates:
            reverse[cid].append(pid)
    for pid, candidates in choices.items():
        if len(candidates) == 1 and len(reverse[candidates[0]]) == 1:
            linked[pid] = candidates[0]
            used_captions.add(candidates[0])
    recovered = {
        mid: result for mid, result in (seed or {}).items()
        if mid in captions and mid not in used_captions and mid not in pins
    }
    pending = []
    for group in photos.values():
        targets = [m for m in group if m["id"] in captions
                   and m["id"] not in used_captions and m["id"] not in pins
                   and m["id"] not in recovered]
        if targets:
            pending.append((group, targets))
    if not pending:
        return recovered

    settings = Settings.load()
    client = TelegramClient(str(settings.session_path), settings.api_id, settings.api_hash)
    await client.connect()
    try:
        entity = await client.get_input_entity(int(f"-100{group_id}"))
        for group, targets in pending:
            photo_ids = [m["id"] for m in group]
            fetched = await client.get_messages(entity, ids=photo_ids)
            media_by_id = {m.id: m.photo for m in fetched if m and m.photo}
            results = {}
            for target in targets:
                for photo_id in sorted(photo_ids, key=lambda mid: mid != target["id"]):
                    if photo_id not in media_by_id:
                        continue
                    if photo_id not in results:
                        data = await client.download_media(media_by_id[photo_id], file=bytes)
                        results[photo_id] = await photo_coordinates(data, resolver) if data else None
                    pair = results[photo_id]
                    if pair:
                        recovered[target["id"]] = (photo_id, pair)
                        break
    finally:
        await client.disconnect()
    return recovered


async def link_parent_reply_locations(group_id, captions, messages, by_id, pins, linked, topics):
    """Use GPS replies attached to a referenced report outside the selected day."""
    from telethon import TelegramClient
    from banner_tracker.settings import Settings

    parents = defaultdict(list)
    for cid in captions:
        parent_id = by_id[cid].get("reply_to_message_id")
        if parent_id and parent_id not in by_id and cid not in linked.values():
            parents[parent_id].append(cid)
    if not parents:
        return
    settings = Settings.load()
    client = TelegramClient(str(settings.session_path), settings.api_id, settings.api_hash)
    parent_days = {}
    await client.connect()
    try:
        entity = await client.get_input_entity(int(f"-100{group_id}"))
        for parent_id in parents:
            parent = await client.get_messages(entity, ids=parent_id)
            if parent:
                parent_days[parent_id] = local_time({"date": parent.date.isoformat()}).date()
    finally:
        await client.disconnect()
    context_by_day = {}
    for day in set(parent_days.values()):
        context_by_day[day] = [m for m in await fetch_live(day, group_id=group_id) if not excluded_sender(m)]
    for parent_id, report_ids in parents.items():
        candidates = []
        for context in context_by_day.get(parent_days.get(parent_id), []):
            geo = context.get("location_information") or {}
            lat, lon = geo.get("latitude"), geo.get("longitude")
            if context.get("reply_to_message_id") == parent_id and lat is not None and lon is not None:
                candidates.append((context, (lat, lon)))
        if not candidates:
            continue
        # The latest valid location reply on the referenced report is the
        # most recent explicit location attached to that report thread.
        context, pair = max(candidates, key=lambda item: local_time(item[0]))
        pid = context["id"]
        pins[pid] = pair
        by_id[pid] = context
        topics[pid] = (context.get("topic_id"), context.get("topic_title", ""))
        for cid in report_ids:
            linked[pid] = cid


async def track_locations(group_id, start, end, output, boundary=BOUNDARY, *, block_snapshot=None):
    if group_id not in (GROUP_ID, POSM_ID) or start > end:
        raise ValueError("Invalid tracking group or date range.")
    resolver = CommuneResolver(boundary)
    if not resolver.available:
        raise ValueError(f"No commune polygons in {boundary}")
    lookup = load_engagement_priority()
    engagement = group_id == GROUP_ID
    project = GROUP_NAME if engagement else "CMFB POSM Support Critical Location"
    messages = sorted((m for m in await fetch_live(start, end_day=end, group_id=group_id)
                       if not excluded_sender(m)
                       and (engagement or not any(
                           " ".join(str(m.get(key) or "").casefold().split()) == "soriya chan"
                           for key in ("from", "forwarded_from")
                       ))), key=lambda m: m["id"])
    if len({message["id"] for message in messages}) != len(messages):
        raise ValueError("Telegram returned repeated message IDs for the selected period.")
    by_id = {m["id"]: m for m in messages}
    topics = {m["id"]: (m.get("topic_id"), m.get("topic_title", "")) for m in messages}
    pins, captions, albums = {}, {}, defaultdict(list)
    for m in messages:
        mid = m["id"]
        geo = m.get("location_information") or {}
        lat, lon = geo.get("latitude"), geo.get("longitude")
        if lat is None and re.search(r"(?:maps\.|google\.[^/]+/maps|geo:)", m["text"], re.I):
            lat, lon = extract_coordinates_from_text(m["text"])
        if lat is not None and lon is not None:
            pins[mid] = (lat, lon)
        if not engagement and m["text"]:
            fields, _, _ = _extract_fields(m["text"])
            if fields.get("outlet_name") or fields.get("posm"):
                captions[mid] = fields
                if m.get("album_id"):
                    albums[m["album_id"]].append(mid)

    linked = {}
    used = set()
    for pid in pins:
        parent = by_id[pid].get("reply_to_message_id")
        candidates = albums.get(by_id.get(parent, {}).get("album_id"), [])
        target = pid if pid in captions else parent if parent in captions else candidates[0] if len(candidates) == 1 else None
        if target is not None and target not in used:
            linked[pid] = target
            used.add(target)
    # Pair dense report/pin threads with a global nearest-first one-to-one
    # match. Requiring each candidate to be locally unique drops normal bursts
    # where several reports and pins arrive within seconds of one another.
    pairs = []
    for pid in pins.keys() - linked.keys():
        pin = by_id[pid]
        for cid in captions.keys() - used:
            caption = by_id[cid]
            seconds = abs((local_time(pin)-local_time(caption)).total_seconds())
            if (telegram_sender_id(pin) and location_sender_key(pin) == location_sender_key(caption)
                    and topics[pid][0] == topics[cid][0] and seconds <= 900):
                pairs.append((seconds, pid, cid))
    matched_pins, matched_captions = set(linked), set(used)
    for _, pid, cid in sorted(pairs):
        if pid not in matched_pins and cid not in matched_captions:
            linked[pid] = cid
            matched_pins.add(pid)
            matched_captions.add(cid)

    await link_parent_reply_locations(group_id, captions, messages, by_id, pins, linked, topics)
    recovered_seed = {}
    cache_folder = "engagement_photo_gps" if engagement else "posm_photo_gps"
    photo_cache = BOUNDARY.parent.parent / "data" / cache_folder / f"{start}_{end}.json"
    updated_path = Path(output).with_name(f"{Path(output).stem}_updated{Path(output).suffix}")
    cache_path = updated_path if updated_path.exists() else Path(output)
    if photo_cache.is_file():
        try:
            recovered_seed = {int(mid): (int(photo_id), tuple(map(float, pair)))
                              for mid, (photo_id, pair) in json.loads(photo_cache.read_text(encoding="utf-8")).items()}
        except (OSError, ValueError, TypeError, AttributeError):
            recovered_seed = {}
    elif cache_path.exists():
        try:
            with cache_path.open("rb") as handle:
                cached_book = load_workbook(handle, read_only=True, data_only=True)
                try:
                    if "Photo GPS" in cached_book.sheetnames:
                        for row in cached_book["Photo GPS"].iter_rows(min_row=2, values_only=True):
                            if row[0] is not None and row[2] is not None and row[3] is not None and row[4] is not None and row[6] == "Coordinates read from photo":
                                recovered_seed[int(row[0])] = (int(row[2]), (float(row[3]), float(row[4])))
                finally:
                    cached_book.close()
        except (OSError, ValueError, TypeError):
            recovered_seed = {}
    recovered = await recover_photo_locations(group_id, messages, captions, pins, linked, resolver, recovered_seed)
    if recovered or photo_cache.exists():
        photo_cache.parent.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=photo_cache.parent) as tmp:
            staged_cache = Path(tmp) / photo_cache.name
            staged_cache.write_text(json.dumps(recovered), encoding="utf-8")
            staged_cache.replace(photo_cache)
    reports, details = {}, []
    pin_by_caption = {cid: pid for pid, cid in linked.items()}
    for mid in sorted(captions.keys() | recovered.keys() | (pins.keys() - linked.keys())):
        m = by_id[mid]
        pid = pin_by_caption.get(mid, mid)
        lat, lon = pins.get(pid, recovered.get(mid, (None, (None, None)))[1])
        place = resolver.resolve(lat, lon) if lat is not None else None
        code = place.code if place else ""
        if code and (lat is None or lon is None):
            raise ValueError(f"GPS resolution returned a commune without coordinates for Telegram message {mid}.")
        entry = lookup.priority_for_code(code)
        geo = lookup.pin_geography.communes.get(code)
        sender = m.get("forwarded_from") or m.get("from") or ""
        region, dealer = infer_region_dealer(m["text"], topics[mid][1], sender)
        fields = captions.get(mid, {})
        product, amount = posm_amount(fields.get("posm", ""))
        timestamp = local_time(m).replace(tzinfo=None)
        report = CriticalLocationReport(region=region, dealer=dealer, sender=sender, telegram_id=author_id(m),
            message_date=str(timestamp), message_id=mid, topic_name=topics[mid][1], raw_text=m["text"],
            latitude=lat, longitude=lon, com_code=code, outlet_name=fields.get("outlet_name", ""),
            phone=fields.get("phone", ""), posm=product, commune=geo.commune if geo else "",
            district=geo.district if geo else "", province=geo.province if geo else "",
            grade_commune=entry.grade if entry else "", priority_status=entry.status if entry else "Priority pending" if code else "")
        reports[mid] = report
        common = [timestamp, region, dealer]
        extra = [] if engagement else [m["text"], report.outlet_name, report.phone, product, amount]
        details.append((mid, [len(details)+1, sender, *([report.telegram_id] if engagement else []),
                              *common, *extra, lat, lon, code or None]))
    assert set(pins) == (set(pins) & reports.keys()) | linked.keys()
    duplicate_of = {}
    if not engagement:
        seen = defaultdict(list)
        for mid, report in sorted(reports.items(), key=lambda item: item[1].message_date):
            phone = re.sub(r"\D", "", report.phone or "")
            normalize = lambda value: re.sub(r"\s+", " ", str(value or "")).strip().casefold()
            signature = (report.dealer, normalize(report.sender), phone, normalize(report.outlet_name),
                         normalize(report.posm), normalize(report.raw_text))
            stamp = local_time(by_id[mid])
            canonical_id = next((prior_id for prior_id, prior_stamp in reversed(seen[signature])
                                 if (stamp-prior_stamp).total_seconds() <= 600
                                 and (phone.strip("0") or report.outlet_name)
                                 and (not reports[prior_id].has_gps or not report.has_gps
                                      or (reports[prior_id].latitude, reports[prior_id].longitude)
                                      == (report.latitude, report.longitude))), None)
            if canonical_id is None:
                seen[signature].append((mid, stamp))
                continue
            duplicate_of[mid] = canonical_id
            kept, repeated = reports[canonical_id], report
            if not kept.has_gps and repeated.has_gps:
                for attr in ("latitude", "longitude", "com_code", "commune", "district", "province",
                             "priority_status", "grade_commune"):
                    setattr(kept, attr, getattr(repeated, attr))
                for detail_mid, row in details:
                    if detail_mid == canonical_id:
                        row[-3:] = [kept.latitude, kept.longitude, kept.com_code or None]
                        break
        for mid, canonical_id in duplicate_of.items():
            reports.pop(mid, None)
            captions[mid] = canonical_id
        linked = {pid: duplicate_of.get(cid, cid) for pid, cid in linked.items()}
        details = [(mid, row) for mid, row in details if mid not in duplicate_of]
    for number, (_, row) in enumerate(details, start=1):
        row[0] = number
    detail_values = [row for _, row in details]
    summary_reports = None if engagement else [
        replace(report, posm="Parasol") for report in reports.values() if parasol_usage(report) is not None
    ]
    blocks = []
    if engagement:
        for message in messages:
            mid = message["id"]
            if not message.get("location_information") or mid not in pins:
                continue
            report = reports.get(linked.get(mid, mid))
            if report:
                region, dealer = report.region, report.dealer
            else:
                sender = message.get("forwarded_from") or message.get("from") or ""
                region, dealer = infer_region_dealer(message["text"], topics[mid][1], sender)
            place = resolver.resolve(*pins[mid])
            code = place.code if place else ""
            geography = lookup.pin_geography.communes.get(code)
            blocks.append(LocationBlock(
                region or "Unassigned", dealer or "Unassigned",
                geography.province if geography else "", geography.district if geography else "",
                geography.commune if geography else "", code,
            ))
    source_duplicate_map = dict(duplicate_of)
    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=output.parent) as tmp:
        staged = Path(tmp) / output.name
        write_workbook(staged, start, messages, topics, reports, pins, linked, source_duplicate_map, lookup=lookup,
                       project_name=project, group_id=group_id, summary_reports=summary_reports)
        book = load_workbook(staged)
        del book["Commune Coverage"]  # The shared writer puts the commune master here.
        del book["Source Messages"]
        sheet = book.create_sheet("Commune Coverage", 1)
        sheet.append(ENG_HEADERS if engagement else POSM_HEADERS)
        for values in detail_values:
            append_text_row(sheet, values)
        style_table(sheet, [10, 26, 20, 22, 15, 16, 16, 16, 15] if engagement else
                    [10, 26, 22, 13, 14, 55, 28, 19, 22, 12, 17, 17, 15])
        add_activity_sheets(book, reports.values(), start, end, engagement=engagement, blocks=blocks)
        book.worksheets[0]["A3"] = f"DATE: From {start:%d/%m/%Y} ==> {end:%d/%m/%Y}"
        finalize_location_layout(book)
        if engagement:
            add_block_totals(book, blocks)
        book.active = sheet
        book.save(staged)
        book.close()
        try:
            staged.replace(output)
        except PermissionError:
            # Excel commonly holds the active export open; preserve it and
            # publish the refreshed result beside it for review.
            fallback = output.with_name(f"{output.stem}_updated{output.suffix}")
            staged.replace(fallback)
            output = fallback
    if block_snapshot is not None:
        block_snapshot.parent.mkdir(parents=True, exist_ok=True)
        digest = sha256(output.read_bytes()).hexdigest()
        archived = block_snapshot.parent / f"{block_snapshot.stem}_{digest}.xlsx"
        with TemporaryDirectory(dir=block_snapshot.parent) as tmp:
            if not archived.exists():
                staged_workbook = Path(tmp) / archived.name
                copyfile(output, staged_workbook)
                staged_workbook.replace(archived)
            staged_snapshot = Path(tmp) / block_snapshot.name
            staged_snapshot.write_text(json.dumps({
                "workbook": output.name, "archive": archived.name, "sha256": digest,
                "group_id": group_id, "start": start.isoformat(), "end": end.isoformat(),
                "coverage_rows": len(detail_values), "source_messages": len(messages),
                "gps_posts": len(pins), "duplicates": len(duplicate_of),
                "coverage_message_ids": [mid for mid, _ in details],
                "pin_message_ids": sorted(pins),
                "duplicate_of": duplicate_of,
                "parasol_units": (None if engagement else
                                  sum(usage[0] for report in reports.values()
                                      if (usage := parasol_usage(report)) is not None)),
                "blocks": [asdict(block) for block in blocks],
            }, ensure_ascii=False), encoding="utf-8")
            staged_snapshot.replace(block_snapshot)
    print(f"{project}: {len(messages)} messages, {len(pins)} GPS posts, {len(detail_values)} coverage rows, {len(duplicate_of)} duplicate outlet report(s) removed. {output}")
    return output

def location_cli(group_id):
    import argparse
    import asyncio

    parser = argparse.ArgumentParser(description="Fetch live location tracking from Telegram.")
    parser.add_argument("--live-locations", action="store_true")
    dates = parser.add_mutually_exclusive_group(required=True)
    dates.add_argument("--date", help="Single date (YYYY-MM-DD)")
    dates.add_argument("--from-date", help="Inclusive start (YYYY-MM-DD)")
    parser.add_argument("--to-date", help="Inclusive end (YYYY-MM-DD)")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--boundary", type=Path, default=BOUNDARY)
    parser.add_argument("--block-snapshot", type=Path)
    args = parser.parse_args()
    if bool(args.from_date) != bool(args.to_date):
        parser.error("Supply --from-date and --to-date together.")
    start, end = date_window("single_day" if args.date else "range", args.date, args.from_date, args.to_date)
    prefix = "Engagement_Project" if group_id == GROUP_ID else "CMFB_POSM_Critical_Location"
    period = str(start) if start == end else f"{start}_to_{end}"
    output = args.output or Path("exports") / f"{prefix}_{period}_live.xlsx"
    asyncio.run(track_locations(group_id, start, end, output, args.boundary, block_snapshot=args.block_snapshot))
