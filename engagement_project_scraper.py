"""Track one local day of Engagement Project using live Telegram or a Desktop export."""

import argparse
import asyncio
import json
import re
from collections import Counter, defaultdict
from copy import copy
from datetime import date, datetime, time, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

from banner_tracker.commune_priority import CommunePriorityLookup, _clean_place_name
from banner_tracker.pin_geography import default_pin_geography
from banner_tracker.critical_location_exporter import (
    EXPECTED_DEALERS,
    SOFT_YELLOW_FILL,
    _populate_deployed_sheet,
    _populate_region_sheet,
    _populate_summary_sheet,
    _populate_union_sheet,
    build_union_commune_rows,
)
from banner_tracker.critical_location_parser import (
    DEALER_TO_REGION,
    CriticalLocationReport,
    _clean_json_telegram_id,
    _extract_json_text,
    _location_from_json_msg,
    extract_coordinates_from_text,
    infer_region_dealer,
    parse_critical_location_report,
)
from banner_tracker.settings import Settings
from banner_tracker.location_report_layout import finalize_location_layout
from critical_location_scraper import (
    _extract_geo, _fetch_all_forum_topics, _format_entity_name, _has_media,
)

GROUP_ID = 5612876954
GROUP_NAME = "Engagement Project"
LOCAL_TZ = ZoneInfo("Asia/Phnom_Penh")
PRIORITIES = ("First Priority", "Second Priority", "Normal")
COMPACT_DEALER = re.compile(r"\b(R[1-8])\s*[-._]?\s*([A-Z]{2,4}\d{1,2})\b", re.I)
ENGAGEMENT_CAPTION = re.compile(
    r"(?im)^\s*(?:[\W_]*locations?\s*[:：]|(?:consumer\s+|team\s+)?engagement\b)"
    r"|\bengagement activity\b|build relationship and engagement|វង់ទី"
)
KHMER_LOCATION = re.compile(r"(?:ភូមិ|ឃុំ|សង្កាត់).+(?:ស្រុក|ខេត្ត|ក្រុង|ខណ្ឌ)", re.S)
DISTRICT_FIELD = re.compile(r"(?im)^\s*district\s*[:៖]\s*([^\n]+)")
ACTIVITY_DATE = re.compile(r"(?im)^\s*dealer\s*[:៖]?\s*[A-Z]+\d+\s+(\d{1,2}[./-]\d{1,2}[./-]\d{4})\s*$")
PRIORITY_FILE = Path("D:/Plan_SO/Commune Priority1.xlsx")
LOCATION_FILE = Path("D:/Bot/SO_Alert_Bot_dashbaord/data/Location_All.xlsx")


def load_engagement_priority(priority_file=PRIORITY_FILE, location_file=LOCATION_FILE):
    root = Path(__file__).resolve().parent
    priority_path = Path(priority_file)
    if not priority_path.is_file():
        fallback_priority = root / "reference" / "Commune_Priority.xlsx"
        if fallback_priority.is_file():
            priority_path = fallback_priority
        else:
            raise FileNotFoundError(f"Commune priority workbook not found: {priority_path}")
    location_path = Path(location_file)
    if not location_path.is_file():
        fallback_location = root / "reference" / "Location_All.xlsx"
        if fallback_location.is_file():
            location_path = fallback_location
        else:
            raise FileNotFoundError(f"Location reference workbook not found: {location_path}")
    return CommunePriorityLookup(
        priority_path, location_path, default_pin_geography(root, location_path),
    )


def named_district(text, lookup, district_names):
    field = DISTRICT_FIELD.search(text)
    if field:
        return district_names.get(_clean_place_name(field.group(1)))
    # Phnom Penh district spelling used in the CA4 field caption.
    if re.search(r"(?:ខណ្ឌ)?ពោធិ៍?សែនជ័យ", text):
        entry = lookup.priority_for_code(120901)
        if entry:
            return entry.province_name, entry.district_name
    return None


def district_reference(lookup):
    names = defaultdict(set)
    by_code = {entry.com_code[:-2]: (entry.province_name, entry.district_name)
               for entry in lookup.priority_by_code.values() if entry.district_name}
    with_location = load_workbook(
        lookup.location_xlsx, read_only=True, data_only=True,
    )
    try:
        for row in with_location.active.iter_rows(min_row=2, values_only=True):
            district = by_code.get(str(row[4] or ""))
            if district:
                for name in (row[5], row[6], district[1]):
                    if name:
                        names[_clean_place_name(name)].add(district)
    finally:
        with_location.close()
    return {name: next(iter(places)) for name, places in names.items() if len(places) == 1}


def explicit_commune(text, lookup):
    aliases = {
        "teuk chuor commune": "10408",
        "សង្កាត់បិតត្រាំង": "180602",
    }
    for name, code in aliases.items():
        if name.casefold() in text.casefold():
            return lookup.priority_for_code(code)
    return None


def local_time(message):
    if message.get("date_unixtime"):
        return datetime.fromtimestamp(int(message["date_unixtime"]), LOCAL_TZ)
    timestamp = datetime.fromisoformat(message["date"])
    return timestamp.replace(tzinfo=LOCAL_TZ) if timestamp.tzinfo is None else timestamp.astimezone(LOCAL_TZ)


def resolve_topic(message, by_id):
    if message.get("topic_title"):
        return message.get("topic_id"), message["topic_title"]
    current = message.get("topic_id") or message.get("reply_to_message_id")
    visited = set()
    while current and current not in visited:
        visited.add(current)
        parent = by_id.get(current)
        if not parent or parent.get("action") == "topic_created":
            return current, (parent or {}).get("title", "")
        current = parent.get("topic_id") or parent.get("reply_to_message_id") or current
    return current, ""


def author(message):
    return str(
        message.get("forwarded_from_id") or message.get("forwarded_from")
        or message.get("from_id") or message.get("from") or ""
    )


def media_kind(message):
    return message.get("media_type") or (
        "photo" if message.get("photo") else "attachment" if message.get("file") else ""
    )


def message_link(mid, group_id=GROUP_ID):
    return f"https://t.me/c/{group_id}/{mid}"


def build_reports(messages, day, lookup):
    by_id = {message["id"]: message for message in messages}
    selected = sorted(
        (m for m in messages if m.get("date") and local_time(m).date() == day),
        key=lambda m: (local_time(m), m["id"]),
    )
    topics = {m["id"]: resolve_topic(m, by_id) for m in selected}
    captions = {}
    pins = {}
    last_caption = {}
    linked_pins = {}
    reports = {}
    for message in selected:
        if message.get("type") != "message":
            continue
        mid = message["id"]
        topic_id, topic = topics[mid]
        sender = message.get("forwarded_from") or message.get("from") or ""
        text = _extract_json_text(message.get("text"))
        coords = _location_from_json_msg(message)
        if coords[0] is None or coords[1] is None:
            coords = extract_coordinates_from_text(text)
        if coords[0] is not None and coords[1] is not None:
            pins[mid] = coords
        reported_date = ACTIVITY_DATE.search(text)
        if text.lstrip().casefold().startswith("engagement project guideline"):
            continue
        if reported_date:
            activity_day, activity_month, activity_year = map(int, re.split(r"[./-]", reported_date[1]))
            if (activity_year, activity_month, activity_day) != (day.year, day.month, day.day):
                continue
        has_media = media_kind(message) in {"photo", "video_file", "animation"}
        link = message_link(mid)
        fields = dict(
            topic_name=topic, sender_name=sender,
            telegram_id=_clean_json_telegram_id(message.get("forwarded_from_id") or message.get("from_id")),
            message_date=local_time(message).strftime("%Y-%m-%d %H:%M:%S"),
            message_id=mid, image_url=link if has_media else "",
        )
        report = parse_critical_location_report(text, priority_lookup=lookup, **fields)
        explicit_dealer = COMPACT_DEALER.search(text)
        if report is None and text.strip() and (
            ENGAGEMENT_CAPTION.search(text)
            or (has_media and (explicit_dealer or KHMER_LOCATION.search(text)))
        ):
            region, dealer = infer_region_dealer(text, topic, sender)
            report = CriticalLocationReport(
                region=region, dealer=dealer, sender=sender, raw_text=text,
                program="Consumer Engagement", outlet_type="Engagement",
                **{k: v for k, v in fields.items() if k != "sender_name"},
            )
        if report is not None:
            if explicit_dealer and not report.dealer:
                region, dealer = (part.upper() for part in explicit_dealer.groups())
                report.region, report.dealer = DEALER_TO_REGION.get(dealer, region), dealer
            reports[mid] = report
            captions[mid] = mid
            if author(message):
                last_caption[(topic_id, author(message))] = mid
        elif has_media and not text.strip() and author(message):
            previous = last_caption.get((topic_id, author(message)))
            if previous and local_time(message) - local_time(by_id[previous]) <= timedelta(minutes=2):
                captions[mid] = previous

    def direct_target(mid):
        return mid if mid in reports else captions.get(by_id[mid].get("reply_to_message_id"))

    for mid in sorted(pins, key=lambda mid: direct_target(mid) is None):
        coords = pins[mid]
        message = by_id[mid]
        target = direct_target(mid)
        if target is None and author(message):
            candidates = [
                report_id for report_id in reports
                if report_id < mid and report_id not in linked_pins.values()
                and author(by_id[report_id]) == author(message)
                and topics[report_id][0] == topics[mid][0]
                and timedelta(0) <= local_time(message) - local_time(by_id[report_id]) <= timedelta(minutes=2)
            ]
            target = candidates[-1] if len(candidates) == 1 else None
        if target is None or (target != mid and target in pins):
            continue
        if target in linked_pins.values():
            continue
        linked_pins[mid] = target
        reports[target].latitude, reports[target].longitude = coords

    district_names = district_reference(lookup)
    for mid, report in reports.items():
        resolved = lookup.resolve_pin(
            report.latitude, report.longitude, dealer=report.dealer,
            location_text=report.raw_text,
        )
        entry = lookup.priority_for_code(resolved.com_code) or lookup.priority_for_code(report.com_code)
        if not report.has_gps:
            entry = explicit_commune(report.raw_text, lookup) or entry
        if entry:
            report.com_code, report.commune = entry.com_code, entry.commune_name
            report.district, report.province = entry.district_name, entry.province_name
            report.priority_status, report.grade_commune = entry.status, entry.grade
        elif resolved.commune or resolved.com_code:
            report.com_code, report.commune = resolved.com_code, resolved.commune
            report.district, report.province = resolved.district, resolved.province
            report.priority_status, report.grade_commune = "Priority pending", ""
        else:
            district = named_district(report.raw_text, lookup, district_names)
            if district:
                report.province, report.district = district
        if mid in pins and mid not in linked_pins:
            linked_pins[mid] = mid
        if report.image_url:
            report.has_status = "Yes"
    return selected, topics, reports, pins, linked_pins, captions


def append_text_row(sheet, values):
    sheet.append([
        ILLEGAL_CHARACTERS_RE.sub("", value) if isinstance(value, str) else value
        for value in values
    ])
    for cell, value in zip(sheet[sheet.max_row], values):
        if isinstance(value, str):
            cell.data_type = "s"


def style_table(sheet, widths):
    for column, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="17365D")
        cell.font = Font(bold=True, color="FFFFFF")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions


def format_district_summary(sheet, regional_summary, day, *, project_name=GROUP_NAME):
    """Match the Critical Location district layout and keep values-only metrics."""
    rows = list(sheet.iter_rows(min_row=2, max_col=7, values_only=True))
    sheet.delete_rows(1, sheet.max_row)
    sheet.append([f"{project_name} — District Summary (R1–R8)"])
    sheet.append([f"{day:%B} {day.day}, {day.year}"])
    sheet.append([
        "Province", "District", "Commune", *PRIORITIES, "Total Reports",
        "% First Priority", "% Second Priority", "% Normal",
    ])
    for row in rows:
        commune_count = row[2]
        sheet.append([*row, *(count / commune_count if commune_count else 0 for count in row[3:6])])

    sheet.merge_cells("A1:J1")
    sheet["A1"]._style = copy(regional_summary["A1"]._style)
    sheet["A2"].font = copy(regional_summary["A4"].font)
    sheet.row_dimensions[1].height = 28
    sheet.row_dimensions[3].height = 30
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.tabColor = "00B0F0"
    sheet.freeze_panes = "C4"
    sheet.auto_filter.ref = f"A3:J{sheet.max_row - 1}"
    regional_columns = (1, 1, 2, 3, 4, 5, 6, 9, 10, 11)
    widths = (23, 26, 18, 17, 19, 14, 17, 20, 21, 16)
    for column, (source_column, width) in enumerate(zip(regional_columns, widths), 1):
        sheet.column_dimensions[get_column_letter(column)].width = width
        for row in range(3, sheet.max_row + 1):
            style_row = 3 if row == 3 else regional_summary.max_row if row == sheet.max_row else 4
            sheet.cell(row, column)._style = copy(regional_summary.cell(style_row, source_column)._style)
            if 4 <= row < sheet.max_row and column <= 3:
                cell = sheet.cell(row, column)
                cell.font = copy(regional_summary["A4"].font)
                if column == 3:
                    cell.fill = copy(SOFT_YELLOW_FILL)
    sheet.merge_cells(start_row=sheet.max_row, start_column=1, end_row=sheet.max_row, end_column=2)


def add_geography_coverage(sheet, regional_summary, day, reports, union, lookup, *, project_name=GROUP_NAME):
    """Show the full geography master alongside daily tracking totals."""
    location_file = lookup.location_xlsx
    sheet.parent.properties.description = f"Location reference: {location_file}"
    master = load_workbook(location_file, read_only=True, data_only=True)
    try:
        locations = [row for row in master.active.iter_rows(min_row=2, values_only=True) if row[0]]
    finally:
        master.close()
    district_by_code = {
        entry.com_code[:-2]: (entry.province_name, entry.district_name)
        for entry in lookup.priority_by_code.values()
    }
    by_code = {}
    catalog = Counter()
    for row in locations:
        code = str(row[0])
        place = district_by_code.get(str(row[4]), (row[2], row[5]))
        entry = lookup.priority_for_code(code)
        by_code[code] = (place, str(row[4]), entry.commune_name if entry else row[8], entry)
        catalog[place] += 1

    places = defaultdict(Counter)
    visited = defaultdict(set)
    report_counts = Counter()
    dealer_counts = Counter()
    for report in reports:
        record = by_code.get(str(report.com_code))
        place = record[0] if record else (report.province or "", report.district or "")
        places[place]["Reports"] += 1
        if record:
            visited[place].add(str(report.com_code))
            report_counts[str(report.com_code)] += 1
    for row in union:
        code = str(row["com_code"])
        record = by_code.get(code)
        place = record[0] if record else (row["province"] or "", row["district"] or "")
        places[place][row["priority_status"]] += 1
        if record:
            dealer_counts[code] += 1
    sheet.append(["Province", "District", "Unique Dealer–Commune Pairs", *PRIORITIES, "Total Reports"])
    ordered = sorted(catalog.keys() | places.keys(), key=lambda place: (place not in catalog, place))
    for province, name in ordered:
        counts = places[province, name]
        sheet.append([
            province or "Needs location review", name or "Needs location review",
            sum(counts.values()) - counts["Reports"],
            *(counts[p] for p in PRIORITIES), counts["Reports"],
        ])
    totals = sum(places.values(), Counter())
    sheet.append(["GRAND TOTAL", None, len(union), *(totals[p] for p in PRIORITIES), len(reports)])
    format_district_summary(sheet, regional_summary, day, project_name=project_name)
    sheet["C3"] = "Dealer–Commune Pairs"
    sheet["K3"] = "Reference Communes"
    sheet["L3"] = "Distinct Communes Visited"
    sheet.column_dimensions["K"].width = 23
    sheet.column_dimensions["L"].width = 23
    for i, place in enumerate(ordered, start=4):
        sheet.cell(i, 11, catalog[place])
        sheet.cell(i, 12, len(visited[place]))
    sheet.cell(sheet.max_row, 11, len(by_code))
    sheet.cell(sheet.max_row, 12, sum(map(len, visited.values())))
    for row in range(3, sheet.max_row + 1):
        for column in (11, 12):
            sheet.cell(row, column)._style = copy(sheet.cell(row, 3)._style)
    sheet.auto_filter.ref = f"A3:L{sheet.max_row - 1}"
    sheet.merge_cells("A2:L2")
    pending = sum(entry is None for _, _, _, entry in by_code.values())
    sheet["A2"] = (
        f"{sheet['A2'].value} | {len(catalog)} reference districts | "
        f"{len(by_code):,} reference communes | {pending} priority tiers pending"
    )

    coverage = sheet.parent.create_sheet("Commune Coverage", sheet.parent.index(sheet) + 1)
    coverage.append([
        "Province", "District", "District Code", "Commune", "Commune Code", "Priority Status",
        "Grade", "Dealer–Commune Pairs", "Total Reports",
    ])
    for code, (place, district_code, name, entry) in sorted(
        by_code.items(), key=lambda item: (item[1][0], item[1][2], item[0]),
    ):
        coverage.append([
            *place, district_code, name, code, entry.status if entry else "Priority pending",
            entry.grade if entry else None, dealer_counts[code], report_counts[code],
        ])
    style_table(coverage, [23, 24, 15, 25, 16, 19, 10, 23, 17])


def set_summary_values(summary, region, region_map, reports, union):
    priorities = Counter((row["dealer"], row["priority_status"]) for row in union)
    commune_counts = Counter(row["dealer"] for row in union)
    report_counts = Counter(report.dealer for report in reports)
    gps_counts = Counter(report.dealer for report in reports if report.has_gps)
    senders_by_dealer = defaultdict(set)
    all_senders = set()
    for report in reports:
        sender = str(report.sender or "").strip().casefold()
        if sender and report.dealer:
            senders_by_dealer[report.dealer].add(sender)
            all_senders.add(sender)
    region_totals = {}
    subtotal = [0] * 8
    region_senders = set()
    for row in range(5, summary.max_row + 1):
        dealer = summary.cell(row, 2).value
        if dealer:
            breakdown = [priorities[dealer, priority] for priority in PRIORITIES]
            count, gps = report_counts[dealer], gps_counts[dealer]
            metrics = [commune_counts[dealer], *breakdown, count, len(senders_by_dealer[dealer]), gps, count - gps]
            subtotal = [a + b for a, b in zip(subtotal, metrics)]
            region_senders.update(senders_by_dealer[dealer])
        elif summary.cell(row, 1).value == "GRAND TOTAL":
            metrics = [sum(values) for values in zip(*region_totals.values())]
            metrics[5] = len(all_senders)
        else:
            metrics = subtotal.copy()
            metrics[5] = len(region_senders)
            region_totals[row] = metrics
            subtotal = [0] * 8
            region_senders = set()
        for column, value in enumerate([*metrics, metrics[1] / metrics[0] if metrics[0] else 0], 3):
            summary.cell(row, column, value)
    grand_total = metrics
    for row in range(4, region.max_row + 1):
        name = region.cell(row, 1).value
        values = grand_total if name == "GRAND TOTAL" else region_totals[region_map[name]]
        ratios = [value / values[0] if values[0] else 0 for value in values[1:4]]
        region_values = [values[0], *values[1:5], values[6], values[7]]
        for column, value in enumerate([*region_values, *ratios], 2):
            region.cell(row, column, value)


def write_workbook(
    output, day, selected, topics, reports, pins, linked_pins, captions, *,
    lookup=None, project_name=GROUP_NAME, group_id=GROUP_ID, summary_reports=None,
):
    report_rows = list(reports.values())
    counted_reports = report_rows if summary_reports is None else list(summary_reports)
    dealers_by_region = {region: list(dealers) for region, dealers in EXPECTED_DEALERS.items()}
    for report in report_rows:
        if not report.dealer:
            report.dealer = "Unassigned"
            report.region = "Unassigned"
    for report in counted_reports:
        if not report.dealer:
            report.dealer = "Unassigned"
            report.region = "Unassigned"
        dealers = dealers_by_region.setdefault(report.region or "Unassigned", [])
        if report.dealer not in dealers:
            dealers.append(report.dealer)
    union = build_union_commune_rows(counted_reports)
    book = Workbook()
    summary = book.active
    summary.title = "Critical Location (R1-R8)"
    district = book.create_sheet("Summary By District")
    region = book.create_sheet("Summary by Region")
    communes = book.create_sheet("Unique_Communes")
    deployed = book.create_sheet("Deployed_Telegram")
    messages = book.create_sheet("Source Messages")
    date_label = day.strftime("%d/%m/%Y")
    sender_names_by_dealer = defaultdict(set)
    for report in counted_reports:
        if report.dealer and str(report.sender or "").strip():
            sender_names_by_dealer[report.dealer].add(str(report.sender).strip().casefold())
    region_map = _populate_summary_sheet(
        summary, len(union), len(counted_reports), report_date_from=date_label, report_date_to=date_label,
        dealers_by_region=dealers_by_region, sender_names_by_dealer=sender_names_by_dealer,
    )
    _populate_region_sheet(region, region_map)
    _populate_union_sheet(communes, union)
    _populate_deployed_sheet(deployed, report_rows)
    set_summary_values(summary, region, region_map, counted_reports, union)
    communes["H1"] = sum(bool(row["com_code"]) for row in union)
    deployed["B1"] = sum(bool(report.region) for report in report_rows)
    deployed["D1"] = sum(bool(report.priority_status) for report in report_rows)
    for sheet in (communes, deployed):
        for row in sheet.iter_rows(min_row=3):
            for cell in row:
                if cell.data_type == "f":
                    cell.data_type = "s"
    item_label = "Parasol " if summary_reports is not None else ""
    summary["A2"] = f"{project_name} — {item_label}Commune Visit Priority Summary"
    region["A1"] = f"{project_name} — {item_label}Regional Summary (R1–R8)"
    add_geography_coverage(
        district, region, day, counted_reports, union, lookup or load_engagement_priority(),
        project_name=project_name,
    )
    messages.append([
        "Message ID", "Posted (Phnom Penh)", "Type", "Topic ID", "Topic", "Sender", "Forwarded From",
        "Reply To", "Media", "Latitude", "Longitude", "Report Message ID", "Text", "Open in Telegram",
        "Tracking Status",
    ])
    for message in selected:
        mid = message["id"]
        topic_id, topic = topics[mid]
        linked_report = linked_pins.get(mid) or captions.get(mid)
        if mid in reports:
            status = "Report"
        elif project_name == "CMFB POSM Support Critical Location" and mid in captions and captions[mid] != mid:
            status = f"Duplicate outlet report (kept {captions[mid]})"
        elif linked_report:
            status = "Linked GPS" if mid in pins else "Linked media"
        else:
            status = "Unlinked GPS" if mid in pins else "Source only"
        append_text_row(messages, [
            mid, local_time(message).strftime("%Y-%m-%d %H:%M:%S"), message.get("type"),
            topic_id, topic, message.get("from"), message.get("forwarded_from"),
            message.get("reply_to_message_id"), media_kind(message),
            *pins.get(mid, (None, None)), linked_report,
            _extract_json_text(message.get("text")), "Open message", status,
        ])
        messages.cell(messages.max_row, 14).hyperlink = message_link(mid, group_id)
    style_table(messages, [14, 23, 11, 12, 24, 24, 24, 12, 15, 13, 13, 20, 70, 20, 20])
    output.parent.mkdir(parents=True, exist_ok=True)
    finalize_location_layout(book)
    book.save(output)


async def fetch_live(day, *, end_day=None, group_id=GROUP_ID):
    from telethon import TelegramClient

    settings = Settings.load()
    client = TelegramClient(str(settings.session_path), settings.api_id, settings.api_hash)
    await client.connect()
    try:
        if not await client.is_user_authorized():
            raise RuntimeError("The configured Telegram session needs sign-in. Use --json-file for offline tracking.")
        dialog = next(
            (d for d in await client.get_dialogs() if getattr(d.entity, "id", None) == group_id),
            None,
        )
        if dialog is None:
            raise RuntimeError(f"Telegram group {group_id} is unavailable to the configured session.")
        topic_names = dict(await _fetch_all_forum_topics(client, dialog.entity)) if dialog.entity.forum else {}
        start = datetime.combine(day, time.min, LOCAL_TZ)
        end = datetime.combine((end_day or day) + timedelta(days=1), time.min, LOCAL_TZ)
        messages = []
        async for msg in client.iter_messages(dialog.entity, offset_date=end):
            if msg.date < start:
                break
            if msg.date >= end:
                continue
            reply = msg.reply_to
            topic_id = getattr(reply, "reply_to_top_id", None)
            if topic_id is None and getattr(reply, "forum_topic", False):
                topic_id = getattr(reply, "reply_to_msg_id", None)
            geo = _extract_geo(msg)
            forward = msg.forward
            messages.append({
                "id": msg.id, "date": msg.date.isoformat(),
                "album_id": msg.grouped_id,
                "type": "service" if msg.action else "message", "text": msg.message or "",
                "from_id": msg.sender_id, "from": _format_entity_name(msg.sender) if msg.sender else "",
                "forwarded_from": (getattr(forward, "from_name", None) or _format_entity_name(forward.sender))
                if forward else "",
                "forwarded_from_id": forward.sender_id if forward else None,
                "reply_to_message_id": getattr(reply, "reply_to_msg_id", None),
                "topic_id": topic_id, "topic_title": topic_names.get(topic_id, ""),
                "photo": bool(msg.photo), "file": bool(_has_media(msg)),
                "media_type": "video_file" if msg.video else "",
                "location_information": dict(zip(("latitude", "longitude"), geo)) if geo else {},
            })
        return messages
    finally:
        await client.disconnect()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--date", type=date.fromisoformat, required=True)
    parser.add_argument("--json-file", type=Path, help="Telegram Desktop export for Engagement Project")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--priority-file", type=Path, default=PRIORITY_FILE)
    parser.add_argument("--location-file", type=Path, default=LOCATION_FILE)
    args = parser.parse_args()
    if args.json_file:
        history = json.loads(args.json_file.read_text(encoding="utf-8-sig"))
        if str(history.get("id")) != str(GROUP_ID):
            parser.error("The JSON export must belong to Engagement Project.")
        messages = history["messages"]
    else:
        messages = asyncio.run(fetch_live(args.date))
    lookup = load_engagement_priority(args.priority_file, args.location_file)
    tracking = build_reports(messages, args.date, lookup)
    if not tracking[0]:
        parser.error(f"No messages found for {args.date} in {GROUP_NAME}.")
    output = args.output or Path(f"exports/Engagement_Project_{args.date}.xlsx")
    write_workbook(output, args.date, *tracking, lookup=lookup)
    print(f"{len(tracking[0])} source messages, {len(tracking[2])} report captions, "
          f"{len(tracking[4])} linked GPS messages -> {output}")


if __name__ == "__main__":
    import sys
    if "--live-locations" in sys.argv:
        from live_location_tracking import GROUP_ID, location_cli
        location_cli(GROUP_ID)
        raise SystemExit(0)
    main()
