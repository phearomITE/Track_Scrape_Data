"""Rebuild daily tracking from an accepted Excel extract and retain Telegram history."""

import argparse
import json
from collections import Counter, defaultdict
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

from banner_tracker.commune_priority import normalize_com_code
from banner_tracker.critical_location_parser import (
    CriticalLocationReport,
    parse_critical_location_report,
)
from engagement_project_scraper import (
    GROUP_ID,
    GROUP_NAME,
    LOCATION_FILE,
    PRIORITY_FILE,
    append_text_row,
    load_engagement_priority,
    local_time,
    resolve_topic,
    style_table,
    write_workbook,
)

POSM_ID = 4402111118
POSM_NAME = "CMFB POSM Support Critical Location"


def coordinates(lat, lon):
    return round(float(lat), 6), round(float(lon), 6)


def load_records(path, day, is_posm):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        row_iter = book.active.values
        headers = list(next(row_iter))
        required = {"Sender_Name", "Timestamp", "Region", "Dealer", "Latitude", "Longitude", "COM_CODE"}
        required |= {"Text", "Outlet Name", "Phone", "POSM", "Amount"} if is_posm else {"Telegram_ID"}
        if not required.issubset(headers):
            raise ValueError(f"Unexpected reference columns in {path.name}")
        rows = [row for row in row_iter if row[headers.index("Timestamp")] and
                str(row[headers.index("Timestamp")])[:10] == day.isoformat()]
    finally:
        book.close()
    if not rows:
        raise ValueError(f"No source records for {day} in {path.name}")
    return headers, rows


def match_pins(records, history):
    reference_groups = defaultdict(list)
    pin_groups = defaultdict(list)
    pins = {}
    for index, row in enumerate(records):
        if row["Latitude"] is not None and row["Longitude"] is not None:
            reference_groups[coordinates(row["Latitude"], row["Longitude"])].append(index)
    for message in history:
        location = message.get("location_information")
        if location and location.get("latitude") is not None and location.get("longitude") is not None:
            pair = (location["latitude"], location["longitude"])
            pins[message["id"]] = pair
            pin_groups[coordinates(*pair)].append(message)

    links = {}
    for key, indexes in reference_groups.items():
        messages = sorted(pin_groups[key], key=lambda m: (local_time(m), m["id"]))
        if len(indexes) != len(messages):
            continue
        if len(indexes) == 1:
            links[indexes[0]] = messages[0]["id"]
        elif messages:
            # Preserve every repeated-coordinate record and pair it in timestamp order.
            indexes = sorted(indexes, key=lambda i: (str(records[i]["Timestamp"]), i))
            for index, message in zip(indexes, messages, strict=True):
                links[index] = message["id"]
    return links, pins


def reconcile(reference, telegram, output, day, lookup):
    history = json.loads(telegram.read_text(encoding="utf-8-sig"))
    group_id = int(history["id"])
    if group_id not in (POSM_ID, GROUP_ID):
        raise ValueError("Select POSM Critical Location or Engagement Project history.")
    is_posm = group_id == POSM_ID
    project = POSM_NAME if is_posm else GROUP_NAME
    headers, rows = load_records(reference, day, is_posm)
    records = [dict(zip(headers, row)) for row in rows]
    by_id = {m["id"]: m for m in history["messages"]}
    selected = sorted(
        (m for m in by_id.values() if m.get("date") and local_time(m).date() == day),
        key=lambda m: (local_time(m), m["id"]),
    )
    topics = {m["id"]: resolve_topic(m, by_id) for m in selected}
    links, pins = match_pins(records, selected)
    reports = {}
    for index, row in enumerate(records):
        mid = links.get(index)
        raw = str(row.get("Text") or "")
        report = parse_critical_location_report(raw, priority_lookup=lookup) if raw else None
        report = report or CriticalLocationReport()
        report.region, report.dealer = str(row["Region"] or ""), str(row["Dealer"] or "")
        report.sender = str(row["Sender_Name"] or "")
        report.telegram_id = str(row.get("Telegram_ID") or "")
        report.message_id, report.topic_name = mid or 0, topics.get(mid, (None, ""))[1]
        report.message_date = str(row["Timestamp"])
        report.raw_text = raw
        report.outlet_name = str(row.get("Outlet Name") or "")
        report.phone = report.phone or str(row.get("Phone") or "")
        report.posm = str(row.get("POSM") or "")
        report.latitude, report.longitude = row["Latitude"], row["Longitude"]
        report.com_code = normalize_com_code(row["COM_CODE"])
        entry = lookup.priority_for_code(report.com_code)
        if entry:
            report.province, report.district, report.commune = entry.province_name, entry.district_name, entry.commune_name
            report.priority_status, report.grade_commune = entry.status, entry.grade
        else:
            location = lookup.pin_geography.communes.get(report.com_code)
            report.province, report.district, report.commune = (
                (location.province, location.district, location.commune) if location else ("", "", "")
            )
            report.priority_status = "Priority pending" if report.com_code else ""
            report.grade_commune = ""
        reports[mid if mid is not None else -(index + 1)] = report

    write_workbook(
        output, day, selected, topics, reports, pins, {}, {},
        lookup=lookup, project_name=project, group_id=group_id,
    )
    book = load_workbook(output)
    book.properties.description += f" | Daily records: {reference.name} | History: {telegram.parent.name}"
    sheet = book.create_sheet("Reference Records", book.index(book["Deployed_Telegram"]))
    append_text_row(sheet, [*headers, "Matched Telegram GPS Message ID"])
    for index, row in enumerate(rows):
        append_text_row(sheet, [*row, links.get(index)])
    style_table(sheet, [max(15, len(str(label)) + 3) for label in headers] + [35])
    if is_posm:
        sheet.column_dimensions["F"].width = 60

    audit = book.create_sheet("GPS Audit", book.index(sheet))
    audit.append([
        "Telegram Message ID", "Posted (Phnom Penh)", "Latitude", "Longitude",
        "Reference Count at Coordinate", "Telegram Count at Coordinate",
        "Matched Reference Row", "Audit Status", "Telegram Link",
    ])
    reference_counts = Counter(
        coordinates(row["Latitude"], row["Longitude"]) for row in records
        if row["Latitude"] is not None and row["Longitude"] is not None
    )
    pin_counts = Counter(coordinates(*pair) for pair in pins.values())
    reference_row_by_pin = {mid: rows[index][0] for index, mid in links.items()}
    for mid, (lat, lon) in pins.items():
        key = coordinates(lat, lon)
        if mid in reference_row_by_pin:
            status = "Linked"
        elif reference_counts[key]:
            status = "Repeated coordinate needs review"
        else:
            status = "Telegram only"
        audit.append([
            mid, local_time(by_id[mid]).replace(tzinfo=None), lat, lon,
            reference_counts[key], pin_counts[key], reference_row_by_pin.get(mid), status, "Open GPS post",
        ])
        audit.cell(audit.max_row, 9).hyperlink = f"https://t.me/c/{group_id}/{mid}"
    style_table(audit, [21, 26, 15, 15, 25, 25, 23, 36, 20])

    sheet.cell(1, sheet.max_column + 1, "GPS Audit Status")
    for index, row in enumerate(records):
        if index in links:
            status = "Linked"
        elif row["Latitude"] is None or row["Longitude"] is None:
            status = "Reference has no GPS"
        elif pin_counts[coordinates(row["Latitude"], row["Longitude"])]:
            status = "Repeated coordinate needs review"
        else:
            status = "Reference only"
        sheet.cell(index + 2, len(headers) + 2, status)
    style_table(sheet, [max(15, len(str(label)) + 3) for label in headers] + [35, 36])
    if is_posm:
        sheet.column_dimensions["F"].width = 60
    book.save(output)
    book.close()
    print(f"{project}: {len(rows)} reference records, {len(links)} GPS matches, {len(selected)} source messages -> {output}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--reference", type=Path, required=True)
    parser.add_argument("--telegram", type=Path, required=True)
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--date", type=date.fromisoformat, required=True)
    parser.add_argument("--priority-file", type=Path, default=PRIORITY_FILE)
    parser.add_argument("--location-file", type=Path, default=LOCATION_FILE)
    args = parser.parse_args()
    reconcile(
        args.reference, args.telegram, args.output, args.date,
        load_engagement_priority(args.priority_file, args.location_file),
    )


if __name__ == "__main__":
    main()
