from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, Sequence

from .groups import EXPECTED_DEALERS
from .outlet_visit import normalize_outlet_type
from .pin_geography import default_pin_geography

DEALER_TO_REGION = {dealer: region for region, dealers in EXPECTED_DEALERS.items() for dealer in dealers}

# Coordinate regex matching Google Maps URLs, query parameters, or bare coordinates in Cambodia bbox
COORD_RE = re.compile(r"([-+]?1[0-5]\.\d{3,}),\s*([-+]?10[2-8]\.\d{3,})")
GOOGLE_MAPS_RE = re.compile(
    r"(?:maps\.google\.com|google\.com/maps|maps\.app\.goo\.gl)/[^\s]*[?&]q=([-+]?\d+\.\d+),\s*([-+]?\d+\.\d+)",
    re.I,
)

FIELD_PATTERNS = {
    "dealer": r"Dealer",
    "outlet_name": r"Outlet(?:\s*Name)?(?!\s*Type)",
    "phone": r"Phone|Tel|Telephone",
    "outlet_type": r"Outlet\s*Type",
    "banner_type": r"Banner\s*Type",
    "posm": r"POSM",
    "program": r"PROGRAM",
    "emergency_outlet": r"Emergency(?:\s*Outlet)?",
    "attacking_stock": r"Attacking\s*Stock(?:\s*Outlet)?",
    "tour_program": r"Tour\s*Program(?:\s*Outlet)?",
    "key_wholesale": r"Key\s*Wholesale(?:\s*Outlet)?",
    "water": r"Water",
    "c_cola": r"C-Cola",
    "ize_pet_300ml": r"Ize\s*PET\s*300mL",
    "ize_pet_1500ml": r"Ize\s*PET\s*1500mL",
    "product_display": r"\*?\s*Product\s*Display",
    "remark_issues": r"\*?\s*Remark(?:\s*Issues)?",
}


@dataclass
class CalendarReport:
    dealer: str = ""
    region: str = ""
    outlet_name: str = ""
    phone: str = ""
    outlet_type: str = ""
    banner_type: str = ""
    posm: str = ""
    program: str = ""
    emergency_outlet: str = ""
    attacking_stock: str = ""
    tour_program: str = ""
    key_wholesale: str = ""
    water: str = ""
    c_cola: str = ""
    ize_pet_300ml: str = ""
    ize_pet_1500ml: str = ""
    product_display: str = ""
    remark_issues: str = ""
    total_calendar: int = 1
    latitude: float | None = None
    longitude: float | None = None
    province: str = ""
    district: str = ""
    commune: str = ""
    commune_code: str = ""
    has: str = "No"
    submitted_at: datetime | None = None
    message_id: int = 0
    sender_name: str = ""
    sender_id: int | None = None
    group_id: int | None = None
    topic_id: int | None = None
    topic_title: str = ""
    image_message_id: int | None = None
    image_url: str = ""
    raw_text: str = ""
    extra: dict[str, Any] = field(default_factory=dict)

    @property
    def telegram_link(self) -> str:
        """Return direct Telegram web/app link to open this message / photo in Telegram."""
        if self.image_url:
            return self.image_url
        msg_id = self.image_message_id or self.message_id
        if not msg_id:
            return ""
        grp = self.group_id or 2458921234
        chat_str = str(grp)
        internal_id = chat_str[4:] if chat_str.startswith("-100") else chat_str.lstrip("-")
        return f"https://t.me/c/{internal_id}/{int(msg_id)}"

    def to_row(self, row_idx: int) -> list[Any]:
        """Return the columns expected by Deployed_Telegram (cols A to T)."""
        dt = self.submitted_at
        day_str = dt.strftime("%d") if dt else ""
        month_str = dt.strftime("%b") if dt else ""
        return [
            f'=IF(B{row_idx}<>"",ROW()-2,"")',  # A: No
            self.region,                          # B: Region
            self.dealer,                          # C: Dealer
            self.outlet_name,                     # D: Outlet Name
            self.outlet_type,                     # E: Outlet Type
            self.phone,                           # F: Phone
            self.posm,                            # G: POSM
            self.program,                         # H: PROGRAM
            self.latitude,                        # I: Latitude
            self.longitude,                       # J: Longitude
            self.province,                        # K: Province
            self.district,                        # L: District
            self.has,                             # M: Has
            dt,                                   # N: Message date
            self.message_id,                      # O: Message ID
            self.sender_name,                     # P: Sender
            self.raw_text,                        # Q: Raw
            f'=IF($N{row_idx}="","",TEXT($N{row_idx},"dd"))',   # R: Day
            f'=IF($N{row_idx}="","",TEXT($N{row_idx},"mmm"))',  # S: Month
            self.total_calendar,                  # T: Total Calendar
        ]


def extract_coordinates(text: str) -> tuple[float, float] | None:
    """Extract latitude and longitude from text or URL."""
    if not text:
        return None
    m_url = GOOGLE_MAPS_RE.search(text)
    if m_url:
        try:
            return float(m_url.group(1)), float(m_url.group(2))
        except (ValueError, TypeError):
            pass
    m_coord = COORD_RE.search(text)
    if m_coord:
        try:
            return float(m_coord.group(1)), float(m_coord.group(2))
        except (ValueError, TypeError):
            pass
    return None


def extract_posm_calendar_count(posm_text: str, raw_text: str = "") -> int:
    """Extract the calendar deployment quantity from the POSM field."""
    text = (posm_text or "").strip()
    m = re.search(r"calend[ae]r\s*[:=]?\s*(\d+)", text, re.I)
    if m:
        try:
            return int(m.group(1))
        except (ValueError, TypeError):
            pass
    m_rev = re.search(r"(\d+)\s*[:=]?\s*calend[ae]r", text, re.I)
    if m_rev:
        try:
            return int(m_rev.group(1))
        except (ValueError, TypeError):
            pass
    m_num = re.search(r"\b(\d+)\b", text)
    if m_num and re.search(r"calend[ae]r", text, re.I):
        try:
            return int(m_num.group(1))
        except (ValueError, TypeError):
            pass
    if re.search(r"calend[ae]r", text, re.I) or re.search(r"calend[ae]r", raw_text, re.I):
        return 1
    return 1


def is_calendar_report(text: str) -> bool:
    """Determine whether text contains a calendar report message."""
    if not text:
        return False
    # Strip markdown symbols (*, _, `) so **Dealer: CA1** matches
    cleaned = re.sub(r"[*_`]", "", text)
    # Check for Dealer: and either POSM or Outlet Name, or POSM + Outlet Name
    has_dealer = bool(re.search(r"^\s*Dealer\s*[:=]", cleaned, re.I | re.M))
    has_posm = bool(re.search(r"^\s*POSM\s*[:=]\s*.*calend[ae]r", cleaned, re.I | re.M))
    has_outlet = bool(re.search(r"^\s*Outlet(?:\s*Name)?(?!\s*Type)\s*[:=]", cleaned, re.I | re.M))
    return (has_dealer and (has_posm or has_outlet)) or (has_posm and has_outlet)


def parse_calendar_report(
    text: str,
    submitted_at: datetime | None = None,
    sender_name: str = "",
    sender_id: int | None = None,
    message_id: int = 0,
    group_id: int | None = None,
    topic_id: int | None = None,
    topic_title: str = "",
    image_message_id: int | None = None,
    image_url: str = "",
    latitude: float | None = None,
    longitude: float | None = None,
    geo_resolver: Any = None,
) -> CalendarReport:
    """Parse a single Calendar Report message text into a CalendarReport instance."""
    fields: dict[str, str] = {}
    cleaned_text = re.sub(r"[*_`]", "", text)
    lines = cleaned_text.splitlines()
    for key, pattern in FIELD_PATTERNS.items():
        val = ""
        for line in lines:
            m = re.match(rf"^\s*(?:{pattern})\s*[:=]\s*(.*)$", line, re.I)
            if m:
                val = (m.group(1) or "").strip()
                break
        fields[key] = val

    dealer = fields.get("dealer", "").upper().strip()
    if not dealer and topic_title:
        m_dealer = re.search(r"\b(?:R[1-8]\s*[-_ ]\s*)?([A-Z]{2,4}\d+)\b", topic_title, re.I)
        if m_dealer:
            dealer = m_dealer.group(1).upper()
    if not dealer and sender_name:
        for token in re.findall(r"[A-Za-z]{2,4}\d+", sender_name.upper()):
            if token in DEALER_TO_REGION:
                dealer = token
                break

    if topic_title and re.search(r"\b(R[1-8])\b", topic_title, re.I):
        region = re.search(r"\b(R[1-8])\b", topic_title, re.I).group(1).upper()
    else:
        region = DEALER_TO_REGION.get(dealer, "R1")
    outlet_name = fields.get("outlet_name", "").strip()
    phone = fields.get("phone", "").strip()
    raw_type = fields.get("outlet_type", "").strip()
    outlet_type = normalize_outlet_type(raw_type) or raw_type.upper()
    posm = fields.get("posm", "").strip()
    total_calendar = extract_posm_calendar_count(posm, text)

    # Check if coords were passed or exist in text
    if latitude is None or longitude is None:
        coords = extract_coordinates(text)
        if coords:
            latitude, longitude = coords

    # Resolve Province & District
    province, district, commune, com_code = "", "", "", ""
    has = "No"
    if latitude is not None and longitude is not None:
        has = "Yes"
        if geo_resolver is None:
            try:
                geo_resolver = default_pin_geography()
            except Exception:
                geo_resolver = None
        if geo_resolver:
            res = geo_resolver.resolve(latitude, longitude)
            province = res.province or ""
            district = res.district or ""
            commune = res.commune or ""
            com_code = res.com_code or ""

    return CalendarReport(
        dealer=dealer,
        region=region,
        outlet_name=outlet_name,
        phone=phone,
        outlet_type=outlet_type,
        banner_type=fields.get("banner_type", ""),
        posm=posm,
        program=fields.get("program", ""),
        emergency_outlet=fields.get("emergency_outlet", ""),
        attacking_stock=fields.get("attacking_stock", ""),
        tour_program=fields.get("tour_program", ""),
        key_wholesale=fields.get("key_wholesale", ""),
        water=fields.get("water", ""),
        c_cola=fields.get("c_cola", ""),
        ize_pet_300ml=fields.get("ize_pet_300ml", ""),
        ize_pet_1500ml=fields.get("ize_pet_1500ml", ""),
        product_display=fields.get("product_display", ""),
        remark_issues=fields.get("remark_issues", ""),
        total_calendar=total_calendar,
        latitude=latitude,
        longitude=longitude,
        province=province,
        district=district,
        commune=commune,
        commune_code=com_code,
        has=has,
        submitted_at=submitted_at,
        message_id=message_id,
        sender_name=sender_name,
        sender_id=sender_id,
        group_id=group_id,
        topic_id=topic_id,
        topic_title=topic_title,
        image_message_id=image_message_id,
        image_url=image_url,
        raw_text=text,
    )


def calendar_outlet_key(report: CalendarReport) -> tuple:
    """Generate deterministic identity key for duplicate detection.

    Key based strictly on: Region, Dealer, Outlet Name, Phone, Lat Lon, Sender.
    """
    reg = (report.region or "").strip().upper()
    deal = (report.dealer or "").strip().upper()

    # Strip zero-width Unicode chars, collapse whitespace, casefold
    name = re.sub(r"[\u200b\u200c\u200d\uFEFF]", "", report.outlet_name or "")
    name = re.sub(r"\s+", " ", name.strip()).casefold()

    # Normalize Cambodian phone numbers
    raw_phone = re.sub(r"\D+", "", str(report.phone or ""))
    if raw_phone.startswith("855") and len(raw_phone) > 8:
        raw_phone = "0" + raw_phone[3:]
    elif len(raw_phone) in (8, 9) and not raw_phone.startswith("0"):
        raw_phone = "0" + raw_phone
    phone = raw_phone

    # Lat Lon rounded to 5 decimal places (~1 meter precision)
    if report.latitude is not None and report.longitude is not None:
        try:
            lat_lon = (round(float(report.latitude), 5), round(float(report.longitude), 5))
        except (TypeError, ValueError):
            lat_lon = (None, None)
    else:
        lat_lon = (None, None)

    sender = (report.sender_name or "").strip().casefold()
    if not sender and report.sender_id:
        sender = str(report.sender_id)

    return (reg, deal, name, phone, lat_lon, sender)


def _merge_duplicate_group(group: Sequence[CalendarReport]) -> CalendarReport:
    """Pick the best record in a duplicate group and merge any missing fields."""
    if len(group) == 1:
        return group[0]

    # Sort chronological
    group_sorted = sorted(group, key=lambda x: (x.submitted_at or datetime.min, x.message_id))

    # Prefer report with dealer + posm + positive calendar count, then latest
    best = max(
        group_sorted,
        key=lambda r: (
            1 if (r.total_calendar > 0 and r.posm) else 0,
            1 if r.dealer else 0,
            1 if (r.latitude is not None and r.longitude is not None) else 0,
            1 if r.phone else 0,
            r.submitted_at or datetime.min,
            r.message_id,
        ),
    )

    for other in group_sorted:
        if other is best:
            continue
        if not best.dealer and other.dealer:
            best.dealer = other.dealer
        if not best.region and other.region:
            best.region = other.region
        if (best.latitude is None or best.longitude is None) and (other.latitude is not None and other.longitude is not None):
            best.latitude = other.latitude
            best.longitude = other.longitude
            best.province = other.province
            best.district = other.district
            best.commune = other.commune
            best.commune_code = other.commune_code
            best.has = "Yes"
        if not best.phone and other.phone:
            best.phone = other.phone
        if not best.outlet_type and other.outlet_type:
            best.outlet_type = other.outlet_type
        if not best.posm and other.posm:
            best.posm = other.posm
            best.total_calendar = max(best.total_calendar, other.total_calendar)
        if not best.program and other.program:
            best.program = other.program
        if not best.image_message_id and other.image_message_id:
            best.image_message_id = other.image_message_id
        if not best.image_url and other.image_url:
            best.image_url = other.image_url

    return best


def deduplicate_calendar_reports(reports: Sequence[CalendarReport]) -> list[CalendarReport]:
    """Deduplicate reports counting only one per unique outlet.

    1. Deduplicates identical Telegram message_id records (e.g. blank-dealer vs inferred-dealer copies).
    2. Deduplicates by outlet identity: (Region, Dealer, Outlet Name, Phone, Lat Lon, Sender).
    3. Deduplicates cross-sender duplicate forwards of the exact same outlet
       (same Outlet Name + Phone + Lat Lon, or same Outlet Name + Lat Lon with matching Dealer/Region).
    """
    if not reports:
        return []

    # Step 1: Collapse identical message_id (> 0)
    by_msg_id: dict[int, list[CalendarReport]] = defaultdict(list)
    no_msg_id: list[CalendarReport] = []
    for r in reports:
        # Skip completely empty placeholder rows with neither dealer nor outlet name
        if not (r.dealer or "").strip() and not (r.outlet_name or "").strip():
            continue
        if r.message_id and int(r.message_id) > 0:
            by_msg_id[int(r.message_id)].append(r)
        else:
            no_msg_id.append(r)

    step1: list[CalendarReport] = [_merge_duplicate_group(g) for g in by_msg_id.values()] + no_msg_id

    # Step 2: Collapse by full calendar_outlet_key (Region, Dealer, Outlet Name, Phone, Lat Lon, Sender)
    groups: dict[tuple, list[CalendarReport]] = defaultdict(list)
    for r in step1:
        groups[calendar_outlet_key(r)].append(r)
    step2: list[CalendarReport] = [_merge_duplicate_group(g) for g in groups.values()]

    # Step 3: Collapse cross-sender / blank-dealer duplicates of the exact same physical outlet
    # Key: (Outlet Name, Phone, Lat Lon) when outlet_name is present and at least phone or lat_lon is present
    cross_groups: dict[tuple, list[CalendarReport]] = defaultdict(list)
    for idx, r in enumerate(step2):
        reg, deal, name, phone, lat_lon, _sender = calendar_outlet_key(r)
        has_coords = lat_lon != (None, None)
        if name and (phone or has_coords):
            ck = (name, phone, lat_lon)
        else:
            ck = ("__unique__", idx)
        cross_groups[ck].append(r)

    deduped: list[CalendarReport] = [_merge_duplicate_group(g) for g in cross_groups.values()]

    # Re-sort chronologically by submitted_at and message_id
    deduped.sort(key=lambda x: (x.submitted_at or datetime.min, x.message_id))
    return deduped


def parse_chat_transcript(
    transcript_text: str, geo_resolver: Any = None, deduplicate: bool = True
) -> list[CalendarReport]:
    """Parse multi-message chat transcript text (such as copy-pasted Telegram exports).

    Pairs report forms with location replies, including handling concurrent senders.
    """
    if geo_resolver is None:
        try:
            geo_resolver = default_pin_geography()
        except Exception:
            geo_resolver = None

    msg_re = re.compile(
        r"^\[(\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2})\]\s+([^:\n]+(?:\s+in\s+reply\s+to\s+[^:\n]+)?):[ \t]*(.*)$",
        re.M,
    )

    blocks: list[dict[str, Any]] = []
    matches = list(msg_re.finditer(transcript_text))
    if not matches:
        # If no standard header, check if whole text is a single report
        if is_calendar_report(transcript_text):
            return [parse_calendar_report(transcript_text, datetime.now(), geo_resolver=geo_resolver)]
        return []

    for i, m in enumerate(matches):
        start = m.start()
        end = matches[i + 1].start() if i + 1 < len(matches) else len(transcript_text)
        block_text = transcript_text[start:end].strip()
        date_str = m.group(1)
        sender_raw = m.group(2)
        same_line_text = (m.group(3) or "").strip()
        body_rest = block_text[m.end() - start :].strip()
        body = f"{same_line_text}\n{body_rest}".strip() if same_line_text else body_rest
        dt = datetime.strptime(date_str, "%d/%m/%Y %H:%M")
        sender_clean = sender_raw.split(" in reply to")[0].strip()
        m_fwd = re.search(r"^\s*Forwarded\s+from\s+([^\n\r]+)", body, re.I | re.M)
        if m_fwd:
            sender_clean = m_fwd.group(1).strip()
        blocks.append({
            "idx": i + 1,
            "dt": dt,
            "sender_raw": sender_raw,
            "sender": sender_clean,
            "body": body,
            "full_text": block_text,
        })

    # Group reports and matching location pins
    reports: list[dict[str, Any]] = []
    for b in blocks:
        body = b["body"]
        if is_calendar_report(body):
            m_name = re.search(r"^\s*(?:Outlet(?:\s*Name)?(?!\s*Type))\s*[:=]\s*([^\n\r]+)", body, re.I | re.M)
            out_name = m_name.group(1).strip() if m_name else ""
            report_dict = {
                "idx": b["idx"],
                "dt": b["dt"],
                "sender": b["sender"],
                "outlet_name": out_name,
                "raw": body,
                "lat": None,
                "lon": None,
            }
            # Check if location is already inside this message
            coords = extract_coordinates(body)
            if coords:
                report_dict["lat"], report_dict["lon"] = coords
            reports.append(report_dict)
        else:
            # Check if this block contains a location pin for an earlier report
            coords = extract_coordinates(body)
            if coords:
                lat, lon = coords
                sender = b["sender"]
                matched = False
                # Pass A: check if the location block explicitly quotes an outlet name
                m_quote = re.search(r">\s*.*?Outlet(?:\s*Name)?\s*[:=]\s*([^\n\r]+)", b["full_text"], re.I)
                if m_quote:
                    q_name = m_quote.group(1).strip().casefold()
                    for r in reversed(reports):
                        if r["lat"] is None and r.get("outlet_name") and r["outlet_name"].casefold() in q_name:
                            r["lat"], r["lon"] = lat, lon
                            matched = True
                            break
                # Pass B: match to the most recent unlocated report by the same sender
                if not matched:
                    for r in reversed(reports):
                        if r["lat"] is None and r["sender"].casefold() == sender.casefold():
                            r["lat"], r["lon"] = lat, lon
                            matched = True
                            break
                # Pass C: Fallback to the most recent unlocated report overall
                if not matched:
                    for r in reversed(reports):
                        if r["lat"] is None:
                            r["lat"], r["lon"] = lat, lon
                            break

    # Build CalendarReport objects
    results: list[CalendarReport] = []
    for idx, r in enumerate(reports, 1):
        parsed = parse_calendar_report(
            r["raw"],
            submitted_at=r["dt"],
            sender_name=r["sender"],
            message_id=224000 + idx,
            image_message_id=224000 + idx,
            latitude=r["lat"],
            longitude=r["lon"],
            geo_resolver=geo_resolver,
        )
        results.append(parsed)

    if deduplicate:
        return deduplicate_calendar_reports(results)
    return results
