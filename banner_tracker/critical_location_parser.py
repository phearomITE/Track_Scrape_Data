"""Parser for CMFB POSM Support Critical Location Telegram reports.

Supports all structured and engagement report variants posted across topics in
``POSM Support Critical Location``:
- Standard full Outlet Visit + POSM form (bold/plain, with typos such as
  ``Outlet  Name``, ``PROGRAME``, ``Key Wholesa``, ``*Remarks Issue``)
- Short POSM form (CA4 / AVG4 / TKM2 omitting inventory lines)
- Consumer / Team Engagement POSM reports (PMR5 ``វង់ទី... / Consumer Engagement``,
  CA6 ``Engagement / Location: ... / បានប្រើ POSM``)
- Excludes admin chatter, single-line replies (``Noted``, ``Ok bong``,
  ``POSM: Umbrella``, ``Cap 1``, ``double``, ``A5``), and file shares.
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from .commune_priority import (
    PRIORITY_FIRST,
    PRIORITY_NORMAL,
    PRIORITY_SECOND,
    CommunePriorityLookup,
    default_commune_priority,
    normalize_com_code,
    normalize_priority_status,
)
from .groups import DEALER_TO_REGION

_KHMER_DIGITS = str.maketrans("០១២៣៤៥៦៧៨៩", "0123456789")
_ZERO_WIDTH_RE = re.compile(r"[\u200b\u200c\u200d\ufeff\u00a0]")
_TOPIC_DEALER_RE = re.compile(r"(?i)\b(R[1-8])\s*[-_ /.]+\s*([A-Z]{2,5}\d+)\b")
_DEALER_ONLY_RE = re.compile(r"(?i)\b([A-Z]{2,5}\d+)\b")
_REGION_ONLY_RE = re.compile(r"(?i)\b(R[1-8])\b")
_LAT_LON_RE = re.compile(r"(-?\d{1,2}\.\d{3,})\s*[,\s]\s*(-?\d{2,3}\.\d{3,})")

_FIELD_ALIASES: dict[str, str] = {
    "region": "region",
    "reg": "region",
    "តំបន់": "region",
    "dealer": "dealer",
    "depo": "dealer",
    "ដេប៉ូ": "dealer",
    "outlet name": "outlet_name",
    "outlet nam": "outlet_name",
    "outletname": "outlet_name",
    "outlet": "outlet_name",
    "ឈ្មោះហាង": "outlet_name",
    "ឈ្មោះ": "outlet_name",
    "phone": "phone",
    "phone number": "phone",
    "tel": "phone",
    "tell": "phone",
    "លេខទូរសព្ទ": "phone",
    "លេខទូរស័ព្ទ": "phone",
    "outlet type": "outlet_type",
    "outlettype": "outlet_type",
    "channel type": "outlet_type",
    "ប្រភេទហាង": "outlet_type",
    "banner type": "banner_type",
    "bannertype": "banner_type",
    "banner": "banner_type",
    "posm": "posm",
    "psom": "posm",
    "+use posm": "posm",
    "use posm": "posm",
    "program": "program",
    "programe": "program",
    "programme": "program",
    "emergency outlet": "emergency_outlet",
    "emergency": "emergency_outlet",
    "attacking stock": "attacking_stock",
    "attacking stock outlet": "attacking_stock",
    "tour program": "tour_program",
    "tour program outlet": "tour_program",
    "key wholesale": "key_wholesale",
    "key wholesa": "key_wholesale",
    "water": "water",
    "c-cola": "c_cola",
    "c cola": "c_cola",
    "ize pet 300ml": "ize_pet_300ml",
    "ize pet 300 ml": "ize_pet_300ml",
    "ize pet 1500ml": "ize_pet_1500ml",
    "ize pet 1500 ml": "ize_pet_1500ml",
    "product display": "product_display",
    "* product display": "product_display",
    "*product display": "product_display",
    "remark issues": "remark",
    "remarks issues": "remark",
    "remarks issue": "remark",
    "remark issue": "remark",
    "remark": "remark",
    "remarks": "remark",
    "*remark issues": "remark",
    "*remarks issues": "remark",
    "*remarks issue": "remark",
    "*remark": "remark",
    "location": "location",
    "ទីតាំង": "location",
    "address": "location",
}

_FIELD_LINE_RE = re.compile(
    r"^\s*[\*\-_•●▪+]*\s*([A-Za-z\u1780-\u17FF\*][^:៖：=\n]{0,44}?)\s*[:៖：=]+\s*(.*)$"
)
_KH_POSM_LINE_RE = re.compile(r"(?i)(?:បានប្រើ\s*)?POSM\s*[:៖=\s]\s*(.+)$")
_BEVERAGE_ENGAGEMENT_RE = re.compile(
    r"^\s*\.?\s*(CBL|GB|HN|ED|IZE|CCOLA|C-COLA|WATER|EXPREZ|C-SPORT)\s*[:៖=]\s*(.+)$",
    re.IGNORECASE,
)

_NON_REPORT_EXACT = {
    "noted",
    "ok",
    "ok bong",
    "yes",
    "no",
    "double",
    "done",
    "thank",
    "thanks",
    "បាទបង",
    "ចាសបង",
    "អរគុណ",
}

_CHATTER_HINTS = (
    "posm_contract form",
    "commune priority",
    "posm_លិខិត",
    "wrong group",
    "why no photo",
)


@dataclass(slots=True)
class CriticalLocationReport:
    region: str = ""
    dealer: str = ""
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
    remark: str = ""
    latitude: float | None = None
    longitude: float | None = None
    com_code: str = ""
    commune: str = ""
    district: str = ""
    province: str = ""
    priority_status: str = ""
    grade_commune: str = ""
    has_status: str = ""
    message_date: str = ""
    message_id: int = 0
    sender: str = ""
    telegram_id: str = ""
    topic_name: str = ""
    image_url: str = ""
    raw_text: str = ""

    @property
    def has_gps(self) -> bool:
        return self.latitude is not None and self.longitude is not None

    @property
    def commune_key(self) -> str:
        """Stable key used to count union communes visited per dealer."""
        if self.com_code:
            return f"CODE:{normalize_com_code(self.com_code)}"
        if self.commune:
            return (
                f"NAME:{self.province.strip().lower()}|"
                f"{self.district.strip().lower()}|"
                f"{self.commune.strip().lower()}"
            )
        return ""

    @property
    def report_date(self) -> date | None:
        if not self.message_date:
            return None
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y"):
            try:
                return datetime.strptime(self.message_date[:19], fmt).date()
            except ValueError:
                continue
        return None


def _clean_text(text: str) -> str:
    cleaned = _ZERO_WIDTH_RE.sub(" ", str(text or ""))
    cleaned = cleaned.translate(_KHMER_DIGITS)
    return cleaned.strip()


def _normalize_dealer_token(token: str) -> str:
    clean = re.sub(r"[^A-Za-z0-9]", "", str(token or "")).upper()
    if clean in DEALER_TO_REGION:
        return clean
    return clean


def infer_region_dealer(
    text: str,
    topic_name: str = "",
    sender_name: str = "",
) -> tuple[str, str]:
    """Resolve canonical (region, dealer) using Topic first, then text, then sender."""
    # 1. Topic header (highest priority, e.g. R3_KTL6 -> dealer KTL6 -> canonical R4)
    if topic_name:
        m = _TOPIC_DEALER_RE.search(topic_name)
        if m:
            topic_region, raw_dealer = m.group(1).upper(), m.group(2).upper()
            dealer = _normalize_dealer_token(raw_dealer)
            if dealer in DEALER_TO_REGION:
                return DEALER_TO_REGION[dealer], dealer
            return topic_region, dealer
        for m in _DEALER_ONLY_RE.finditer(topic_name):
            cand = _normalize_dealer_token(m.group(1))
            if cand in DEALER_TO_REGION:
                return DEALER_TO_REGION[cand], cand

    # 2. Explicit fields in text
    cleaned = _clean_text(text)
    dealer_match = re.search(
        r"(?im)^\s*[\*\-_•●▪+]*\s*(?:Dealer|Depo|ដេប៉ូ)\s*[:៖=]+\s*([^\n]+)",
        cleaned,
    )
    if dealer_match:
        for m in _DEALER_ONLY_RE.finditer(dealer_match.group(1)):
            cand = _normalize_dealer_token(m.group(1))
            if cand in DEALER_TO_REGION:
                return DEALER_TO_REGION[cand], cand

    # Check any dealer token in text / header (e.g. "CA6", "Support Critical Location CA6")
    for m in _DEALER_ONLY_RE.finditer(cleaned):
        cand = _normalize_dealer_token(m.group(1))
        if cand in DEALER_TO_REGION:
            return DEALER_TO_REGION[cand], cand

    # 3. Sender fallback
    if sender_name:
        for m in _DEALER_ONLY_RE.finditer(sender_name):
            cand = _normalize_dealer_token(m.group(1))
            if cand in DEALER_TO_REGION:
                return DEALER_TO_REGION[cand], cand

    # 4. Region only fallback
    for source in (topic_name, cleaned, sender_name):
        if source:
            rm = _REGION_ONLY_RE.search(source)
            if rm:
                return rm.group(1).upper(), ""

    return "", ""


def extract_coordinates_from_text(text: str) -> tuple[float | None, float | None]:
    if not text:
        return None, None
    cleaned = _clean_text(text)
    for m in _LAT_LON_RE.finditer(cleaned):
        try:
            lat = float(m.group(1))
            lon = float(m.group(2))
        except ValueError:
            continue
        # Cambodia bounds sanity check (roughly lat 9.5..15.0, lon 101.5..108.5)
        if 8.0 <= lat <= 16.0 and 100.0 <= lon <= 110.0:
            return lat, lon
    return None, None


def _extract_fields(text: str) -> tuple[dict[str, str], list[str], list[str]]:
    cleaned = _clean_text(text)
    fields: dict[str, str] = {}
    location_lines: list[str] = []
    extra_posm_notes: list[str] = []
    in_location_block = False

    for raw_line in cleaned.splitlines():
        line = re.sub(r"\s+", " ", raw_line).strip()
        if not line:
            in_location_block = False
            continue

        m = _FIELD_LINE_RE.match(line)
        if m:
            raw_key = re.sub(r"\s+", " ", m.group(1).strip().lstrip("*+-•● ")).lower()
            val = m.group(2).strip()
            canonical = _FIELD_ALIASES.get(raw_key)
            if canonical is None:
                # Handle minor variants like "*remark issues" or "outlet  name"
                compact = raw_key.replace(" ", "")
                for alias, target in _FIELD_ALIASES.items():
                    if alias.replace(" ", "") == compact:
                        canonical = target
                        break
            if canonical is not None:
                in_location_block = canonical == "location"
                if canonical == "location" and val:
                    location_lines.append(val)
                elif val and not fields.get(canonical):
                    fields[canonical] = val
                elif canonical not in fields:
                    fields[canonical] = val
                continue

        # Continuation lines for Khmer Engagement locations (e.g. "ភូមិ ... ឃុំ ... ស្រុក ... ខេត្ត ...")
        if any(tok in line for tok in ("ភូមិ", "ឃុំ", "សង្កាត់", "ស្រុក", "ខណ្ឌ", "ខេត្ត")):
            location_lines.append(line)
            continue

        # Inline POSM lines without colon e.g. "បានប្រើ POSM មួក 10 អាវ10"
        km = _KH_POSM_LINE_RE.search(line)
        if km and "posm" not in fields:
            fields["posm"] = km.group(1).strip()
            continue

        # Beverage lines inside Engagement posts e.g. ".CBL:5", ".GB:3"
        bm = _BEVERAGE_ENGAGEMENT_RE.match(line)
        if bm:
            extra_posm_notes.append(f"{bm.group(1).upper()}: {bm.group(2).strip()}")
            continue

        if in_location_block and not line.startswith((".", "+", "*", "-")):
            location_lines.append(line)

    if extra_posm_notes and not fields.get("program"):
        fields["engagement_products"] = ", ".join(extra_posm_notes)

    return fields, location_lines, extra_posm_notes


def is_critical_location_report(text: str) -> bool:
    """Return True if message text is a genuine POSM Critical Location report."""
    cleaned = _clean_text(text)
    if not cleaned:
        return False

    lower = cleaned.lower()
    if lower in _NON_REPORT_EXACT:
        return False
    if any(hint in lower for hint in _CHATTER_HINTS):
        return False

    lines = [ln.strip() for ln in cleaned.splitlines() if ln.strip()]
    fields, location_lines, extra_products = _extract_fields(cleaned)

    core_keys = {
        "dealer",
        "outlet_name",
        "phone",
        "outlet_type",
        "banner_type",
        "posm",
        "program",
        "emergency_outlet",
        "attacking_stock",
        "tour_program",
        "key_wholesale",
        "product_display",
        "remark",
    }
    present_core = [k for k in core_keys if k in fields]

    # Single-line replies like "POSM: Umbrella" or "Cap 1" are admin chatter/clarifications, NOT reports
    if len(lines) <= 1 and len(present_core) < 2:
        return False

    # Standard or Short form: must have at least 2 structured fields (e.g. Dealer + Outlet Name / POSM / Phone)
    if len(present_core) >= 2:
        # Guard against short two-line follow-ups that contain neither outlet nor POSM/type/engagement
        has_substance = any(
            fields.get(k)
            for k in ("outlet_name", "phone", "outlet_type", "posm", "banner_type", "program")
        )
        if has_substance:
            return True

    # Consumer / Team Engagement format (PMR5 / CA6)
    is_engagement = (
        "engagement" in lower
        or "consumer engagement" in lower
        or "វង់ទី" in cleaned
    )
    if is_engagement and (
        bool(fields.get("posm"))
        or bool(location_lines)
        or bool(extra_products)
        or "posm" in lower
        or "psom" in lower
    ):
        return True

    return False


def parse_critical_location_report(
    text: str,
    *,
    topic_name: str = "",
    sender_name: str = "",
    telegram_id: str = "",
    message_date: str = "",
    message_id: int = 0,
    image_url: str = "",
    latitude: float | None = None,
    longitude: float | None = None,
    priority_lookup: CommunePriorityLookup | None = None,
    default_has_status: str = "",
) -> CriticalLocationReport | None:
    """Parse one Telegram message (+ paired GPS/media) into a CriticalLocationReport."""
    if not is_critical_location_report(text):
        return None

    cleaned = _clean_text(text)
    fields, location_lines, extra_products = _extract_fields(cleaned)
    region, dealer = infer_region_dealer(
        cleaned, topic_name=topic_name, sender_name=sender_name
    )

    lat, lon = latitude, longitude
    if lat is None or lon is None:
        text_lat, text_lon = extract_coordinates_from_text(cleaned)
        if text_lat is not None and text_lon is not None:
            lat, lon = text_lat, text_lon

    lower = cleaned.lower()
    is_engagement = "engagement" in lower or "វង់ទី" in cleaned

    outlet_name = fields.get("outlet_name", "").strip()
    if not outlet_name and is_engagement:
        outlet_name = (
            location_lines[0] if location_lines else "Consumer Engagement"
        )

    program = fields.get("program", "").strip()
    if not program and is_engagement:
        program = "Consumer Engagement"

    posm = fields.get("posm", "").strip()
    if not posm and extra_products:
        posm = ", ".join(extra_products)

    outlet_type = fields.get("outlet_type", "").strip()
    if not outlet_type and is_engagement:
        outlet_type = "Engagement"

    location_text = " , ".join(location_lines).strip()
    lookup = priority_lookup or default_commune_priority()
    resolved = lookup.resolve_pin(
        lat,
        lon,
        dealer=dealer,
        location_text=location_text,
    )

    has_status = default_has_status or ("Yes" if (image_url or "").strip() else "No")

    return CriticalLocationReport(
        region=region,
        dealer=dealer,
        outlet_name=outlet_name,
        phone=fields.get("phone", "").strip(),
        outlet_type=outlet_type,
        banner_type=fields.get("banner_type", "").strip(),
        posm=posm,
        program=program,
        emergency_outlet=fields.get("emergency_outlet", "").strip(),
        attacking_stock=fields.get("attacking_stock", "").strip(),
        tour_program=fields.get("tour_program", "").strip(),
        key_wholesale=fields.get("key_wholesale", "").strip(),
        water=fields.get("water", "").strip(),
        c_cola=fields.get("c_cola", "").strip(),
        ize_pet_300ml=fields.get("ize_pet_300ml", "").strip(),
        ize_pet_1500ml=fields.get("ize_pet_1500ml", "").strip(),
        product_display=fields.get("product_display", "").strip(),
        remark=fields.get("remark", "").strip(),
        latitude=lat,
        longitude=lon,
        com_code=resolved.com_code,
        commune=resolved.commune,
        district=resolved.district,
        province=resolved.province,
        priority_status=resolved.priority_status,
        grade_commune=resolved.grade,
        has_status=has_status,
        message_date=message_date,
        message_id=int(message_id or 0),
        sender=str(sender_name or "").strip(),
        telegram_id=str(telegram_id or "").strip(),
        topic_name=str(topic_name or "").strip(),
        image_url=str(image_url or "").strip(),
        raw_text=text,
    )


def deduplicate_critical_location_reports(
    reports: list[CriticalLocationReport],
) -> list[CriticalLocationReport]:
    """Keep unique message IDs and remove identical double-posts within the same day."""
    by_msg_id: dict[int, CriticalLocationReport] = {}
    no_id: list[CriticalLocationReport] = []
    for rep in reports:
        if rep.message_id:
            prev = by_msg_id.get(rep.message_id)
            if prev is None:
                by_msg_id[rep.message_id] = rep
            else:
                # Prefer copy that has GPS / image / commune resolution
                if not prev.has_gps and rep.has_gps:
                    by_msg_id[rep.message_id] = rep
                elif not prev.image_url and rep.image_url:
                    by_msg_id[rep.message_id] = rep
        else:
            no_id.append(rep)

    ordered = sorted(
        list(by_msg_id.values()) + no_id,
        key=lambda r: (r.message_date or "", r.message_id),
    )

    deduped: list[CriticalLocationReport] = []
    seen_fingerprints: set[tuple[str, str, str, str]] = set()
    for rep in ordered:
        day_str = (rep.message_date or "")[:10]
        outlet_key = re.sub(r"\s+", " ", rep.outlet_name.strip().lower())
        posm_key = re.sub(r"\s+", " ", rep.posm.strip().lower())
        if rep.dealer and outlet_key and day_str:
            fp = (rep.dealer.upper(), day_str, outlet_key, posm_key)
            if fp in seen_fingerprints:
                continue
            seen_fingerprints.add(fp)
        deduped.append(rep)
    return deduped


def _extract_json_text(raw_text: Any) -> str:
    if isinstance(raw_text, str):
        return raw_text
    if isinstance(raw_text, list):
        parts: list[str] = []
        for item in raw_text:
            if isinstance(item, str):
                parts.append(item)
            elif isinstance(item, dict):
                parts.append(str(item.get("text", "")))
        return "".join(parts)
    return str(raw_text or "")


def _clean_json_telegram_id(from_id: Any) -> str:
    if from_id is None:
        return ""
    raw = str(from_id).strip()
    for prefix in ("user", "channel", "chat"):
        if raw.lower().startswith(prefix):
            raw = raw[len(prefix) :]
            break
    return raw.strip()


def _parse_json_dt(msg: dict[str, Any]) -> datetime | None:
    date_str = str(msg.get("date") or "").replace("T", " ")[:19]
    if not date_str:
        return None
    try:
        return datetime.strptime(date_str, "%Y-%m-%d %H:%M:%S")
    except ValueError:
        return None


def _location_from_json_msg(msg: dict[str, Any]) -> tuple[float | None, float | None]:
    loc = msg.get("location_information")
    if isinstance(loc, dict):
        try:
            lat = float(loc.get("latitude"))
            lon = float(loc.get("longitude"))
            return lat, lon
        except (TypeError, ValueError):
            pass
    text = _extract_json_text(msg.get("text"))
    return extract_coordinates_from_text(text)


def parse_critical_location_json_export(
    json_path: Path,
    *,
    from_date: date | None = None,
    to_date: date | None = None,
    topic_filter: str = "",
    priority_lookup: CommunePriorityLookup | None = None,
    group_username: str = "",
) -> list[CriticalLocationReport]:
    """Parse a Telegram Desktop ``result.json`` export for POSM Support Critical Location."""
    data = json.loads(Path(json_path).read_text(encoding="utf-8"))
    messages: list[dict[str, Any]] = list(data.get("messages") or [])
    group_id = str(data.get("id") or "").strip()

    # Map topic root message ID -> topic title from topic_created service events
    topic_titles: dict[int, str] = {}
    msg_by_id: dict[int, dict[str, Any]] = {}
    for m in messages:
        mid = int(m.get("id") or 0)
        if mid:
            msg_by_id[mid] = m
        if m.get("type") == "service" and m.get("action") == "topic_created":
            title = str(m.get("title") or "").strip()
            if mid and title:
                topic_titles[mid] = title

    def _resolve_topic(msg: dict[str, Any]) -> str:
        # Walk up reply chain to find topic_created root if present
        cur = msg.get("reply_to_message_id")
        visited: set[int] = set()
        while cur is not None:
            cid = int(cur)
            if cid in topic_titles:
                return topic_titles[cid]
            if cid in visited or cid not in msg_by_id:
                break
            visited.add(cid)
            cur = msg_by_id[cid].get("reply_to_message_id")
        return ""

    # Pre-index standalone GPS location pins for pairing with text reports
    pin_msgs: list[tuple[int, datetime | None, str, str, int | None, float, float]] = []
    for m in messages:
        if m.get("type") != "message":
            continue
        lat, lon = _location_from_json_msg(m)
        if lat is None or lon is None:
            continue
        text = _extract_json_text(m.get("text"))
        if is_critical_location_report(text):
            continue  # Inline coords handled directly on report
        mid = int(m.get("id") or 0)
        dt = _parse_json_dt(m)
        sender = str(m.get("forwarded_from") or m.get("from") or "").strip()
        tid = _clean_json_telegram_id(m.get("forwarded_from_id") or m.get("from_id"))
        reply_to = int(m["reply_to_message_id"]) if m.get("reply_to_message_id") else None
        pin_msgs.append((mid, dt, sender, tid, reply_to, lat, lon))

    # Track photo presence per message/sender-minute for "Has" column
    has_photo_ids: set[int] = set()
    for m in messages:
        if m.get("type") != "message":
            continue
        if m.get("photo") or m.get("media_type") in {"video_file", "animation"}:
            has_photo_ids.add(int(m.get("id") or 0))

    used_pins: set[int] = set()
    lookup = priority_lookup or default_commune_priority()
    reports: list[CriticalLocationReport] = []

    for m in messages:
        if m.get("type") != "message":
            continue
        text = _extract_json_text(m.get("text"))
        if not is_critical_location_report(text):
            continue

        dt = _parse_json_dt(m)
        if dt is not None:
            d = dt.date()
            if from_date and d < from_date:
                continue
            if to_date and d > to_date:
                continue

        mid = int(m.get("id") or 0)
        topic_name = _resolve_topic(m)
        if topic_filter and topic_filter.lower() not in topic_name.lower():
            continue

        sender = str(m.get("forwarded_from") or m.get("from") or "").strip()
        tid = _clean_json_telegram_id(m.get("forwarded_from_id") or m.get("from_id"))
        raw_sender = str(m.get("from") or "").strip()
        raw_tid = _clean_json_telegram_id(m.get("from_id"))

        # Pair GPS pin: inline -> direct reply -> same sender/forwarded sender within +/- 600s
        lat, lon = _location_from_json_msg(m)
        if lat is None or lon is None:
            best_pin = None
            best_score = (9, 10**9)
            for p_mid, p_dt, p_sender, p_tid, p_reply, p_lat, p_lon in pin_msgs:
                if p_mid in used_pins:
                    continue
                if p_reply == mid:
                    best_pin = (p_mid, p_lat, p_lon)
                    break
                if dt is None or p_dt is None:
                    continue
                delta = abs((p_dt - dt).total_seconds())
                if delta > 600:
                    continue
                same_sender = (
                    (tid and p_tid and tid == p_tid)
                    or (raw_tid and p_tid and raw_tid == p_tid)
                    or (sender and p_sender and sender.lower() == p_sender.lower())
                    or (raw_sender and p_sender and raw_sender.lower() == p_sender.lower())
                )
                if same_sender:
                    score = (0 if p_mid > mid else 1, int(delta))
                    if score < best_score:
                        best_score = score
                        best_pin = (p_mid, p_lat, p_lon)
            if best_pin is not None:
                used_pins.add(best_pin[0])
                lat, lon = best_pin[1], best_pin[2]

        has_media = mid in has_photo_ids
        if not has_media and dt is not None:
            # Check adjacent album/photo by same sender within 90s
            for idx_other in range(max(0, mid - 12), mid + 12):
                other = msg_by_id.get(idx_other)
                if not other or idx_other not in has_photo_ids:
                    continue
                o_dt = _parse_json_dt(other)
                if o_dt and abs((o_dt - dt).total_seconds()) <= 90:
                    o_tid = _clean_json_telegram_id(other.get("from_id"))
                    if raw_tid and o_tid == raw_tid:
                        has_media = True
                        break

        if group_username and mid:
            msg_link = f"https://t.me/{group_username}/{mid}"
        elif group_id.isdigit() and mid:
            msg_link = f"https://t.me/c/{group_id}/{mid}"
        else:
            msg_link = ""

        rep = parse_critical_location_report(
            text,
            topic_name=topic_name,
            sender_name=sender or raw_sender,
            telegram_id=tid or raw_tid,
            message_date=dt.strftime("%Y-%m-%d %H:%M:%S") if dt else "",
            message_id=mid,
            image_url=msg_link if has_media else "",
            latitude=lat,
            longitude=lon,
            priority_lookup=lookup,
            default_has_status="Yes" if has_media else "No",
        )
        if rep is not None:
            reports.append(rep)

    return deduplicate_critical_location_reports(reports)
