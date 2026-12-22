"""Parser for CMFB Cooler Box 22L (POSM to Outlet Wedding) Telegram reports.

Handles all real Khmer and English formats posted in the ``POSM to Outlet Wedding``
forum group (65 dealer topics + General), including Khmer numerals, forwarded
messages, albums, and location pins.
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

from .groups import DEALER_TO_REGION

_KHMER_DIGITS = str.maketrans("០១២៣៤៥៦៧៨៩", "0123456789")
_ZERO_WIDTH_RE = re.compile(r"[\u200b\u200c\u200d\ufeff]")
_TOPIC_DEALER_RE = re.compile(r"(?i)\b(R[1-8])\s*[-_ /.]+\s*([A-Z]{2,5}\d+)\b")
_DEALER_ONLY_RE = re.compile(r"(?i)\b([A-Z]{2,5}\d+)\b")
_REGION_ONLY_RE = re.compile(r"(?i)\b(R[1-8])\b")
_LAT_LON_RE = re.compile(r"(-?\d{1,2}\.\d{3,})\s*[,\s]\s*(-?\d{2,3}\.\d{3,})")

_FIELD_ALIASES: dict[str, str] = {
    "region": "region",
    "regain": "region",
    "reg": "region",
    "តំបន់(region)": "region",
    "តំបន់ (region)": "region",
    "តំបន់": "region",
    "dealer": "dealer",
    "ដេប៉ូ(dealer)": "dealer",
    "ដេប៉ូ (dealer)": "dealer",
    "ដេប៉ូ": "dealer",
    "dms": "dms_code",
    "dms code": "dms_code",
    "dmscode": "dms_code",
    "outlet code": "dms_code",
    "outletcode": "dms_code",
    "code": "dms_code",
    "outlet": "outlet_name",
    "outlet name": "outlet_name",
    "outletname": "outlet_name",
    "ឈ្មោះws": "outlet_name",
    "ឈ្មោះ ws": "outlet_name",
    "ឈ្មោះម៉ូយws": "outlet_name",
    "ឈ្មោះម៉ូយ ws": "outlet_name",
    "ឈ្មោះ": "host_name",
    "ឈ្មោះម្ចាស់កម្មវិធី": "host_name",
    "ម្ចាស់កម្មពិធី": "host_name",
    "ឈ្មោះម្ចាស់កម្មវិធី(បុណ្យ/ជប់លៀង)": "host_name",
    "ឈ្មោះកូនកំលោះ": "groom_name",
    "ឈ្មោះកូនកម្លោះ": "groom_name",
    "កូនកំលោះ": "groom_name",
    "ឈ្មោះកូនប្រុស": "groom_name",
    "ឈ្មោះ កូនប្រុស": "groom_name",
    "ឈ្មោះកូនក្រមុំ": "bride_name",
    "កូនក្រមុំ": "bride_name",
    "ឈ្មោះកូនស្រី": "bride_name",
    "ឈ្មោះ កូនស្រី": "bride_name",
    "ប្រភេទកម្មវិធី": "event_type",
    "កម្មវិធី": "event_type",
    "phone": "phone",
    "tel": "phone",
    "tel.": "phone",
    "tell": "phone",
    "លេខទូរសព្ទ": "phone",
    "លេខទូរស័ព្ទ": "phone",
    "លេខរោងការ": "phone",
    "លេខម្ចាស់កម្មវិធី": "phone",
    "address": "address",
    "ទីតាំង": "address",
    "អាស័យដ្ឋាន": "address",
    "remark": "remark",
    "remake": "remark",
    "cooler box": "cooler_box",
    "#cooler box": "cooler_box",
    "claim coolerbox": "cooler_box",
    "claim cooler box": "cooler_box",
    "coolerbox": "cooler_box",
    "ធុង 22l": "cooler_box",
    "ធុង22l": "cooler_box",
    "ធុងទឹកកក 22l": "cooler_box",
    "ធុងទឹកកក22l": "cooler_box",
    "ធុងទឹក": "cooler_box",
    "ធុង": "cooler_box",
    "#weding book": "wedding_book",
    "#weeding book": "wedding_book",
    "#wedding book": "wedding_book",
    "wedding book": "wedding_book",
    "ថែម សៀវភៅ": "wedding_book",
    "សៀវភៅ": "wedding_book",
}

_FIELD_LINE_RE = re.compile(
    r"^\s*[\*\-_•●▪+]*\s*([#A-Za-z\u1780-\u17FF][^:៖：=\n]{0,48}?)\s*[:៖：=]+\s*(.*)$"
)

# Non-wedding Outlet Visit / Product Display forms accidentally posted in this group
_OUTLET_VISIT_EXCLUDES = (
    "product display",
    "emergency outlet",
    "attacking stock outlet",
    "tour program outlet",
    "remark issues",
)

# Explicit Cooler Box 22L quantity patterns (applied AFTER Khmer digits -> ASCII)
_COOLER_PATTERNS = [
    # English: #Cooler Box: 2 / Cooler Box ::2 cooler Box / *Claim CoolerBox = 6 / Cooler Box: 4 ធុង
    re.compile(r"(?i)(?:#|\*)?\s*(?:claim\s+)?cooler\s*box(?:\s*22\s*l)?\s*[:៖：=\-]*\s*(\d{1,3})\b"),
    # Khmer with 22L / 22លីត្រ / 22លី: ធុងទឹកកក 22L: 2 / ធុង 22L : 4 / ធុង22លីត្រ8 / ធុង22លី2
    re.compile(r"(?i)ធុង(?:ទឹកកក|ទឹក)?\s*22\s*(?:l|លីត្រ|លី)\s*[:៖：=\-]*\s*(\d{1,3})\b"),
    # Khmer without 22L: ធុងទឹក=4 / ធុង 6 / ធុង2 / Remark : សៀវភៅ 6 ធុង 4
    re.compile(r"(?i)ធុង(?:ទឹកកក|ទឹក)?\s*[:៖：=\-]*\s*(\d{1,3})(?!\s*(?:l|លីត្រ|លី))\b"),
]

_WEDDING_BOOK_PATTERNS = [
    re.compile(r"(?i)(?:#|\*)?\s*wee?d+ing\s*book\s*[:៖：=\-]*\s*(\d{1,3})\b"),
    re.compile(r"(?i)(?:ថែម\s*)?សៀវភៅ(?:ចំណងដៃ)?\s*[:៖：=\-]*\s*(\d{1,3})\b"),
]

_PHONE_RE = re.compile(r"(?:\+?855|0)\d[\d\s\-/]{6,16}\d")

_BEER_LINE_RE = re.compile(
    r"(?i)(?:^|[\s\-\*\+•])(?:ស្រាបៀរ[^\d\n:=]*|cbl(?:\s*(?:ord|pint))?|cbc(?:\s*ord)?|cbb(?:\s*ord\s*bb)?|bbc)\s*[:៖：=\s]\s*[.\s]*(\d{1,4})(?!\d)"
)
_WATER_LINE_RE = re.compile(
    r"(?i)(?:^|[\s\-\*\+•])(?:ទឹក(?:សុទ្ធ|កម្ពុជា)?(?:\s*\d+\s*ml)?|c-?water(?:\s*\d+\s*ml)?|water(?:\s*\d+\s*(?:ml)?)?)\s*[:៖：=\s]\s*[.\s]*(\d{1,4})(?!\d)"
)
_SOFT_DRINK_LINE_RE = re.compile(
    r"(?i)(?:^|[\s\-\*\+•])(?:ភេសជ្ជៈ(?:[^\n:=]*?(?:\d+\s*ml)?)?|ize(?:\s*(?:cola|mix|250\s*ml|1500\s*ml|1\.5\s*ml)(?:\s*mix)?)?|c[\.\-\s]?cola(?:\s*250\s*ml)?|កម្ពុជាកូឡា(?:\s*250\s*ml)?|កូឡា|អាយ(?:កំប៉ុង|1\.5\s*ml|1500\s*ml)|វើក(?:\s*250\s*ml)?|វឹក|វីក|អិចប្រេស(?:\s*330\s*ml)?|អុីចប្រេះ)\s*[:៖：=\s]\s*[.\s]*(\d{1,4})(?!\d)"
)


@dataclass
class CoolerBoxReport:
    region: str = ""
    dealer: str = ""
    outlet_name: str = ""
    outlet_type: str = "WS"
    phone: str = ""
    posm: str = ""
    program: str = "Wedding"
    latitude: float | None = None
    longitude: float | None = None
    image: str = ""
    province: str = ""
    district: str = ""
    has: str = "No GPS & Photo"
    message_date: str = ""
    message_id: int | str = 0
    sender: str = ""
    telegram_id: str = ""
    topic_name: str = ""
    raw: str = ""
    day: str = ""
    month: str = ""
    total_cooler_box: int = 0
    dms_code: str = ""
    wedding_book: int = 0
    beer_ctns: int = 0
    water_ctns: int = 0
    soft_drink_ctns: int = 0
    photo_count: int = 0

    @property
    def key(self) -> str:
        return f"{self.dealer.upper()}|{self.message_id}"


def clean_text(text: str) -> str:
    cleaned = _ZERO_WIDTH_RE.sub("", text or "").replace("\u00a0", " ")
    return cleaned.replace("\r\n", "\n").replace("\r", "\n")


def khmer_digits_to_ascii(text: str) -> str:
    return clean_text(text).translate(_KHMER_DIGITS)


def _norm_key(raw_key: str) -> str:
    k = re.sub(r"[\*\s_]+", " ", raw_key.strip()).strip().casefold()
    if k in _FIELD_ALIASES:
        return _FIELD_ALIASES[k]
    k_compact = k.replace(" ", "")
    if k_compact in _FIELD_ALIASES:
        return _FIELD_ALIASES[k_compact]
    # Prefix checks for Khmer variants like ឈ្មោះម្ចាស់កម្មវិធី(...)
    if k.startswith("ឈ្មោះម្ចាស់កម្មវិធី") or k.startswith("ម្ចាស់កម្មពិធី"):
        return "host_name"
    if k.startswith("ឈ្មោះម៉ូយws") or k.startswith("ឈ្មោះws"):
        return "outlet_name"
    if k.startswith("តំបន់"):
        return "region"
    if k.startswith("ដេប៉ូ"):
        return "dealer"
    return ""


def _extract_fields(text: str) -> dict[str, str]:
    fields: dict[str, str] = {}
    cleaned = clean_text(text)
    for line in cleaned.split("\n"):
        stripped = line.strip()
        if not stripped:
            continue
        m = _FIELD_LINE_RE.match(stripped)
        if not m:
            continue
        canon = _norm_key(m.group(1))
        if not canon:
            continue
        val = m.group(2).strip().strip("*").strip()
        if canon not in fields or (not fields[canon] and val):
            fields[canon] = val
    return fields


def infer_region_dealer(
    region_text: str = "",
    dealer_text: str = "",
    topic_name: str = "",
    sender: str = "",
) -> tuple[str, str]:
    """Resolve Region and Dealer; Telegram forum Topic takes priority."""
    region = ""
    dealer = ""

    # 1. Telegram forum topic (e.g., R3-KTR4, R1-CA1, R5-CHK6) is authoritative
    if topic_name:
        topic_upper = topic_name.upper()
        m = _TOPIC_DEALER_RE.search(topic_upper)
        if m:
            t_reg, t_dlr = m.group(1).upper(), m.group(2).upper()
            if t_dlr in DEALER_TO_REGION:
                return DEALER_TO_REGION[t_dlr], t_dlr
            return t_reg, t_dlr
        for dm in _DEALER_ONLY_RE.finditer(topic_upper):
            cand = dm.group(1).upper()
            if cand in DEALER_TO_REGION:
                return DEALER_TO_REGION[cand], cand

    # 2. Explicit text fields (used for General topic or non-topic exports)
    if dealer_text:
        compact = re.sub(r"\s+", "", dealer_text.upper())
        m = _DEALER_ONLY_RE.search(compact)
        if m:
            dealer = m.group(1).upper()
    if region_text:
        m = _REGION_ONLY_RE.search(region_text.upper())
        if m:
            region = m.group(1).upper()

    # 3. Sender fallback
    if sender and (not region or not dealer):
        s_upper = sender.upper()
        m = _TOPIC_DEALER_RE.search(s_upper)
        if m:
            region = region or m.group(1).upper()
            dealer = dealer or m.group(2).upper()
        else:
            if not dealer:
                for dm in _DEALER_ONLY_RE.finditer(s_upper):
                    cand = dm.group(1).upper()
                    if cand in DEALER_TO_REGION:
                        dealer = cand
                        break
            if not region:
                rm = _REGION_ONLY_RE.search(s_upper)
                if rm:
                    region = rm.group(1).upper()

    # 4. Canonical region from known dealer
    if dealer and dealer in DEALER_TO_REGION:
        region = DEALER_TO_REGION[dealer]

    return region, dealer


def extract_cooler_box_qty(text: str) -> int:
    """Extract Cooler Box 22L quantity from English/Khmer text (0 if not stated)."""
    ascii_text = khmer_digits_to_ascii(text).replace("*", "")
    for pat in _COOLER_PATTERNS:
        m = pat.search(ascii_text)
        if m:
            try:
                val = int(m.group(1))
                if 0 < val <= 500:
                    return val
            except ValueError:
                pass
    return 0


def extract_wedding_book_qty(text: str) -> int:
    ascii_text = khmer_digits_to_ascii(text).replace("*", "")
    for pat in _WEDDING_BOOK_PATTERNS:
        m = pat.search(ascii_text)
        if m:
            try:
                val = int(m.group(1))
                if 0 < val <= 500:
                    return val
            except ValueError:
                pass
    return 0


def extract_drink_volumes(text: str) -> tuple[int, int, int]:
    """Return (beer_ctns, water_ctns, soft_drink_ctns) summed across lines."""
    ascii_text = khmer_digits_to_ascii(text).replace("*", "")
    beer = 0
    water = 0
    soft = 0
    for line in ascii_text.split("\n"):
        stripped = line.strip()
        if not stripped:
            continue
        low = stripped.casefold()
        if any(k in low for k in ("cooler", "ធុង", "សៀវភៅ", "phone", "tel", "ទូរស", "dms", "code", "ថ្ងៃទី", "date")):
            continue
        bm = _BEER_LINE_RE.search(stripped)
        if bm:
            beer += int(bm.group(1))
            continue
        wm = _WATER_LINE_RE.search(stripped)
        if wm:
            water += int(wm.group(1))
            continue
        sm = _SOFT_DRINK_LINE_RE.search(stripped)
        if sm:
            soft += int(sm.group(1))
    return beer, water, soft


def _detect_program(text: str, event_field: str = "") -> str:
    combined = f"{event_field} {text}".casefold()
    if any(k in combined for k in ("ឡើងផ្ទះ", "ឡើងគេហដ្ឋាន", "គេហដ្ធាន", "គេហដ្ឋាន")):
        return "Housewarming"
    if any(k in combined for k in ("ខួបកំណើត", "birthday")):
        return "Birthday"
    if any(k in combined for k in ("បុណ្យ", "គម្រប់ខួប")):
        return "Ceremony"
    if any(k in combined for k in ("អាពាហ៍ពិពាហ៍", "អាពាហ៍ពិពាហ័", "អាពាហ៍ពីពាហ៍", "រោងការ", "មង្គលការ", "កម្មពិធីការ", "កម្មការ", "កាត់ចំណងដៃ", "wedding", "weeding")):
        return "Wedding"
    return "Wedding POSM"


def _extract_phone(text: str, fields: dict[str, str]) -> str:
    ascii_text = khmer_digits_to_ascii(text).replace("*", "")
    lines = [ln.strip() for ln in ascii_text.split("\n") if ln.strip()]
    # 1. Prefer wedding / event customer phone (so multiple weddings at the same
    #    wholesale shop each carry their own customer phone instead of the shop Tel).
    for idx, ln in enumerate(lines):
        if any(k in ln for k in ("លេខរោងការ", "លេខម្ចាស់កម្មវិធី", "លេខទូរសព្ទ", "លេខទូរស័ព្ទ")):
            m = _PHONE_RE.search(ln)
            if m:
                return m.group(0).strip()
            if idx + 1 < len(lines):
                m2 = _PHONE_RE.search(lines[idx + 1])
                if m2:
                    return m2.group(0).strip()
    # 2. Fall back to outlet Phone / Tel field
    raw_phone = fields.get("phone", "").strip()
    if raw_phone and any(ch.isdigit() for ch in raw_phone):
        return khmer_digits_to_ascii(raw_phone)
    for idx, ln in enumerate(lines):
        low = ln.casefold()
        if "phone" in low or "tel" in low:
            m = _PHONE_RE.search(ln)
            if m:
                return m.group(0).strip()
            if idx + 1 < len(lines):
                m2 = _PHONE_RE.search(lines[idx + 1])
                if m2:
                    return m2.group(0).strip()
    # 3. Fallback: first Cambodia phone pattern in text (excluding 7-digit 90xxxxx DMS codes)
    for m in _PHONE_RE.finditer(ascii_text):
        digits = re.sub(r"\D", "", m.group(0))
        if 8 <= len(digits) <= 12:
            return m.group(0).strip()
    return ""


def _extract_outlet_name(text: str, fields: dict[str, str]) -> str:
    if fields.get("outlet_name"):
        return fields["outlet_name"].strip()
    # Check "ឈ្មោះ <name> (ម្ចាស់...)" without colon (KSV5 format)
    cleaned = clean_text(text)
    first_lines = [ln.strip() for ln in cleaned.split("\n") if ln.strip()]
    for ln in first_lines[:3]:
        m = re.match(r"^(?:ឈ្មោះ|outlet)\s+([^\n:=]+)$", ln, re.IGNORECASE)
        if m:
            val = m.group(1).strip()
            if val:
                return val
    # Fallback to host/groom/bride name if present
    if fields.get("host_name"):
        return fields["host_name"].strip()
    groom = fields.get("groom_name", "").strip()
    bride = fields.get("bride_name", "").strip()
    if groom or bride:
        return " & ".join(p for p in (groom, bride) if p)
    # Compact KSV5 format: first non-empty line is the outlet name (e.g. "វីរះស្រីចិន(st1)")
    if first_lines:
        first = first_lines[0]
        if not any(k in first.casefold() for k in ("region", "dealer", "តំបន់", "ដេប៉ូ", "កម្មវិធី", "ឆុតរោងការ", "order")):
            return first[:80]
    return ""


def is_cooler_box_report(text: str) -> bool:
    """Return True if message is a Wedding / Cooler Box 22L POSM report."""
    if not text or len(text.strip()) < 15:
        return False
    ascii_text = khmer_digits_to_ascii(text)
    low = ascii_text.casefold()

    has_cooler = extract_cooler_box_qty(ascii_text) > 0 or any(
        k in low for k in ("cooler box", "coolerbox", "ធុង 22l", "ធុង22l", "ធុងទឹកកក", "ធុង22លី")
    )
    has_wedding = any(
        k in low
        for k in (
            "អាពាហ៍ពិពាហ៍",
            "អាពាហ៍ពិពាហ័",
            "អាពាហ៍ពីពាហ៍",
            "រោងការ",
            "មង្គលការ",
            "ឡើងផ្ទះ",
            "ឡើងគេហដ្ឋាន",
            "គេហដ្ធាន",
            "ប្រភេទកម្មវិធី",
            "កម្មពិធីការ",
            "កម្មការ",
            "កូនកំលោះ",
            "កូនក្រមុំ",
            "ឈ្មោះws",
            "ឈ្មោះម៉ូយws",
            "ទិញពីwholesale",
            "ទិញពី wholesale",
            "កាត់ចំណងដៃ",
            "ពិធីបុណ្យ",
            "បុណ្យអភិសេក",
        )
    )

    # Exclude broadcast group announcements / instructions (e.g. "ជម្រាបសួរបងៗ SS,SO ... Group POSM នេះ...")
    fields = _extract_fields(ascii_text)
    if any(
        marker in low
        for marker in ("ជម្រាបសួរបងៗ", "group posm នេះ", "គឺតម្រូវអោយបង", "មិនមែនទម្លាក់ឯកសារ")
    ) and extract_cooler_box_qty(ascii_text) == 0 and "dms_code" not in fields:
        return False

    # Exclude daily Execution / Outlet Visit forms posted in wrong group
    if not has_cooler and not has_wedding:
        if any(ex in low for ex in _OUTLET_VISIT_EXCLUDES):
            return False

    if has_cooler or has_wedding:
        return True

    # Short wholesale DMS / Outlet form without explicit wedding keyword (e.g., KRT1 #54 or KSV5 order)
    if "dms_code" in fields and ("outlet_name" in fields or "dealer" in fields):
        return True
    if ("cbl" in low or "ស្រាបៀរ" in low) and ("order" in low or "ord" in low or "purchase" in low or "កេស" in low):
        return True
    return False


def _extract_coords_from_text(text: str) -> tuple[float | None, float | None]:
    for m in _LAT_LON_RE.finditer(text or ""):
        try:
            lat = float(m.group(1))
            lon = float(m.group(2))
        except ValueError:
            continue
        if 9.5 <= lat <= 15.0 and 102.0 <= lon <= 108.0:
            return lat, lon
    return None, None


def parse_cooler_box_report(
    text: str,
    *,
    topic_name: str = "",
    sender: str = "",
    telegram_id: str = "",
    message_date: datetime | None = None,
    message_id: int | str = 0,
    latitude: float | None = None,
    longitude: float | None = None,
    image_url: str = "",
    photo_count: int = 0,
    geo_resolver: Any = None,
) -> CoolerBoxReport | None:
    """Parse a Telegram message from POSM to Outlet Wedding into a CoolerBoxReport."""
    if not is_cooler_box_report(text):
        return None

    cleaned = clean_text(text).strip()
    fields = _extract_fields(cleaned)
    region, dealer = infer_region_dealer(
        region_text=fields.get("region", ""),
        dealer_text=fields.get("dealer", ""),
        topic_name=topic_name,
        sender=sender,
    )

    cooler_qty = extract_cooler_box_qty(cleaned)
    wedding_book = extract_wedding_book_qty(cleaned)
    beer_ctns, water_ctns, soft_ctns = extract_drink_volumes(cleaned)
    dms_code = re.sub(r"\D", "", khmer_digits_to_ascii(fields.get("dms_code", "")))
    outlet_name = _extract_outlet_name(cleaned, fields)
    phone = _extract_phone(cleaned, fields)
    program = _detect_program(cleaned, fields.get("event_type", ""))

    low = cleaned.casefold()
    outlet_type = (
        "WS"
        if (dms_code or "wholesale" in low or "ឈ្មោះws" in low or "ម៉ូយws" in low or "outlet" in low)
        else "Other Outlet"
    )

    posm_parts: list[str] = []
    if cooler_qty > 0:
        posm_parts.append(f"Cooler Box 22L: {cooler_qty}")
    if wedding_book > 0:
        posm_parts.append(f"Wedding Book: {wedding_book}")
    posm = ", ".join(posm_parts) if posm_parts else "Cooler Box 22L"

    lat, lon = latitude, longitude
    if lat is None or lon is None:
        t_lat, t_lon = _extract_coords_from_text(cleaned)
        if t_lat is not None and t_lon is not None:
            lat, lon = t_lat, t_lon

    province = ""
    district = ""
    if lat is not None and lon is not None and geo_resolver is not None:
        try:
            resolved = geo_resolver.resolve(lat, lon)
            province = getattr(resolved, "province", "") or ""
            district = getattr(resolved, "district", "") or ""
        except Exception:
            pass

    has_geo = lat is not None and lon is not None
    has_photo = photo_count > 0 or bool(image_url)
    if has_geo and has_photo:
        has_status = "Yes"
    elif has_photo:
        has_status = "No GPS"
    elif has_geo:
        has_status = "No Photo"
    else:
        has_status = "No GPS & Photo"

    dt_str = message_date.strftime("%Y-%m-%d %H:%M:%S") if message_date else ""
    day_str = message_date.strftime("%d") if message_date else ""
    month_str = message_date.strftime("%b") if message_date else ""

    return CoolerBoxReport(
        region=region,
        dealer=dealer,
        outlet_name=outlet_name,
        outlet_type=outlet_type,
        phone=phone,
        posm=posm,
        program=program,
        latitude=lat,
        longitude=lon,
        image=image_url,
        province=province,
        district=district,
        has=has_status,
        message_date=dt_str,
        message_id=message_id,
        sender=sender.strip(),
        telegram_id=str(telegram_id or "").strip(),
        topic_name=topic_name.strip(),
        raw=cleaned,
        day=day_str,
        month=month_str,
        total_cooler_box=cooler_qty,
        dms_code=dms_code,
        wedding_book=wedding_book,
        beer_ctns=beer_ctns,
        water_ctns=water_ctns,
        soft_drink_ctns=soft_ctns,
        photo_count=photo_count,
    )


def _richness_score(r: CoolerBoxReport) -> tuple[int, int, int, int, int, int]:
    return (
        1 if (r.latitude is not None and r.longitude is not None) else 0,
        1 if (r.photo_count > 0 or r.image) else 0,
        1 if r.total_cooler_box > 0 else 0,
        1 if r.dms_code else 0,
        1 if r.telegram_id else 0,
        len(r.raw),
    )


def _content_fingerprint(r: CoolerBoxReport) -> str:
    """Normalize raw text ignoring Markdown markers and whitespace for exact-duplicate detection."""
    norm = khmer_digits_to_ascii(r.raw).replace("*", "").replace("_", "")
    return re.sub(r"\s+", " ", norm).strip().casefold()


def deduplicate_cooler_box_reports(reports: list[CoolerBoxReport]) -> list[CoolerBoxReport]:
    """Deduplicate reports by (topic, message_id) AND by normalized content signature.

    Preserves legitimate separate weddings at the same wholesale outlet (different
    couples/phones/event dates/quantities), while removing album-ID duplicates and
    identical reposts.
    """
    # Pass 1: by (topic, message_id)
    by_id: dict[tuple[str, ...], CoolerBoxReport] = {}
    id_order: list[tuple[str, ...]] = []
    for r in reports:
        if r.message_id:
            key = ("id", r.topic_name.upper(), str(r.message_id))
        else:
            key = (
                "fallback",
                r.region.upper(),
                r.dealer.upper(),
                r.dms_code,
                r.outlet_name.casefold(),
                r.message_date[:10],
            )
        existing = by_id.get(key)
        if existing is None:
            by_id[key] = r
            id_order.append(key)
        elif _richness_score(r) > _richness_score(existing):
            by_id[key] = r

    # Pass 2: by (dealer, normalized raw content) so album-ID shifts (e.g. 306 vs 307)
    # and identical reposts never create duplicate rows.
    by_content: dict[tuple[str, ...], CoolerBoxReport] = {}
    content_order: list[tuple[str, ...]] = []
    for k in id_order:
        r = by_id[k]
        fp = _content_fingerprint(r)
        if fp:
            ckey = ("content", r.dealer.upper(), fp)
        else:
            ckey = (
                "outlet_day",
                r.dealer.upper(),
                r.outlet_name.strip().casefold(),
                re.sub(r"\D", "", r.phone),
                r.message_date[:10],
                str(r.total_cooler_box),
            )
        existing = by_content.get(ckey)
        if existing is None:
            by_content[ckey] = r
            content_order.append(ckey)
        elif _richness_score(r) > _richness_score(existing):
            by_content[ckey] = r

    return [by_content[ck] for ck in content_order]


def _flatten_json_text(t: Any) -> str:
    if isinstance(t, str):
        return t
    if isinstance(t, list):
        parts: list[str] = []
        for item in t:
            if isinstance(item, str):
                parts.append(item)
            elif isinstance(item, dict):
                parts.append(str(item.get("text", "")))
        return "".join(parts)
    return ""


def _strip_user_prefix(raw_id: Any) -> str:
    s = str(raw_id or "").strip()
    m = re.search(r"(\d+)$", s)
    return m.group(1) if m else ""


def parse_telegram_json_export(
    json_path: str | Path,
    *,
    from_date: date | None = None,
    to_date: date | None = None,
    geo_resolver: Any = None,
) -> list[CoolerBoxReport]:
    """Parse a Telegram Desktop result.json export for POSM to Outlet Wedding."""
    data = json.loads(Path(json_path).read_text(encoding="utf-8"))
    chat_id = str(data.get("id", "")).strip()
    msgs = data.get("messages", [])

    topics: dict[int, str] = {}
    by_id: dict[int, dict[str, Any]] = {}
    for m in msgs:
        mid = m.get("id")
        if mid is not None:
            by_id[int(mid)] = m
        if m.get("type") == "service" and m.get("action") == "topic_created":
            topics[int(mid)] = str(m.get("title", "")).strip()

    def resolve_topic(m: dict[str, Any]) -> tuple[int | None, str]:
        cur: dict[str, Any] | None = m
        seen: set[int] = set()
        while cur is not None:
            mid = cur.get("id")
            if mid is not None and int(mid) in topics:
                return int(mid), topics[int(mid)]
            rep = cur.get("reply_to_message_id")
            if rep is None or int(rep) in seen:
                break
            seen.add(int(rep))
            if int(rep) in topics:
                return int(rep), topics[int(rep)]
            cur = by_id.get(int(rep))
        return None, "General"

    # Index locations by reply_to and by (topic_id, sender_id)
    loc_by_reply: dict[int, dict[str, Any]] = {}
    locs_by_sender: dict[tuple[int | None, str], list[dict[str, Any]]] = {}
    for m in msgs:
        if m.get("type") != "message":
            continue
        loc = m.get("location_information")
        if not isinstance(loc, dict):
            continue
        tid, _ = resolve_topic(m)
        rep = m.get("reply_to_message_id")
        if rep is not None:
            loc_by_reply.setdefault(int(rep), m)
        sid = _strip_user_prefix(m.get("from_id"))
        locs_by_sender.setdefault((tid, sid), []).append(m)

    used_locs: set[int] = set()
    reports: list[CoolerBoxReport] = []

    for m in msgs:
        if m.get("type") != "message":
            continue
        text = _flatten_json_text(m.get("text", "")).strip()
        if not is_cooler_box_report(text):
            continue

        dt_raw = str(m.get("date", "")).strip()
        msg_dt: datetime | None = None
        if dt_raw:
            try:
                msg_dt = datetime.fromisoformat(dt_raw.replace("Z", "+00:00")).replace(tzinfo=None)
            except ValueError:
                msg_dt = None
        if msg_dt is not None:
            if from_date is not None and msg_dt.date() < from_date:
                continue
            if to_date is not None and msg_dt.date() > to_date:
                continue

        tid, tname = resolve_topic(m)
        mid = int(m["id"])
        sender = str(m.get("forwarded_from") or m.get("from") or "").strip()
        tg_id = _strip_user_prefix(m.get("from_id"))
        has_media = bool(m.get("photo") or m.get("file") or m.get("media_type"))

        # Pair location if available
        lat: float | None = None
        lon: float | None = None
        paired_loc = loc_by_reply.get(mid)
        if paired_loc is not None and int(paired_loc["id"]) in used_locs:
            paired_loc = None
        if paired_loc is None and msg_dt is not None:
            best_diff = 601.0
            for cand in locs_by_sender.get((tid, tg_id), []):
                cid = int(cand["id"])
                if cid in used_locs:
                    continue
                try:
                    c_dt = datetime.fromisoformat(str(cand.get("date", "")).replace("Z", "+00:00")).replace(tzinfo=None)
                except ValueError:
                    continue
                diff = abs((c_dt - msg_dt).total_seconds())
                if diff <= 600.0 and diff < best_diff:
                    best_diff = diff
                    paired_loc = cand
        if paired_loc is not None:
            used_locs.add(int(paired_loc["id"]))
            loc_info = paired_loc.get("location_information") or {}
            if loc_info.get("latitude") is not None and loc_info.get("longitude") is not None:
                lat = float(loc_info["latitude"])
                lon = float(loc_info["longitude"])

        if chat_id:
            image_url = f"https://t.me/c/{chat_id}/{tid}/{mid}" if tid else f"https://t.me/c/{chat_id}/{mid}"
        else:
            image_url = ""

        rep = parse_cooler_box_report(
            text,
            topic_name=tname,
            sender=sender,
            telegram_id=tg_id,
            message_date=msg_dt,
            message_id=mid,
            latitude=lat,
            longitude=lon,
            image_url=image_url if has_media else "",
            photo_count=1 if has_media else 0,
            geo_resolver=geo_resolver,
        )
        if rep is not None:
            reports.append(rep)

    return deduplicate_cooler_box_reports(reports)
