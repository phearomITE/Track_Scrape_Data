"""Parser for CMFB x Special Block from Field (Red Beer / បៀរក្រហម) reports.

Handles the exact field template:
    ពត៌មានត្រូវការ សម្រាប់បៀរក្រហម
    ——————
    Region: R3
    Dealer: TPG2
    Outlet Name: Hea Chomroeun
    Phone: 0977000538
    Volume GB Original per month: 500ctns/month
    Movement GB Orginal: 10
    Volume CB Premium per month: 0
    Movement CB Premium: 0

Plus spelling variations (Original/Orginal, Khmer numerals, colons, extra fields).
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
    "area": "region",
    "តំបន់": "region",
    "តំបន់(region)": "region",
    "dealer": "dealer",
    "ដេប៉ូ": "dealer",
    "ដេប៉ូ(dealer)": "dealer",
    "dms": "dms_code",
    "dms code": "dms_code",
    "dmscode": "dms_code",
    "outlet code": "dms_code",
    "outletcode": "dms_code",
    "outlet name": "outlet_name",
    "outletname": "outlet_name",
    "outlet": "outlet_name",
    "shop name": "outlet_name",
    "name": "outlet_name",
    "ឈ្មោះហាង": "outlet_name",
    "ឈ្មោះ": "outlet_name",
    "phone": "phone",
    "phone number": "phone",
    "phonenumber": "phone",
    "tel": "phone",
    "tel.": "phone",
    "telephone": "phone",
    "contact": "phone",
    "លេខទូរស័ព្ទ": "phone",
    "លេខទូរសព្ទ": "phone",
    # GB Original Volume
    "volume gb original per month": "volume_gb_original",
    "volume gb orginal per month": "volume_gb_original",
    "volume gb original/month": "volume_gb_original",
    "volume gb orginal/month": "volume_gb_original",
    "volume gb original": "volume_gb_original",
    "volume gb orginal": "volume_gb_original",
    "vol gb original per month": "volume_gb_original",
    "vol gb orginal per month": "volume_gb_original",
    "vol gb original": "volume_gb_original",
    "vol gb orginal": "volume_gb_original",
    "gb original per month": "volume_gb_original",
    "gb orginal per month": "volume_gb_original",
    "gb original": "volume_gb_original",
    "gb orginal": "volume_gb_original",
    # GB Original Movement
    "movement gb original": "movement_gb_original",
    "movement gb orginal": "movement_gb_original",
    "movement gb original per month": "movement_gb_original",
    "movement gb orginal per month": "movement_gb_original",
    "move gb original": "movement_gb_original",
    "move gb orginal": "movement_gb_original",
    # CB Premium Volume
    "volume cb premium per month": "volume_cb_premium",
    "volume cb premium/month": "volume_cb_premium",
    "volume cb premium": "volume_cb_premium",
    "vol cb premium per month": "volume_cb_premium",
    "vol cb premium": "volume_cb_premium",
    "cb premium per month": "volume_cb_premium",
    "cb premium": "volume_cb_premium",
    # CB Premium Movement
    "movement cb premium": "movement_cb_premium",
    "movement cb premium per month": "movement_cb_premium",
    "move cb premium": "movement_cb_premium",
    "remark": "remark",
    "remarks": "remark",
    "note": "remark",
}

_FIELD_LINE_RE = re.compile(
    r"^\s*[\*\-_•●▪+]*\s*([A-Za-z\u1780-\u17FF][^:៖：=\n]{0,55}?)\s*[:៖：=]+\s*(.*)$"
)

_METRIC_KEYS = {
    "volume_gb_original",
    "movement_gb_original",
    "volume_cb_premium",
    "movement_cb_premium",
}


@dataclass
class SpecialBlockReport:
    region: str = ""
    dealer: str = ""
    dms_code: str = ""
    outlet_name: str = ""
    phone: str = ""
    volume_gb_original: int = 0
    movement_gb_original: int = 0
    volume_cb_premium: int = 0
    movement_cb_premium: int = 0
    remark: str = ""
    latitude: float | None = None
    longitude: float | None = None
    image_url: str = ""
    geo_province: str = ""
    geo_district: str = ""
    has_status: str = "No GPS & Photo"
    message_date: datetime | None = None
    message_id: str = ""
    sender: str = ""
    telegram_id: str = ""
    topic_name: str = ""
    photo_count: int = 0
    raw_text: str = ""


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
    # Flexible substring matching for slight typos in GB Original / CB Premium labels
    if "gb" in k and ("orig" in k or "orgin" in k or "org" in k):
        return "movement_gb_original" if "mov" in k else "volume_gb_original"
    if "cb" in k and "prem" in k:
        return "movement_cb_premium" if "mov" in k else "volume_cb_premium"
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


def _parse_qty(raw: str) -> int:
    ascii_val = khmer_digits_to_ascii(raw or "").replace("*", "").replace(",", "")
    m = re.search(r"\d+", ascii_val)
    if not m:
        return 0
    try:
        return int(m.group(0))
    except ValueError:
        return 0


def infer_region_dealer(
    region_text: str = "",
    dealer_text: str = "",
    topic_name: str = "",
    sender: str = "",
) -> tuple[str, str]:
    """Resolve Region and Dealer; Telegram forum Topic takes priority when present."""
    region = ""
    dealer = ""

    # 1. Authoritative Topic name (if group uses dealer topics)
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

    # 2. Explicit text fields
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

    if dealer and dealer in DEALER_TO_REGION:
        region = DEALER_TO_REGION[dealer]

    return region, dealer


def is_special_block_report(text: str) -> bool:
    """Return True if message looks like a Special Block from Field (បៀរក្រហម) report."""
    if not text or len(text.strip()) < 15:
        return False
    cleaned = clean_text(text)
    low = cleaned.casefold()
    fields = _extract_fields(cleaned)

    metric_hits = sum(1 for k in fields if k in _METRIC_KEYS)
    if metric_hits >= 1:
        return True
    has_header = any(
        tok in low
        for tok in ("សម្រាប់បៀរក្រហម", "បៀរក្រហម", "ពត៌មានត្រូវការ", "special block", "gb original", "gb orginal", "cb premium")
    )
    if has_header and len(fields) >= 2:
        return True
    if "outlet_name" in fields and ("dealer" in fields or "phone" in fields) and len(fields) >= 3:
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


def parse_special_block_report(
    text: str,
    *,
    topic_name: str = "",
    sender: str = "",
    telegram_id: str = "",
    message_date: datetime | None = None,
    message_id: str = "",
    latitude: float | None = None,
    longitude: float | None = None,
    image_url: str = "",
    photo_count: int = 0,
    geo_resolver: Any = None,
) -> SpecialBlockReport | None:
    """Parse a CMFB x Special Block from Field message into a SpecialBlockReport."""
    if not is_special_block_report(text):
        return None

    cleaned = clean_text(text).strip()
    fields = _extract_fields(cleaned)
    region, dealer = infer_region_dealer(
        region_text=fields.get("region", ""),
        dealer_text=fields.get("dealer", ""),
        topic_name=topic_name,
        sender=sender,
    )

    lat, lon = latitude, longitude
    if lat is None or lon is None:
        t_lat, t_lon = _extract_coords_from_text(cleaned)
        if t_lat is not None and t_lon is not None:
            lat, lon = t_lat, t_lon

    geo_prov = ""
    geo_dist = ""
    if lat is not None and lon is not None and geo_resolver is not None:
        try:
            resolved = geo_resolver.resolve(lat, lon)
            geo_prov = getattr(resolved, "province", "") or ""
            geo_dist = getattr(resolved, "district", "") or ""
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

    return SpecialBlockReport(
        region=region,
        dealer=dealer,
        dms_code=re.sub(r"\D", "", khmer_digits_to_ascii(fields.get("dms_code", ""))),
        outlet_name=fields.get("outlet_name", "").strip(),
        phone=khmer_digits_to_ascii(fields.get("phone", "")).strip(),
        volume_gb_original=_parse_qty(fields.get("volume_gb_original", "")),
        movement_gb_original=_parse_qty(fields.get("movement_gb_original", "")),
        volume_cb_premium=_parse_qty(fields.get("volume_cb_premium", "")),
        movement_cb_premium=_parse_qty(fields.get("movement_cb_premium", "")),
        remark=fields.get("remark", "").strip(),
        latitude=lat,
        longitude=lon,
        image_url=image_url,
        geo_province=geo_prov,
        geo_district=geo_dist,
        has_status=has_status,
        message_date=message_date,
        message_id=str(message_id or "").strip(),
        sender=sender.strip(),
        telegram_id=str(telegram_id or "").strip(),
        topic_name=topic_name.strip(),
        photo_count=photo_count,
        raw_text=cleaned,
    )


def _richness_score(r: SpecialBlockReport) -> tuple[int, int, int, int, int]:
    return (
        1 if (r.latitude is not None and r.longitude is not None) else 0,
        1 if (r.photo_count > 0 or r.image_url) else 0,
        1 if (r.volume_gb_original or r.movement_gb_original or r.volume_cb_premium or r.movement_cb_premium) else 0,
        1 if r.telegram_id else 0,
        len(r.raw_text),
    )


def _content_fingerprint(r: SpecialBlockReport) -> str:
    norm = khmer_digits_to_ascii(r.raw_text).replace("*", "").replace("_", "")
    return re.sub(r"\s+", " ", norm).strip().casefold()


def deduplicate_special_block_reports(
    reports: list[SpecialBlockReport],
) -> list[SpecialBlockReport]:
    """Deduplicate by (topic, message_id), keeping the richest record."""
    by_key: dict[tuple[str, ...], SpecialBlockReport] = {}
    order: list[tuple[str, ...]] = []

    for r in reports:
        if r.message_id:
            key = ("id", r.topic_name.upper(), r.message_id)
        else:
            dt_str = r.message_date.strftime("%Y-%m-%d") if r.message_date else ""
            key = ("fallback", r.region.upper(), r.dealer.upper(), r.outlet_name.casefold(), r.phone, dt_str)
        existing = by_key.get(key)
        if existing is None:
            by_key[key] = r
            order.append(key)
        elif _richness_score(r) > _richness_score(existing):
            by_key[key] = r

    return [by_key[k] for k in order]


def _flatten_json_text(t: Any) -> str:
    if isinstance(t, str):
        return t
    if isinstance(t, list):
        return "".join(x if isinstance(x, str) else str(x.get("text", "")) for x in t if isinstance(x, (str, dict)))
    return ""


def _strip_user_prefix(raw_id: Any) -> str:
    m = re.search(r"(\d+)$", str(raw_id or "").strip())
    return m.group(1) if m else ""


def parse_special_block_json_export(
    json_path: str | Path,
    *,
    from_date: date | None = None,
    to_date: date | None = None,
    geo_resolver: Any = None,
) -> list[SpecialBlockReport]:
    """Parse a Telegram Desktop result.json export for CMFB x Special Block from Field."""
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
        return None, ""

    reports: list[SpecialBlockReport] = []
    for m in msgs:
        if m.get("type") != "message":
            continue
        text = _flatten_json_text(m.get("text", "")).strip()
        if not is_special_block_report(text):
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
        image_url = (
            (f"https://t.me/c/{chat_id}/{tid}/{mid}" if tid else f"https://t.me/c/{chat_id}/{mid}")
            if (chat_id and has_media)
            else ""
        )
        rep = parse_special_block_report(
            text,
            topic_name=tname,
            sender=sender,
            telegram_id=tg_id,
            message_date=msg_dt,
            message_id=str(mid),
            image_url=image_url,
            photo_count=1 if has_media else 0,
            geo_resolver=geo_resolver,
        )
        if rep is not None:
            reports.append(rep)

    return deduplicate_special_block_reports(reports)
