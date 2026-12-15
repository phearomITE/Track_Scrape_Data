"""Parser for Signage-Structure Wall Banner Telegram reports."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any

from .gp_so_roster import DEALER_TO_REGION

ZERO_WIDTH_RE = re.compile(r"[\u200b\u200c\u200d\ufeff]")
TOPIC_DEALER_RE = re.compile(r"(?i)\b(R[1-8])\s*[-_ /.]+\s*([A-Z]{2,5}\d+)\b")
DEALER_ONLY_RE = re.compile(r"(?i)\b([A-Z]{2,5}\d+)\b")
REGION_ONLY_RE = re.compile(r"(?i)\b(R[1-8])\b")
LAT_LON_RE = re.compile(r"(-?\d{1,2}\.\d{3,})\s*[,\s]\s*(-?\d{2,3}\.\d{3,})")

# Recognised field labels -> canonical key
_FIELD_ALIASES: dict[str, str] = {
    "region": "region",
    "reg": "region",
    "area": "region",
    "dealer": "dealer",
    "so": "dealer",
    "sales office": "dealer",
    "dmscode": "dms_code",
    "dms code": "dms_code",
    "dms": "dms_code",
    "outlet code": "dms_code",
    "outletcode": "dms_code",
    "code": "dms_code",
    "customer code": "dms_code",
    "outlet name": "outlet_name",
    "outletname": "outlet_name",
    "shop name": "outlet_name",
    "shopname": "outlet_name",
    "name": "outlet_name",
    "telephone": "telephone",
    "tel": "telephone",
    "phone": "telephone",
    "phone number": "telephone",
    "phonenumber": "telephone",
    "contact": "telephone",
    "outlet type": "outlet_type",
    "outlettype": "outlet_type",
    "channel": "channel_type",
    "channel type": "channel_type",
    "channeltype": "channel_type",
    "type": "outlet_type",
    "request type": "request_type",
    "requesttype": "request_type",
    "request": "request_type",
    "req type": "request_type",
    "signage type": "signage_type",
    "signagetype": "signage_type",
    "signage": "signage_type",
    "banner type": "signage_type",
    "bannertype": "signage_type",
    "brand": "brand",
    "brands": "brand",
    "size": "size",
    "volume": "volume",
    "face": "face",
    "faces": "face",
    "qty": "face",
    "quantity": "face",
    "village": "village",
    "villages": "village",
    "ភូមិ": "village",
    "commune": "commune",
    "communes": "commune",
    "communce": "commune",
    "comune": "commune",
    "ឃុំ": "commune",
    "សង្កាត់": "commune",
    "district": "district",
    "districts": "district",
    "ស្រុក": "district",
    "ខណ្ឌ": "district",
    "province": "province",
    "provinces": "province",
    "ខេត្ត": "province",
    "រាជធានី": "province",
    "remark": "remark",
    "remarks": "remark",
    "note": "remark",
}

_FIELD_LINE_RE = re.compile(
    r"^\s*[\*\-_•●▪]*\s*([A-Za-z\u1780-\u17FF][A-Za-z0-9\u1780-\u17FF\s/._\*-]{0,35}?)\s*[:៖：=\-]\s*(.*)$"
)

_CORE_SIGNAGE_KEYS = {
    "dms_code",
    "outlet_name",
    "telephone",
    "outlet_type",
    "channel_type",
    "request_type",
    "signage_type",
    "brand",
    "size",
    "face",
    "village",
    "commune",
    "district",
    "province",
}


@dataclass
class SignageReport:
    region: str = ""
    dealer: str = ""
    dms_code: str = ""
    outlet_name: str = ""
    telephone: str = ""
    outlet_type: str = ""
    request_type: str = ""
    signage_type: str = ""
    brand: str = ""
    face: int = 1
    face_raw: str = ""
    village: str = ""
    commune: str = ""
    district: str = ""
    province: str = ""
    latitude: float | None = None
    longitude: float | None = None
    image_url: str = ""
    geo_province: str = ""
    geo_district: str = ""
    geo_commune: str = ""
    has_status: str = "No GPS & Photo"
    message_date: datetime | None = None
    message_id: str = ""
    sender: str = ""
    telegram_id: str = ""
    topic_name: str = ""
    photo_count: int = 0
    remark: str = ""
    raw_text: str = ""
    extra: dict[str, str] = field(default_factory=dict)

    @property
    def resolved_province(self) -> str:
        return self.geo_province or self.province

    @property
    def resolved_district(self) -> str:
        return self.geo_district or self.district

    @property
    def resolved_commune(self) -> str:
        return self.geo_commune or self.commune


def _clean_text(text: str) -> str:
    cleaned = ZERO_WIDTH_RE.sub("", text or "").replace("\u00a0", " ")
    return cleaned.replace("\r\n", "\n").replace("\r", "\n")


def _norm_key(raw_key: str) -> str:
    k = re.sub(r"[\*\s_]+", " ", raw_key.strip()).strip().casefold()
    if k in _FIELD_ALIASES:
        return _FIELD_ALIASES[k]
    k_compact = k.replace(" ", "")
    return _FIELD_ALIASES.get(k_compact, "")


def _extract_fields(text: str) -> dict[str, str]:
    fields: dict[str, str] = {}
    cleaned = _clean_text(text)
    for line in cleaned.split("\n"):
        stripped = line.strip()
        if not stripped:
            continue
        m = _FIELD_LINE_RE.match(stripped)
        if not m:
            continue
        raw_key, raw_val = m.group(1), m.group(2)
        canon = _norm_key(raw_key)
        if not canon:
            continue
        val = raw_val.strip().strip("*").strip()
        # Keep first non-empty value if duplicated, or overwrite empty
        if canon not in fields or (not fields[canon] and val):
            fields[canon] = val
    return fields


def _normalize_outlet_type(raw: str) -> str:
    val = (raw or "").strip()
    if not val:
        return ""
    compact = re.sub(r"[\s/._-]+", "", val).upper()
    if compact == "DS":
        return "DS"
    if compact == "WS":
        return "WS"
    if compact in {"RT", "RETAIL"}:
        return "RT"
    if compact in {"OTHER", "OTHEROUTLET"}:
        return "Other"
    return val


def _parse_face(raw: str) -> int:
    text = (raw or "").strip()
    if not text:
        return 1
    m = re.search(r"\d+", text)
    if not m:
        return 1
    val = int(m.group(0))
    return val if val > 0 else 1


def _extract_coords_from_text(text: str) -> tuple[float | None, float | None]:
    for m in LAT_LON_RE.finditer(text or ""):
        try:
            lat = float(m.group(1))
            lon = float(m.group(2))
        except ValueError:
            continue
        if 9.5 <= lat <= 15.0 and 102.0 <= lon <= 108.0:
            return lat, lon
    return None, None


def infer_region_dealer(
    region_text: str = "",
    dealer_text: str = "",
    topic_name: str = "",
    sender: str = "",
) -> tuple[str, str]:
    region = ""
    dealer = ""

    # 1. Telegram forum topic (e.g., R1-CA3, R7-SNL6, R1/CA3, or SNL6) is
    #    authoritative whenever it identifies a dealer so copy-pasted text
    #    cannot misroute rows.
    if topic_name:
        topic_upper = topic_name.upper()
        m = TOPIC_DEALER_RE.search(topic_upper)
        if m:
            topic_reg, topic_dlr = m.group(1).upper(), m.group(2).upper()
            if topic_dlr in DEALER_TO_REGION:
                dealer = topic_dlr
                region = DEALER_TO_REGION[topic_dlr]
            else:
                region = topic_reg
                dealer = topic_dlr
        else:
            for dm in DEALER_ONLY_RE.finditer(topic_upper):
                cand = dm.group(1).upper()
                if cand in DEALER_TO_REGION:
                    dealer = cand
                    region = DEALER_TO_REGION[cand]
                    break

    # 2. Explicit text fields (used for General topic or non-topic transcripts)
    if not dealer and dealer_text:
        m = DEALER_ONLY_RE.search(dealer_text.upper())
        if m:
            dealer = m.group(1).upper()
    if not region and region_text:
        m = REGION_ONLY_RE.search(region_text.upper())
        if m:
            region = m.group(1).upper()

    # 3. Sender name fallback (e.g., "BOEURN POV (R1-CA7)" or "Lim Longdy R1_SO-CA7")
    if sender and (not region or not dealer):
        m = TOPIC_DEALER_RE.search(sender.upper())
        if m:
            region = region or m.group(1).upper()
            dealer = dealer or m.group(2).upper()
        else:
            if not dealer:
                dm = DEALER_ONLY_RE.search(sender.upper())
                if dm and dm.group(1).upper() in DEALER_TO_REGION:
                    dealer = dm.group(1).upper()
            if not region:
                rm = REGION_ONLY_RE.search(sender.upper())
                if rm:
                    region = rm.group(1).upper()

    # 4. Roster lookup from dealer (canonical region for known dealers)
    if dealer and dealer in DEALER_TO_REGION:
        region = DEALER_TO_REGION[dealer]

    return region, dealer


def is_signage_report(text: str) -> bool:
    """Return True if text looks like a Signage-Structure Wall Banner form."""
    if not text or not text.strip():
        return False
    fields = _extract_fields(text)
    core_hits = sum(1 for k in fields if k in _CORE_SIGNAGE_KEYS)
    if core_hits >= 3:
        return True
    if ("signage_type" in fields or "request_type" in fields or "dms_code" in fields) and core_hits >= 2:
        return True
    return False


def parse_signage_report(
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
) -> SignageReport | None:
    """Parse a Signage-Structure Wall Banner message into a SignageReport."""
    if not is_signage_report(text):
        return None

    fields = _extract_fields(text)
    region, dealer = infer_region_dealer(
        region_text=fields.get("region", ""),
        dealer_text=fields.get("dealer", ""),
        topic_name=topic_name,
        sender=sender,
    )

    lat, lon = latitude, longitude
    if lat is None or lon is None:
        t_lat, t_lon = _extract_coords_from_text(text)
        if t_lat is not None and t_lon is not None:
            lat, lon = t_lat, t_lon

    geo_prov = ""
    geo_dist = ""
    geo_comm = ""
    if lat is not None and lon is not None and geo_resolver is not None:
        try:
            resolved = geo_resolver.resolve(lat, lon)
            geo_prov = getattr(resolved, "province", "") or ""
            geo_dist = getattr(resolved, "district", "") or ""
            geo_comm = getattr(resolved, "commune", "") or ""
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

    face_raw = fields.get("face", "")
    face = _parse_face(face_raw)

    outlet_type_raw = fields.get("outlet_type", "").strip()
    signage_type_raw = fields.get("signage_type", "").strip()
    channel_type_raw = fields.get("channel_type", "").strip()
    if channel_type_raw:
        low_ch = channel_type_raw.casefold()
        if any(tok in low_ch for tok in ("banner", "signage", "structure", "wall", "sign", "skin")):
            if not signage_type_raw:
                signage_type_raw = channel_type_raw
        elif not outlet_type_raw:
            outlet_type_raw = channel_type_raw

    return SignageReport(
        region=region,
        dealer=dealer,
        dms_code=fields.get("dms_code", "").strip(),
        outlet_name=fields.get("outlet_name", "").strip(),
        telephone=fields.get("telephone", "").strip(),
        outlet_type=_normalize_outlet_type(outlet_type_raw),
        request_type=fields.get("request_type", "").strip(),
        signage_type=signage_type_raw,
        brand=fields.get("brand", "").strip(),
        face=face,
        face_raw=face_raw,
        village=fields.get("village", "").strip(),
        commune=fields.get("commune", "").strip(),
        district=fields.get("district", "").strip(),
        province=fields.get("province", "").strip(),
        latitude=lat,
        longitude=lon,
        image_url=image_url,
        geo_province=geo_prov,
        geo_district=geo_dist,
        geo_commune=geo_comm,
        has_status=has_status,
        message_date=message_date,
        message_id=str(message_id or "").strip(),
        sender=sender.strip(),
        telegram_id=str(telegram_id or "").strip(),
        topic_name=topic_name.strip(),
        photo_count=photo_count,
        remark=fields.get("remark", "").strip(),
        raw_text=_clean_text(text).strip(),
    )


_TRANSCRIPT_HDR_RE = re.compile(
    r"^\[(\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}(?::\d{2})?)\]\s*(?:\[Topic:\s*([^\]]+)\]\s*)?([^:]+):\s*(.*)$"
)


def parse_signage_chat_transcript(
    transcript: str,
    *,
    geo_resolver: Any = None,
) -> list[SignageReport]:
    """Parse a text chat transcript (used by --sample-data and --chat-file)."""
    blocks: list[dict[str, Any]] = []
    current: dict[str, Any] | None = None

    for line in _clean_text(transcript).split("\n"):
        m = _TRANSCRIPT_HDR_RE.match(line)
        if m:
            if current is not None:
                blocks.append(current)
            ts_str, topic, sender, first_body = m.groups()
            dt = None
            for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
                try:
                    dt = datetime.strptime(ts_str.strip(), fmt)
                    break
                except ValueError:
                    pass
            current = {
                "date": dt,
                "topic": (topic or "").strip(),
                "sender": sender.strip(),
                "lines": [first_body] if first_body else [],
            }
        elif current is not None:
            current["lines"].append(line)

    if current is not None:
        blocks.append(current)

    reports: list[SignageReport] = []
    for idx, blk in enumerate(blocks):
        body = "\n".join(blk["lines"]).strip()
        if not is_signage_report(body):
            continue

        lat: float | None = None
        lon: float | None = None
        photo_count = 0
        image_url = ""

        # Look ahead at immediate next block(s) from same sender or topic for Location / Photo
        for look_idx in range(idx + 1, min(idx + 3, len(blocks))):
            nxt = blocks[look_idx]
            nxt_body = "\n".join(nxt["lines"]).strip()
            if is_signage_report(nxt_body):
                break
            if nxt["topic"] and blk["topic"] and nxt["topic"] != blk["topic"]:
                continue
            if "location:" in nxt_body.casefold() or LAT_LON_RE.search(nxt_body):
                c_lat, c_lon = _extract_coords_from_text(nxt_body)
                if c_lat is not None and lat is None:
                    lat, lon = c_lat, c_lon
            if "photo:" in nxt_body.casefold() or "http" in nxt_body.casefold():
                photo_count += 1
                url_m = re.search(r"https?://\S+", nxt_body)
                if url_m and not image_url:
                    image_url = url_m.group(0)

        # Also check current block lines for Location / Photo metadata
        for ln in blk["lines"]:
            low = ln.strip().casefold()
            if low.startswith("photo:"):
                photo_count += 1
                url_m = re.search(r"https?://\S+", ln)
                if url_m and not image_url:
                    image_url = url_m.group(0)
            elif low.startswith("location:"):
                c_lat, c_lon = _extract_coords_from_text(ln)
                if c_lat is not None and lat is None:
                    lat, lon = c_lat, c_lon

        rep = parse_signage_report(
            body,
            topic_name=blk["topic"],
            sender=blk["sender"],
            message_date=blk["date"],
            message_id=f"sample_{idx + 1}",
            latitude=lat,
            longitude=lon,
            image_url=image_url,
            photo_count=photo_count,
            geo_resolver=geo_resolver,
        )
        if rep is not None:
            reports.append(rep)

    return reports


def _richness_score(r: SignageReport) -> tuple[int, int, int, int, int]:
    return (
        1 if (r.latitude is not None and r.longitude is not None) else 0,
        1 if (r.photo_count > 0 or r.image_url) else 0,
        1 if r.dms_code else 0,
        1 if r.telegram_id else 0,
        len(r.raw_text),
    )


def deduplicate_signage_reports(reports: list[SignageReport]) -> list[SignageReport]:
    """Deduplicate reports by message_id (or outlet key), keeping the richest record."""
    by_key: dict[tuple[str, ...], SignageReport] = {}
    order: list[tuple[str, ...]] = []

    for r in reports:
        if r.message_id:
            key = ("id", r.topic_name.upper(), r.message_id)
        else:
            dt_str = r.message_date.strftime("%Y-%m-%d") if r.message_date else ""
            key = (
                "fallback",
                r.region.upper(),
                r.dealer.upper(),
                r.dms_code.upper(),
                r.outlet_name.casefold(),
                r.telephone,
                dt_str,
            )

        existing = by_key.get(key)
        if existing is None:
            by_key[key] = r
            order.append(key)
        elif _richness_score(r) > _richness_score(existing):
            by_key[key] = r

    return [by_key[k] for k in order]
