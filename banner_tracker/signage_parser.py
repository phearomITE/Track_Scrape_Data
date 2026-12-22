"""Parser for Signage-Structure Wall Banner Telegram reports."""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any

from .gp_so_roster import DEALER_TO_REGION

ZERO_WIDTH_RE = re.compile(r"[\u200b\u200c\u200d\ufeff]")
_KHMER_DIGITS = str.maketrans("០១២៣៤៥៦៧៨៩", "0123456789")
TOPIC_DEALER_RE = re.compile(r"(?i)\b(R[1-8])\s*[-_ /.]+\s*([A-Z]{2,5}\d+)\b")
DEALER_ONLY_RE = re.compile(r"(?i)\b([A-Z]{2,5}\d+)\b")
REGION_ONLY_RE = re.compile(r"(?i)\b(R[1-8])\b")
LAT_LON_RE = re.compile(r"(-?\d{1,2}\.\d{3,})\s*[,\s]\s*(-?\d{2,3}\.\d{3,})")

# Standalone dimension lines e.g. "W6m x H3m", "W 4m X H 2m", "3m x 6m", "2m*4m"
_STANDALONE_SIZE_RE = re.compile(
    r"(?i)^\s*(?:[WH]\s*)?\d+(?:\.\d+)?\s*(?:m|cm)?\s*[x×*]\s*(?:[WH]\s*)?\d+(?:\.\d+)?\s*(?:m|cm)?\s*$"
)
_INLINE_SPLIT_RE = re.compile(
    r"(?i)\s+(?=(?:Province|District|Commune|Communce|Village|Villages|Size|Side|Brand|Face)\s*[:៖：=])"
)
_REQUEST_HEADING_RE = re.compile(
    r"(?i)^\s*[\*\-_•●▪]*\s*Request\s+(New(?:\s+[\w\s]+)?|Change(?:\s+[\w\s]+)?|Repair|Remove|Install)\s*$"
)
_FACE_NOCOLON_RE = re.compile(r"(?i)^\s*[\*\-_•●▪]*\s*Faces?\s*(\d+)\s*$")
_STANDALONE_SIGNAGE_RE = re.compile(
    r"(?i)^\s*[\*\-_•●▪]*\s*(Banner\s+Struch(?:er|ure)|Banner\s+Structure|Banner\s+Signage|Wall\s+Banner|Shop\s*Sing|Shop\s*Sign|Vertical\s+Shop\s*Sign)\s*$"
)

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
    "type": "type_generic",
    "request type": "request_type",
    "requesttype": "request_type",
    "request": "request_type",
    "req type": "request_type",
    "request day": "request_day",
    "requestday": "request_day",
    "request date": "request_day",
    "date re": "request_day",
    "signage type": "signage_type",
    "signagetype": "signage_type",
    "signage": "signage_type",
    "banner type": "signage_type",
    "bannertype": "signage_type",
    "brand": "brand",
    "brands": "brand",
    "size": "size",
    "side": "size",
    "volume": "volume",
    "volum": "volume",
    "vol": "volume",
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
    "location": "location",
    "remark": "remark",
    "remarks": "remark",
    "note": "remark",
    "noted": "remark",
}

_FIELD_LINE_RE = re.compile(
    r"^\s*[\*\-_•●▪]*\s*([A-Za-z\u1780-\u17FF][A-Za-z0-9\u1780-\u17FF\s/._\*-]{0,35}?)\s*[:៖：=\-.]\s*(.*)$"
)

_CORE_SIGNAGE_KEYS = {
    "dms_code",
    "outlet_name",
    "telephone",
    "outlet_type",
    "channel_type",
    "type_generic",
    "request_type",
    "signage_type",
    "brand",
    "size",
    "face",
    "village",
    "commune",
    "district",
    "province",
    "location",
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

    def _set_field(canon: str, val: str) -> None:
        v = val.strip().strip("*").strip()
        if canon not in fields or (not fields[canon] and v):
            fields[canon] = v

    for raw_line in cleaned.split("\n"):
        # Handle two fields on one line e.g. "District : ប៉ោយប៉ែត Province : បន្ទាយមានជ័យ"
        sublines = _INLINE_SPLIT_RE.split(raw_line.strip())
        for sub in sublines:
            stripped = sub.strip()
            if not stripped:
                continue
            # Strip Markdown bold/italic stars wrapping a line (e.g. **Region: R1**)
            no_md = stripped.replace("**", "").strip()

            m_req = _REQUEST_HEADING_RE.match(no_md)
            if m_req:
                _set_field("request_type", m_req.group(1))
                continue

            m_face = _FACE_NOCOLON_RE.match(no_md)
            if m_face:
                _set_field("face", m_face.group(1))
                continue

            m_sig = _STANDALONE_SIGNAGE_RE.match(no_md)
            if m_sig:
                _set_field("signage_type", m_sig.group(1))
                continue

            if _STANDALONE_SIZE_RE.match(no_md):
                _set_field("size", no_md)
                continue

            m = _FIELD_LINE_RE.match(no_md)
            if not m:
                continue
            raw_key, raw_val = m.group(1), m.group(2)
            canon = _norm_key(raw_key)
            if not canon:
                continue
            _set_field(canon, raw_val)
    return fields


def _parse_location_line(loc: str) -> dict[str, str]:
    """Extract village/commune/district/province from a combined Khmer Location line."""
    out: dict[str, str] = {}
    text = (loc or "").strip()
    if not text:
        return out
    patterns = [
        ("village", r"ភូមិ\s*([^\s,]+)"),
        ("commune", r"(?:ឃុំ|សង្កាត់)\s*([^\s,]+)"),
        ("district", r"(?:ស្រុក|ខណ្ឌ|ក្រុង)\s*([^\s,]+)"),
        ("province", r"(?:ខេត្ត|រាជធានី)\s*([^\s,]+)"),
    ]
    for key, pat in patterns:
        m = re.search(pat, text)
        if m:
            out[key] = m.group(1).strip(" ,.")
    if "province" not in out:
        parts = [p.strip() for p in re.split(r"[,،]", text) if p.strip()]
        if len(parts) >= 2:
            last = parts[-1]
            if not any(last.startswith(p) for p in ("ភូមិ", "ឃុំ", "សង្កាត់", "ស្រុក", "ខណ្ឌ")):
                out["province"] = last
    return out


def _route_type_value(
    raw_val: str,
    outlet_type_raw: str,
    request_type_raw: str,
    signage_type_raw: str,
) -> tuple[str, str, str]:
    val = (raw_val or "").strip()
    if not val:
        return outlet_type_raw, request_type_raw, signage_type_raw
    low = val.casefold()
    if any(tok in low for tok in ("banner", "signage", "structure", "strucher", "wall", "sign", "sing", "shop", "skin", "board")):
        if not signage_type_raw:
            signage_type_raw = val
    elif re.match(r"^(?:new|change|repair|remove|install|request)\b", low):
        if not request_type_raw:
            request_type_raw = val
    elif not outlet_type_raw:
        outlet_type_raw = val
    return outlet_type_raw, request_type_raw, signage_type_raw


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
    text = (raw or "").translate(_KHMER_DIGITS).strip()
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
    cleaned = _clean_text(text).strip()
    # Short dimension-only Signage captions (e.g. R3-KSM1: "W6m x H3m", "W4m x H3m")
    if len(cleaned) <= 40 and _STANDALONE_SIZE_RE.match(cleaned):
        return True
    fields = _extract_fields(cleaned)
    core_hits = sum(1 for k in fields if k in _CORE_SIGNAGE_KEYS)
    if core_hits >= 3:
        return True
    if (
        "signage_type" in fields
        or "request_type" in fields
        or "dms_code" in fields
        or "size" in fields
    ) and core_hits >= 2:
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
    request_type_raw = fields.get("request_type", "").strip()
    signage_type_raw = fields.get("signage_type", "").strip()
    for extra_type_key in ("channel_type", "type_generic"):
        raw_t = fields.get(extra_type_key, "").strip()
        if raw_t:
            outlet_type_raw, request_type_raw, signage_type_raw = _route_type_value(
                raw_t, outlet_type_raw, request_type_raw, signage_type_raw
            )

    loc_parts = _parse_location_line(fields.get("location", ""))
    village_val = fields.get("village", "").strip() or loc_parts.get("village", "")
    commune_val = fields.get("commune", "").strip() or loc_parts.get("commune", "")
    district_val = fields.get("district", "").strip() or loc_parts.get("district", "")
    province_val = fields.get("province", "").strip() or loc_parts.get("province", "")

    return SignageReport(
        region=region,
        dealer=dealer,
        dms_code=fields.get("dms_code", "").strip(),
        outlet_name=fields.get("outlet_name", "").strip(),
        telephone=fields.get("telephone", "").strip(),
        outlet_type=_normalize_outlet_type(outlet_type_raw),
        request_type=request_type_raw,
        signage_type=signage_type_raw,
        brand=fields.get("brand", "").strip(),
        face=face,
        face_raw=face_raw,
        village=village_val,
        commune=commune_val,
        district=district_val,
        province=province_val,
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
        extra={k: v for k, v in fields.items() if k in {"size", "volume", "location", "request_day"} and v},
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


def _flatten_json_text(text_field: Any) -> str:
    if isinstance(text_field, str):
        return text_field
    if isinstance(text_field, list):
        parts: list[str] = []
        for item in text_field:
            if isinstance(item, str):
                parts.append(item)
            elif isinstance(item, dict):
                parts.append(str(item.get("text", "")))
        return "".join(parts)
    return str(text_field or "")


def _json_sender_id(raw_id: Any) -> str:
    s = str(raw_id or "").strip()
    m = re.search(r"(\d+)", s)
    return m.group(1) if m else ""


def _json_has_media(m: dict[str, Any]) -> bool:
    if m.get("photo") or m.get("file"):
        return True
    mt = str(m.get("media_type") or "").casefold()
    return mt in {"video_file", "animation", "sticker"}


def parse_signage_json_export(
    json_path: str | Path,
    *,
    from_date: date | None = None,
    to_date: date | None = None,
    topic_filter: str = "",
    geo_resolver: Any = None,
) -> list[SignageReport]:
    """Parse a Telegram Desktop result.json export of Signage-Structure Wall Banner."""
    data = json.loads(Path(json_path).read_text(encoding="utf-8"))
    chat_id = str(data.get("id") or "").strip()
    raw_msgs = data.get("messages", []) or []

    topic_map: dict[int, str] = {}
    msg_topic: dict[int, int] = {}
    for m in raw_msgs:
        mid = int(m.get("id", 0) or 0)
        if m.get("type") == "service" and m.get("action") == "topic_created":
            topic_map[mid] = str(m.get("title") or "").strip()
            msg_topic[mid] = mid
            continue
        rep_id = m.get("reply_to_message_id")
        if rep_id is not None:
            rep_int = int(rep_id)
            if rep_int in topic_map:
                msg_topic[mid] = rep_int
            elif rep_int in msg_topic:
                msg_topic[mid] = msg_topic[rep_int]

    # Group messages by resolved topic
    by_topic: dict[int | None, list[dict[str, Any]]] = {}
    for m in raw_msgs:
        if m.get("type") != "message":
            continue
        mid = int(m.get("id", 0) or 0)
        tid = msg_topic.get(mid)
        tname = topic_map.get(tid, "General") if tid is not None else "General"
        if topic_filter and topic_filter.casefold() not in tname.casefold():
            continue
        by_topic.setdefault(tid, []).append(m)

    all_reports: list[SignageReport] = []

    for tid, tmsgs in by_topic.items():
        tname = topic_map.get(tid, "General") if tid is not None else "General"
        tmsgs.sort(key=lambda x: (int(x.get("date_unixtime", 0) or 0), int(x.get("id", 0) or 0)))

        # Index GPS pins and media-only messages
        geo_by_id: dict[int, dict[str, Any]] = {}
        geo_by_reply: dict[int, dict[str, Any]] = {}
        geos_by_sender: dict[str, list[dict[str, Any]]] = {}
        media_by_sender: dict[str, list[dict[str, Any]]] = {}

        for m in tmsgs:
            mid = int(m.get("id", 0) or 0)
            sid = _json_sender_id(m.get("forwarded_from_id") or m.get("from_id")) or str(m.get("from") or "")
            loc = m.get("location_information")
            if isinstance(loc, dict) and loc.get("latitude") is not None and loc.get("longitude") is not None:
                geo_by_id[mid] = m
                rep = m.get("reply_to_message_id")
                if rep is not None and int(rep) != tid:
                    geo_by_reply.setdefault(int(rep), m)
                geos_by_sender.setdefault(sid, []).append(m)
            elif _json_has_media(m) and not _flatten_json_text(m.get("text", "")).strip():
                media_by_sender.setdefault(sid, []).append(m)

        used_geo_ids: set[int] = set()
        used_media_ids: set[int] = set()

        for idx, m in enumerate(tmsgs):
            text = _flatten_json_text(m.get("text", "")).strip()
            if not is_signage_report(text):
                continue

            mid = int(m.get("id", 0) or 0)
            ts = int(m.get("date_unixtime", 0) or 0)
            dt_str = str(m.get("date") or "")
            try:
                msg_dt = datetime.fromisoformat(dt_str)
            except ValueError:
                msg_dt = None

            if msg_dt is not None:
                if from_date is not None and msg_dt.date() < from_date:
                    continue
                if to_date is not None and msg_dt.date() > to_date:
                    continue

            sid = _json_sender_id(m.get("forwarded_from_id") or m.get("from_id")) or str(m.get("from") or "")
            photo_count = 1 if _json_has_media(m) else 0
            album_ids = [mid]

            # Include adjacent same-sender album media within ±3s
            for j in range(max(0, idx - 6), min(len(tmsgs), idx + 7)):
                if j == idx:
                    continue
                other = tmsgs[j]
                omid = int(other.get("id", 0) or 0)
                if omid in used_media_ids:
                    continue
                if _flatten_json_text(other.get("text", "")).strip():
                    continue
                if not _json_has_media(other):
                    continue
                osid = _json_sender_id(other.get("forwarded_from_id") or other.get("from_id")) or str(other.get("from") or "")
                ots = int(other.get("date_unixtime", 0) or 0)
                if osid == sid and abs(ots - ts) <= 3:
                    photo_count += 1
                    album_ids.append(omid)
                    used_media_ids.add(omid)

            # If text-only form (photo_count == 0), pair nearby same-sender media within ±180s
            if photo_count == 0:
                for other in media_by_sender.get(sid, []):
                    omid = int(other.get("id", 0) or 0)
                    if omid in used_media_ids:
                        continue
                    ots = int(other.get("date_unixtime", 0) or 0)
                    if abs(ots - ts) <= 180:
                        photo_count += 1
                        album_ids.append(omid)
                        used_media_ids.add(omid)

            # 1-to-1 GPS pin pairing
            paired_geo = None
            rep = m.get("reply_to_message_id")
            if rep is not None and int(rep) in geo_by_id and int(rep) not in used_geo_ids:
                paired_geo = geo_by_id[int(rep)]
            if paired_geo is None:
                for cid in album_ids:
                    g = geo_by_reply.get(cid)
                    if g is not None and int(g.get("id", 0) or 0) not in used_geo_ids:
                        paired_geo = g
                        break
            if paired_geo is None:
                best_diff = 601
                for g in geos_by_sender.get(sid, []):
                    gid = int(g.get("id", 0) or 0)
                    if gid in used_geo_ids:
                        continue
                    diff = abs(int(g.get("date_unixtime", 0) or 0) - ts)
                    if diff <= 600 and diff < best_diff:
                        best_diff = diff
                        paired_geo = g

            lat: float | None = None
            lon: float | None = None
            if paired_geo is not None:
                used_geo_ids.add(int(paired_geo.get("id", 0) or 0))
                loc = paired_geo.get("location_information", {})
                lat = float(loc["latitude"])
                lon = float(loc["longitude"])

            sender_name = str(m.get("forwarded_from") or m.get("from") or "").strip()
            telegram_id = _json_sender_id(m.get("forwarded_from_id") or m.get("from_id"))
            image_url = ""
            if chat_id:
                if tid is not None:
                    image_url = f"https://t.me/c/{chat_id}/{tid}/{mid}"
                else:
                    image_url = f"https://t.me/c/{chat_id}/{mid}"

            rep_obj = parse_signage_report(
                text,
                topic_name=tname,
                sender=sender_name,
                telegram_id=telegram_id,
                message_date=msg_dt,
                message_id=str(mid),
                latitude=lat,
                longitude=lon,
                image_url=image_url,
                photo_count=photo_count,
                geo_resolver=geo_resolver,
            )
            if rep_obj is not None:
                all_reports.append(rep_obj)

    return deduplicate_signage_reports(all_reports)
