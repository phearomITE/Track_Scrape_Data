"""Parser and qualification rules for CMFB Parasol Telegram reports.

Rules per PARASOL_RULES.md:
1. Valid Outlet Form: Outlet Name + Dealer, or >=3 GP fields.
2. Photo: At least 1 photo (album grouping via media_group_id into 1 visit).
3. GPS Pin: Valid Cambodia coordinates (lat 9.5-15.0, lon 102.0-108.0).
4. Parasol Qualification:
   - Condition A: POSM field non-empty (Parasol, 1, Water Parasol, etc.)
   - Condition B (4-SKU Execution): Water, C-Cola, CB ED, and Exprez all present/non-empty.
5. Brand/SKU Matrix: 15 brands (CBC, CB 4.4, CB Black, CB Lite, C-Cola, C-ED, C-Sport,
   CB Wedding, Dazz, DAZZ ZERO, Exprez, Wurkz Ice, Wurkz, Water, IZE).
"""
from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Sequence
from zoneinfo import ZoneInfo

from .groups import EXPECTED_DEALERS, region_for_dealer

DEALER_TO_REGION = {dealer: region for region, dealers in EXPECTED_DEALERS.items() for dealer in dealers}

PARASOL_BRANDS = [
    "CBC",
    "CB 4.4",
    "CB Black",
    "CB Lite",
    "C-Cola",
    "C-ED",
    "C-Sport",
    "CB Wedding",
    "Dazz",
    "DAZZ ZERO",
    "Exprez",
    "Wurkz Ice",
    "Wurkz",
    "Water",
    "IZE",
]

# Patterns for brand detection
BRAND_PATTERNS = {
    "DAZZ ZERO": [r"\bdazz\s*zero\b", r"\bdazz\s*0\b"],
    "CB 4.4": [r"\bcb\s*4\.4\b", r"\bcambodia\s*4\.4\b", r"\b4\.4\b"],
    "CB Black": [r"\bcb\s*black\b", r"\bcambodia\s*black\b", r"\bblack\b"],
    "CB Lite": [r"\bcb\s*lite\b", r"\bcbl\b", r"\bcambodia\s*lite\b"],
    "C-Cola": [r"\bc[\s\-_.]*cola\b", r"\bcambodia\s*cola\b", r"\bccola\b"],
    "C-ED": [r"\bc[\s\-_.]*ed\b", r"\bcb[\s\-_.]*ed\b", r"\bed\b", r"\benergy\s*drink\b"],
    "C-Sport": [r"\bc[\s\-_.]*sport\b", r"\bcsport\b", r"\bcambodia\s*sport\b"],
    "CB Wedding": [r"\bcb\s*wedding\b", r"\bwedding\b"],
    "Dazz": [r"\bdazz\b"],
    "Wurkz Ice": [r"\bwurkz\s*ice\b", r"\bwurkz\s*icy\s*cool\b", r"\bicy\s*cool\b", r"\bice\b"],
    "Wurkz": [r"\bwurkz\b"],
    "Water": [r"\bwater\b", r"\bwter\b", r"\bcb\s*water\b", r"\bcambodia\s*water\b", r"\bcw\b"],
    "Exprez": [r"\bexprez\b", r"\bexpress?\b", r"\bepz\b"],
    "IZE": [r"\bize\b"],
    "CBC": [r"\bcbc\b", r"\bcb\s*beer\b", r"\bcambodia\s*beer\b", r"\bcb\b"],
}


@dataclass
class ParasolReport:
    no: int | str = ""
    region: str = ""
    dealer: str = ""
    outlet_name: str = ""
    outlet_type: str = "Other Outlet"  # DS, WS, or Other Outlet
    phone: str = ""
    posm: str = ""
    program: str = ""
    latitude: float | None = None
    longitude: float | None = None
    image: str = ""
    province: str = ""
    district: str = ""
    has: str = "Yes"
    message_date: str = ""
    message_id: int | str = 0
    sender: str = ""
    raw: str = ""
    day: str = ""
    month: str = ""
    total_parasol: int = 1
    brand_counts: dict[str, int] = field(default_factory=dict)
    photo_count: int = 1
    media_group_id: int | str | None = None
    chat_id: int | str | None = None

    @property
    def key(self) -> str:
        return f"{self.dealer}|{self.message_id}"


def extract_coordinates(text: str) -> tuple[float, float] | None:
    """Extract latitude and longitude from text or Google Maps URLs."""
    if not text:
        return None
    url_match = re.search(r"maps\.google\.com/maps\?[^ \n\r\t]*\bq=([0-9.-]+),([0-9.-]+)", text)
    if url_match:
        try:
            lat = float(url_match.group(1))
            lon = float(url_match.group(2))
            if 9.5 <= lat <= 15.0 and 102.0 <= lon <= 108.0:
                return lat, lon
        except ValueError:
            pass
    ll_match = re.search(r"[?&]ll=([0-9.-]+),([0-9.-]+)", text)
    if ll_match:
        try:
            lat = float(ll_match.group(1))
            lon = float(ll_match.group(2))
            if 9.5 <= lat <= 15.0 and 102.0 <= lon <= 108.0:
                return lat, lon
        except ValueError:
            pass
    coord_match = re.search(r"\b(1[0-4]\.\d{3,8}|[9]\.\d{3,8})[,\s]+(10[2-8]\.\d{3,8})\b", text)
    if coord_match:
        try:
            lat = float(coord_match.group(1))
            lon = float(coord_match.group(2))
            return lat, lon
        except ValueError:
            pass
    return None


def _normalize_form_text(text: str) -> str:
    """Normalize invisible chars, markdown stars, and Unicode spaces while preserving newlines."""
    if not text:
        return ""
    cleaned = re.sub(r"[\u200b\u200c\u200d\ufeff*]", "", text)
    cleaned = re.sub(r"[\xa0\u2000-\u200a\u202f\u3000]", " ", cleaned)
    cleaned = re.sub(r"[ \t]+", " ", cleaned)
    return cleaned


def extract_field_value(
    text: str,
    field_names: list[str],
    *,
    allow_space_separator: bool = False,
) -> str:
    """Extract same-line value after a label supporting various colon characters and Markdown."""
    cleaned = _normalize_form_text(text)
    for name in field_names:
        pat = rf"(?im)^[ \t]*{re.escape(name)}[ \t]*[:=៖：\-][ \t]*([^\r\n]*)"
        m = re.search(pat, cleaned)
        if m:
            val = m.group(1).strip()
            val = re.sub(r"[ \t]+", " ", val)
            return val
    if allow_space_separator:
        for name in field_names:
            pat = rf"(?im)^[ \t]*{re.escape(name)}[ \t]+([^\r\n]+)"
            m = re.search(pat, cleaned)
            if m:
                val = m.group(1).strip()
                # Do not match a label-only line ending with ':'
                if val and not val.endswith(":"):
                    return re.sub(r"[ \t]+", " ", val)
    return ""


def normalize_outlet_type(raw_type: str) -> str:
    """Normalize Outlet Type into 3 buckets: DS, WS, or Other Outlet."""
    if not raw_type:
        return "Other Outlet"
    norm = re.sub(r"[\s\-_/]+", "", raw_type.strip().lower())
    if norm in {"ds", "dealershop", "directshop", "d/s", "d_s"}:
        return "DS"
    if norm in {"ws", "wholesale", "keywholesale", "w/s", "w_s"}:
        return "WS"
    return "Other Outlet"


def extract_phone(text: str) -> str:
    """Extract Cambodia phone number formatted safely."""
    raw_phone = extract_field_value(text, ["Phone", "Phone Number", "Tel", "Telephone"])
    if raw_phone:
        m = re.search(r"(\+?855\d{8,9}|0\d{8,9})", raw_phone.replace(" ", "").replace("-", ""))
        if m:
            return m.group(1)
        cleaned = re.sub(r"[^\d+]", "", raw_phone)
        if cleaned:
            return cleaned
    cleaned_text = _normalize_form_text(text)
    m = re.search(r"(?:Phone|Tel|លេខទូរស័ព្ទ)[ \t]*[:=៖：\-]?[ \t]*(\+?855\d{8,9}|0\d{8,9})", cleaned_text)
    if m:
        return m.group(1)
    return ""


_KHMER_DIGITS = str.maketrans("០១២៣៤៥៦៧៨៩", "0123456789")


def _levenshtein_distance(a: str, b: str) -> int:
    """Compute Levenshtein edit distance between two short strings."""
    if a == b:
        return 0
    if not a:
        return len(b)
    if not b:
        return len(a)
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, start=1):
        curr = [i]
        for j, cb in enumerate(b, start=1):
            cost = 0 if ca == cb else 1
            curr.append(min(curr[-1] + 1, prev[j] + 1, prev[j - 1] + cost))
        prev = curr
    return prev[-1]


# 60+ explicit Parasol spelling, typo, phonetic, and Khmer variants (plus fuzzy Levenshtein <= 2)
PARASOL_KEYWORD_VARIANTS: tuple[str, ...] = (
    # 1. Standard, plural, double-letter, and attached-digit forms
    "parasol", "parasols", "parasoll", "parasolls", "parasole", "parasoles",
    "parasool", "parassol", "parrasol", "parassole", "parassoll",
    # 2. Final-consonant & phonetic swaps (very common in Cambodia Telegram reports)
    "parason", "parasons", "parasom", "parasor", "parasok", "parasot", "paraso",
    "parazol", "parazon", "parazoll", "paracel", "paracol", "parasal", "parashol",
    "parasoul", "parasul", "parassul", "parosul", "parasil", "parisol", "parusul",
    # 3. Missing-letter, swapped-letter, and vowel typos
    "parsol", "parsols", "prasol", "prasols", "prason", "parosol", "parosole",
    "paroson", "parosal", "paresol", "perasol", "pirasol", "porasol", "paraslo",
    "paralsol", "parosla", "parso", "praso", "parsal", "parsool", "prasool",
    # 4. Khmer-English initial consonant swaps (p <-> b / ph)
    "barasol", "barason", "barsol", "brasol", "pharasol", "pharason", "pharsol",
    # 5. Khmer script (standard & common typo missing ្រ)
    "ឆ័ត្រ", "ឆ័ត្រធំ", "ឆ័ត្រតូច", "ឆ័ត", "ឆ័តធំ",
)

_PARASOL_VARIANTS_PAT = "(?:" + "|".join(
    re.escape(v) for v in sorted(PARASOL_KEYWORD_VARIANTS, key=len, reverse=True)
) + ")"
_PARASOL_SUBSTRING_RE = re.compile(_PARASOL_VARIANTS_PAT, re.IGNORECASE)


def _contains_parasol_keyword(text: str) -> bool:
    """Return True if text contains any of 60+ Parasol variants (including attached digits like 'parasol1'/'Parason1') or <=2 edit typo."""
    if not text:
        return False
    if _PARASOL_SUBSTRING_RE.search(text):
        return True
    for token in re.findall(r"[A-Za-z]+", text):
        low = token.lower()
        if 5 <= len(low) <= 11 and low[0] in ("p", "b"):
            if _levenshtein_distance(low, "parasol") <= 2:
                return True
    return False


_SECTION_HEADER_RE = re.compile(
    r"(?i)^[ \t]*(?:dealer|outlet|phone|tel|banner|posm|program|emergency|attacking|tour|key\s*wholesale|water|wter|c[\s\-_.]*cola|c[\s\-_.]*ed|cb[\s\-_.]*ed|expres|exprez|ize|product\s*display|remark)\b"
)


def extract_posm_value(text: str) -> str:
    """Extract POSM value, supporting attached digits, missing colons, and next-line continuation."""
    cleaned = _normalize_form_text(text)
    lines = cleaned.splitlines()
    for idx, line in enumerate(lines):
        m = re.match(r"(?i)^[ \t]*POSM(?:\s+Type)?[ \t]*[:=៖：\-][ \t]*([^\r\n]*)$", line)
        if not m:
            # Also support missing colon if followed by a parasol token (e.g. 'POSM Parasol 1')
            m_sp = re.match(r"(?i)^[ \t]*POSM(?:\s+Type)?[ \t]+([^\r\n]+)$", line)
            if m_sp and _contains_parasol_keyword(m_sp.group(1)):
                return m_sp.group(1).strip()
            continue

        same_line = m.group(1).strip()
        # Check continuation lines immediately below POSM: (before next section/labeled field)
        extra_lines: list[str] = []
        for next_line in lines[idx + 1 : idx + 4]:
            stripped = next_line.strip()
            if not stripped:
                break
            if _SECTION_HEADER_RE.match(stripped) or re.match(r"^[^:=៖：\-]{1,30}[:=៖：]", stripped):
                break
            extra_lines.append(stripped)

        if same_line and _contains_parasol_keyword(same_line):
            return same_line
        for extra in extra_lines:
            if _contains_parasol_keyword(extra):
                return f"{same_line} {extra}".strip() if same_line else extra
        return same_line
    return ""


def extract_posm_parasol_count(posm_text: str, raw_text: str = "") -> int:
    """Parse integer quantity strictly from POSM text; default to 1.

    Supports attached numbers ('parasol1', 'Parason1', '1Parasol', 'ឆ័ត្រធំ1')
    and Khmer numerals ('១', '២'). Never reads '4' from '(4-SKU)' or unrelated
    numbers from raw_text.
    """
    cleaned = _strip_volume_tokens(_normalize_form_text(posm_text)).translate(_KHMER_DIGITS).strip()
    if not cleaned:
        return 1
    # Strip '(4-SKU)' / '4-SKU' / '4SKU' so 4-SKU qualification always defaults to 1 parasol, never 4!
    cleaned = re.sub(r"(?i)\(?4[\s\-_]*sku\)?", " ", cleaned).strip()
    if not cleaned:
        return 1
    m_pcs = re.search(r"(?<!\d)(\d{1,2})\s*(?:pcs|pc|ដើម|កំប៉ុង|ផ្ទាំង|ឆ័ត្រ|ឆ័ត)", cleaned, re.IGNORECASE)
    if m_pcs:
        val = int(m_pcs.group(1))
        if 1 <= val <= 20:
            return val
    # Number immediately after any Parasol variant (including attached like 'parasol1', 'Parason1', 'Barasol2')
    m_after = re.search(
        rf"{_PARASOL_VARIANTS_PAT}[^\d\r\n]*?(?<!\d)(\d{{1,2}})(?!\d)",
        cleaned,
        re.IGNORECASE,
    )
    if m_after:
        val = int(m_after.group(1))
        if 1 <= val <= 20:
            return val
    # Number immediately before any Parasol variant (e.g. '1Parasol', '2 Parason')
    m_before = re.search(
        rf"(?<!\d)(\d{{1,2}})\s*{_PARASOL_VARIANTS_PAT}",
        cleaned,
        re.IGNORECASE,
    )
    if m_before:
        val = int(m_before.group(1))
        if 1 <= val <= 20:
            return val
    m_any = re.search(r"(?<![A-Za-z0-9])([1-9]|1[0-9]|20)\b", cleaned)
    if m_any:
        return int(m_any.group(1))
    return 1


_VOLUME_TOKEN_RE = re.compile(
    r"(?i)(?:\d+(?:\.\d+)?\s*(?:ml|l|cl|g|kg|oz)\b|\b(?:300|330|350|500|1500)\b|(?<=[a-z])ml\b)"
)


def _strip_volume_tokens(text: str) -> str:
    """Remove bottle/pack volume numbers (e.g. 300mL, Water1500ml, C-Cola250ml, C-Colaml, 330, 1.5L)."""
    return _VOLUME_TOKEN_RE.sub(" ", text)


_KV_LINE_RE = re.compile(r"^[ \t]*([^:=៖：\r\n]+?)[ \t]*[:=៖：][ \t]*([^\r\n]*)$")
_KV_DASH_RE = re.compile(r"^[ \t]*([^\r\n]+?)[ \t]+-[ \t]+([^\r\n]*)$")


def _split_kv_line(line: str) -> tuple[str, str] | None:
    """Split a form line into (label, value) without breaking hyphenated labels like 'C-Cola: 1'."""
    m = _KV_LINE_RE.match(line)
    if m:
        return m.group(1), m.group(2)
    m_dash = _KV_DASH_RE.match(line)
    if m_dash:
        return m_dash.group(1), m_dash.group(2)
    return None


def parse_parasol_brand_matrix(posm_text: str, raw_text: str) -> dict[str, int]:
    """Extract quantity for each of the 15 brands from POSM and populated form lines."""
    counts = {b: 0 for b in PARASOL_BRANDS}

    # 1. Check POSM value itself (e.g. 'Wurkz Parasol 1, Dazz 2, Water 1')
    posm_clean = _strip_volume_tokens(_normalize_form_text(posm_text)).translate(_KHMER_DIGITS).lower()
    if posm_clean.strip():
        for brand, patterns in BRAND_PATTERNS.items():
            for pat in patterns:
                m_brand = re.search(pat, posm_clean, re.IGNORECASE)
                if m_brand:
                    after = posm_clean[m_brand.end():]
                    qty_match = re.match(
                        r"[ \t]*(?:parasol|parason|parsol)?[ \t]*[:=៖：\-]?[ \t]*(\d{1,2})(?!\d)",
                        after,
                        re.IGNORECASE,
                    )
                    qty = int(qty_match.group(1)) if qty_match and 1 <= int(qty_match.group(1)) <= 20 else 1
                    counts[brand] = max(counts[brand], qty)
                    break

    # 2. Check form lines in raw_text ONLY when a line has a non-empty value after the separator
    raw_clean = _normalize_form_text(raw_text).translate(_KHMER_DIGITS)
    for line in raw_clean.splitlines():
        if not line.strip():
            continue
        kv = _split_kv_line(line)
        if not kv:
            continue
        label_part = _strip_volume_tokens(kv[0]).strip()
        val_part_raw = kv[1].strip()
        # Strip leading volume tokens in malformed lines like 'C-Cola:300mL:' or 'Water: 1500ml:'
        val_part = _strip_volume_tokens(val_part_raw).strip(" :=៖：-.,")
        if not val_part:
            continue

        # Skip non-brand metadata lines (Dealer, Outlet Name, Phone, POSM, PROGRAM, Remark Issues, etc.)
        label_lower = label_part.lower()
        if label_lower in {
            "dealer", "dealer name", "outlet", "outlet name", "outletname",
            "phone", "phone number", "tel", "outlet type", "type",
            "banner type", "posm", "posm type", "program",
            "emergency outlet", "attacking stock", "attacking stock outlet",
            "tour program", "tour program outlet", "key wholesale",
            "product display", "remark", "remark issues", "remarks",
        }:
            continue

        # Match the most specific brand pattern against the label
        for brand, patterns in BRAND_PATTERNS.items():
            if any(re.search(pat, label_part, re.IGNORECASE) for pat in patterns):
                m_qty = re.search(r"(?<!\d)(\d{1,2})(?:\s*(?:ctns?|cts?|cs|cases?|pcs?|pc))?(?!\d)", val_part, re.IGNORECASE)
                if m_qty:
                    qty = int(m_qty.group(1))
                    if 1 <= qty <= 20:
                        counts[brand] = max(counts[brand], qty)
                elif re.search(r"(?i)\b(?:yes|ok|y|true|មាន)\b|✓|✔", val_part):
                    counts[brand] = max(counts[brand], 1)
                break

    return counts


def _has_populated_sku_line(text: str, label_pattern: str) -> bool:
    """Return True if any line matches label_pattern (ignoring volume suffixes) with a non-empty value."""
    cleaned = _normalize_form_text(text)
    for line in cleaned.splitlines():
        kv = _split_kv_line(line)
        if not kv:
            continue
        label = _strip_volume_tokens(kv[0]).strip()
        val = _strip_volume_tokens(kv[1]).strip(" :=៖：-.,")
        if not val or _EMPTY_POSM_RE.match(val):
            continue
        if re.search(label_pattern, label, re.IGNORECASE):
            return True
    return False


def _has_4sku_execution(text: str) -> bool:
    """Return True if all 4 execution SKUs (Water, C-Cola, CB ED, Exprez) have non-empty same-line values."""
    has_water = _has_populated_sku_line(text, r"\b(?:cb\s*)?wa?ter\b")
    has_cola = _has_populated_sku_line(text, r"\bc[\s\-_.]*cola\b|\bccola\b")
    has_ed = _has_populated_sku_line(text, r"\b(?:cb|c)?[\s\-_.]*ed\b")
    has_exprez = _has_populated_sku_line(text, r"\b(?:exprez|express?)\b")
    return has_water and has_cola and has_ed and has_exprez


_PARASOL_KEYWORD_RE = _PARASOL_SUBSTRING_RE
_NON_PARASOL_POSM_RE = re.compile(
    r"(?i)(?:\b(?:umbrellas?|calendars?|calenders?|banners?|posters?|stickers?|standees?|flags?|tents?|coolers?|icebox(?:es)?|racks?|shel(?:f|ves)|t-?shirts?|aprons?|glasses?|cups?)\b|ប្រតិទិន)"
)
_EMPTY_POSM_RE = re.compile(
    r"(?i)^(?:no|none|n/?a|nil|null|0+|[-–—._/]+|អត់(?:មាន)?|គ្មាន)$"
)


def is_parasol_report(text: str, *, require_parasol_keyword: bool = False) -> bool:
    """Check if message qualifies as a Parasol report under Condition A or Condition B.

    When ``require_parasol_keyword=True`` (used when scraping the 65 raw dealer
    Execution groups), non-Parasol POSM entries such as Calendar/Banner/Umbrella are
    strictly excluded unless a Parasol keyword/typo (e.g. 'Parasol', 'parasol1',
    'Parason1', 'ឆ័ត្រ') is present, or Condition B (4-SKU execution) is satisfied.
    """
    if not text:
        return False
    cleaned = _normalize_form_text(text)
    if re.search(r"(?i)\bmorning\s*talk\b", cleaned):
        return False

    outlet_name = extract_field_value(cleaned, ["Outlet Name", "OutletName", "Outlet"], allow_space_separator=True)
    dealer = extract_field_value(cleaned, ["Dealer", "Dealer Name"])
    gp_fields = [
        "emergency outlet",
        "attacking stock",
        "tour program",
        "key wholesale",
        "water",
        "c-cola",
        "ize pet 300",
        "ize pet 1500",
    ]
    gp_count = sum(1 for f in gp_fields if re.search(rf"(?im)^[ \t]*{re.escape(f)}[^:\r\n]*[:=៖：\-]", cleaned))

    has_valid_form = (bool(outlet_name and dealer) or gp_count >= 3)
    if not has_valid_form:
        return False

    # Condition A: POSM field (including next-line continuation and typo/attached-digit matching)
    posm_val = extract_posm_value(cleaned).strip()
    has_parasol_kw_in_posm = _contains_parasol_keyword(posm_val)
    has_parasol_kw_anywhere = has_parasol_kw_in_posm or _contains_parasol_keyword(cleaned)
    has_non_parasol_posm = bool(posm_val and _NON_PARASOL_POSM_RE.search(posm_val) and not has_parasol_kw_anywhere)
    is_empty_posm = not posm_val or bool(_EMPTY_POSM_RE.match(posm_val))

    if has_parasol_kw_in_posm:
        return True

    if has_non_parasol_posm:
        return False

    if not require_parasol_keyword and not is_empty_posm:
        return True

    # Condition B: 4-SKU Execution (Water, C-Cola, CB ED, Exprez)
    if _has_4sku_execution(cleaned):
        return True

    # Explicit Parasol/typo/ឆ័ត្រ mention anywhere in the form (e.g. put in Banner Type or Remark)
    if has_parasol_kw_anywhere:
        return True

    return False


def parse_parasol_report(
    text: str,
    *,
    message_id: int | str = 0,
    message_date: datetime | str | None = None,
    sender: str = "",
    latitude: float | None = None,
    longitude: float | None = None,
    image_url: str = "",
    pin_geo=None,
    group_dealer: str = "",
    group_region: str = "",
    chat_id: int | str = "-1003887339884",
    photo_count: int = 1,
    media_group_id: int | str | None = None,
    require_parasol_keyword: bool = False,
) -> ParasolReport | None:
    """Parse one Parasol report from text and message metadata."""
    if not is_parasol_report(text, require_parasol_keyword=require_parasol_keyword):
        return None

    raw_dealer = extract_field_value(text, ["Dealer", "Dealer Name"]).upper()
    dealer = re.sub(r"[^A-Z0-9]", "", raw_dealer)
    # Normalize Dealer to a canonical 65-dealer code so Deployed_Telegram Total ALWAYS matches Calendar(R1-R8) SUMIFS
    if dealer not in DEALER_TO_REGION:
        embedded_match = next((d_key for d_key in DEALER_TO_REGION if d_key in dealer), "")
        if embedded_match:
            dealer = embedded_match
        elif group_dealer:
            clean_group_dealer = re.sub(r"[^A-Z0-9]", "", group_dealer.upper())
            if clean_group_dealer:
                dealer = clean_group_dealer

    region = region_for_dealer(dealer) or group_region
    if not region:
        for d_key, r_val in DEALER_TO_REGION.items():
            if d_key in dealer:
                region = r_val
                break

    outlet_name = extract_field_value(text, ["Outlet Name", "OutletName", "Outlet"], allow_space_separator=True)
    raw_type = extract_field_value(text, ["Outlet Type", "Type"])
    outlet_type = normalize_outlet_type(raw_type)
    phone = extract_phone(text)

    posm = extract_posm_value(text)
    if not posm:
        if _has_4sku_execution(text):
            posm = "Parasol (4-SKU)"
        else:
            posm = "Parasol"

    program = extract_field_value(
        text, ["PROGRAM", "Program", "Tour Program", "Tour Program Outlet", "Emergency Outlet", "Attacking Stock"]
    )

    if latitude is None or longitude is None:
        coords = extract_coordinates(text)
        if coords:
            latitude, longitude = coords

    has_gps = bool(latitude is not None and longitude is not None and 9.5 <= latitude <= 15.0 and 102.0 <= longitude <= 108.0)
    has_photo = photo_count > 0
    has_str = "Yes" if (has_gps and has_photo) else "Partial"

    province = ""
    district = ""
    if has_gps and pin_geo is not None:
        try:
            if hasattr(pin_geo, "resolve"):
                match = pin_geo.resolve(latitude, longitude)
            elif hasattr(pin_geo, "lookup_coordinates"):
                match = pin_geo.lookup_coordinates(latitude, longitude)
            else:
                match = None
            if match:
                province = getattr(match, "province", "") or ""
                district = getattr(match, "district", "") or ""
        except Exception:
            pass

    # Datetime handling
    dt_str = ""
    day_str = ""
    month_str = ""
    if isinstance(message_date, datetime):
        tz = ZoneInfo("Asia/Phnom_Penh")
        local_dt = message_date.astimezone(tz) if message_date.tzinfo else message_date.replace(tzinfo=tz)
        dt_str = local_dt.strftime("%Y-%m-%d %H:%M:%S")
        day_str = local_dt.strftime("%d")
        month_str = local_dt.strftime("%b")
    elif isinstance(message_date, str) and message_date:
        dt_str = message_date
        m_dt = re.search(r"(\d{4})-(\d{2})-(\d{2})", message_date)
        if m_dt:
            day_str = m_dt.group(3)
            try:
                month_str = date(int(m_dt.group(1)), int(m_dt.group(2)), int(m_dt.group(3))).strftime("%b")
            except Exception:
                month_str = "Nov"

    total_parasol = extract_posm_parasol_count(posm, text)
    brand_counts = parse_parasol_brand_matrix(posm, text)

    # Build image link
    image_link = image_url
    if not image_link and message_id:
        chat_short = str(chat_id).replace("-100", "").replace("-", "")
        image_link = f"https://t.me/c/{chat_short}/{message_id}"

    return ParasolReport(
        region=region,
        dealer=dealer,
        outlet_name=outlet_name,
        outlet_type=outlet_type,
        phone=phone,
        posm=posm,
        program=program,
        latitude=latitude,
        longitude=longitude,
        image=image_link,
        province=province,
        district=district,
        has=has_str,
        message_date=dt_str,
        message_id=message_id,
        sender=sender,
        raw=text,
        day=day_str,
        month=month_str,
        total_parasol=total_parasol,
        brand_counts=brand_counts,
        photo_count=photo_count,
        media_group_id=media_group_id,
        chat_id=chat_id,
    )


def _haversine_meters(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """Return great-circle distance in meters between two WGS84 coordinates."""
    r = 6_371_000.0
    phi1 = math.radians(lat1)
    phi2 = math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lon2 - lon1)
    a = math.sin(dphi / 2.0) ** 2 + math.cos(phi1) * math.cos(phi2) * math.sin(dlambda / 2.0) ** 2
    return 2.0 * r * math.atan2(math.sqrt(a), math.sqrt(max(0.0, 1.0 - a)))


def _normalize_outlet_key(name: str) -> str:
    """Normalize Outlet Name for duplicate matching (lowercase, strip spaces/punctuation)."""
    if not name:
        return ""
    cleaned = _normalize_form_text(name).lower()
    return re.sub(r"[\s\-_.,/\\'\"]+", "", cleaned)


def _normalize_phone_key(phone: str) -> str:
    """Normalize Cambodia phone to its last 8 digits for duplicate matching."""
    digits = re.sub(r"\D", "", phone or "")
    if len(digits) >= 8:
        return digits[-8:]
    return digits


def _is_duplicate_outlet(
    a: ParasolReport,
    b: ParasolReport,
    *,
    a_outlet: str,
    a_phone: str,
    b_outlet: str,
    b_phone: str,
    radius_meters: float = 50.0,
) -> bool:
    """Check if two reports represent the same outlet using Outlet Name, Phone, and Lat/Lon.

    Rules (within the same Dealer):
    1. Same Outlet Name + Same Phone (when both phones exist).
    2. Same Outlet Name + GPS within ``radius_meters`` (handles blank phone on one
       row and GPS jitter like 38.5m between SO and Team Leader).
    3. Same Phone (>=8 digits) + GPS within ``radius_meters`` (handles slight
       spelling differences in Outlet Name).
    4. Same Outlet Name + both missing GPS + same day/month (and compatible phone).
    """
    if (a.dealer or "").upper() != (b.dealer or "").upper():
        return False

    has_coords = (
        a.latitude is not None
        and a.longitude is not None
        and b.latitude is not None
        and b.longitude is not None
    )
    near_gps = (
        has_coords
        and _haversine_meters(a.latitude, a.longitude, b.latitude, b.longitude) <= radius_meters
    )
    same_outlet = bool(a_outlet and b_outlet and a_outlet == b_outlet)
    same_phone = bool(len(a_phone) >= 8 and len(b_phone) >= 8 and a_phone == b_phone)

    if same_outlet and same_phone:
        return True
    if same_outlet and near_gps:
        return True
    if same_phone and near_gps:
        return True
    if same_outlet and not has_coords and a.day == b.day and a.month == b.month:
        if not a_phone or not b_phone or same_phone:
            return True
    return False


def _merge_duplicate_fields(kept: ParasolReport, dup: ParasolReport) -> None:
    """Backfill any missing fields on the kept report from its duplicate."""
    if not kept.phone and dup.phone:
        kept.phone = dup.phone
    if kept.outlet_type == "Other Outlet" and dup.outlet_type in ("DS", "WS"):
        kept.outlet_type = dup.outlet_type
    if not kept.program and dup.program:
        kept.program = dup.program
    if (kept.latitude is None or kept.longitude is None) and (dup.latitude is not None and dup.longitude is not None):
        kept.latitude = dup.latitude
        kept.longitude = dup.longitude
        if not kept.province and dup.province:
            kept.province = dup.province
        if not kept.district and dup.district:
            kept.district = dup.district
        kept.has = "Yes"


def deduplicate_parasol_reports(
    reports: Sequence[ParasolReport],
    *,
    radius_meters: float = 50.0,
) -> list[ParasolReport]:
    """Deduplicate reports by Key (Dealer|MessageID) and Outlet Name / Phone / Lat-Lon."""
    seen_keys: set[str] = set()
    deduped: list[ParasolReport] = []
    # Index kept items by dealer for fast comparison
    by_dealer: dict[str, list[tuple[ParasolReport, str, str]]] = {}

    for r in reports:
        key = r.key
        if key in seen_keys:
            continue
        seen_keys.add(key)

        r_outlet = _normalize_outlet_key(r.outlet_name)
        r_phone = _normalize_phone_key(r.phone)
        dealer_key = (r.dealer or "").upper()

        matched_kept: ParasolReport | None = None
        for kept, k_outlet, k_phone in by_dealer.get(dealer_key, ()):
            if _is_duplicate_outlet(
                kept,
                r,
                a_outlet=k_outlet,
                a_phone=k_phone,
                b_outlet=r_outlet,
                b_phone=r_phone,
                radius_meters=radius_meters,
            ):
                matched_kept = kept
                break

        if matched_kept is not None:
            _merge_duplicate_fields(matched_kept, r)
            # Refresh cached normalized phone on matched_kept if it was just filled
            if r_phone:
                dealer_list = by_dealer[dealer_key]
                for idx, (k_rep, k_out, k_ph) in enumerate(dealer_list):
                    if k_rep is matched_kept and not k_ph:
                        dealer_list[idx] = (k_rep, k_out, _normalize_phone_key(k_rep.phone))
                        break
            continue

        deduped.append(r)
        by_dealer.setdefault(dealer_key, []).append((r, r_outlet, r_phone))

    for i, rep in enumerate(deduped, start=1):
        rep.no = i
    return deduped


def parse_parasol_chat_transcript(text: str, pin_geo=None) -> list[ParasolReport]:
    """Parse text chat transcript containing forwarded Parasol reports and GPS pins."""
    blocks = re.split(r"\n(?=\[\d{1,2}/\d{1,2}/\d{4}\s+\d{1,2}:\d{2}\])", text)
    messages = []
    header_pat = re.compile(
        r"^\[(?P<date>\d{1,2}/\d{1,2}/\d{4})\s+(?P<time>\d{1,2}:\d{2})\]\s+(?P<sender>[^:]+):\s*(?P<body>.*)$",
        re.DOTALL,
    )

    for i, blk in enumerate(blocks):
        blk = blk.strip()
        if not blk:
            continue
        m = header_pat.match(blk)
        if not m:
            continue
        date_str = m.group("date")
        time_str = m.group("time")
        sender_raw = m.group("sender").strip()
        body = m.group("body").strip()
        fwd_match = re.search(r"(?im)^\s*Forwarded\s+from\s+(.+?)\s*$", body)
        if fwd_match:
            sender_raw = fwd_match.group(1).strip()
        try:
            dt = datetime.strptime(f"{date_str} {time_str}", "%d/%m/%Y %H:%M")
        except ValueError:
            dt = datetime.now()

        photo_match = re.search(r"\[\s*(\d+)\s*photos?\s*\]", body, re.IGNORECASE)
        photos = int(photo_match.group(1)) if photo_match else (1 if "[ photo ]" in body.lower() else 0)
        coords = extract_coordinates(body)
        is_pin = bool(coords or "[ location ]" in body.lower())

        messages.append({
            "idx": i + 1,
            "dt": dt,
            "sender": sender_raw,
            "body": body,
            "coords": coords,
            "is_pin": is_pin,
            "photos": photos,
        })

    # Pair pins with forms
    reports: list[ParasolReport] = []
    for i, msg in enumerate(messages):
        if not is_parasol_report(msg["body"]):
            continue
        lat, lon = msg["coords"] if msg["coords"] else (None, None)
        photos = max(1, msg["photos"])

        if lat is None or lon is None:
            # Look ahead for a location pin from same sender within 5 minutes
            for next_msg in messages[i + 1: min(len(messages), i + 6)]:
                dt_diff = abs((next_msg["dt"] - msg["dt"]).total_seconds())
                if next_msg["is_pin"] and next_msg["coords"] and dt_diff <= 300:
                    lat, lon = next_msg["coords"]
                    break
                if next_msg["photos"] > 0:
                    photos += next_msg["photos"]

        rep = parse_parasol_report(
            msg["body"],
            message_id=msg["idx"],
            message_date=msg["dt"],
            sender=msg["sender"],
            latitude=lat,
            longitude=lon,
            photo_count=photos,
            pin_geo=pin_geo,
        )
        if rep:
            reports.append(rep)

    return deduplicate_parasol_reports(reports)
