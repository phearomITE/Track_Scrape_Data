"""Commune Priority lookup and GPS/Text commune resolver.

Maps GPS coordinates (via ReferencePinGeography / Map_KML.kml) and fallback
commune names (via Location_All.xlsx) to official commune priority tiers
(``First Priority``, ``Second Priority``, ``Normal``) loaded from
``reference/Commune_Priority.xlsx``.
"""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

import openpyxl

from .pin_geography import PinGeography, ReferencePinGeography, default_pin_geography

PRIORITY_FIRST = "First Priority"
PRIORITY_SECOND = "Second Priority"
PRIORITY_NORMAL = "Normal"
VALID_PRIORITIES = (PRIORITY_FIRST, PRIORITY_SECOND, PRIORITY_NORMAL)

_KHMER_PREFIX_RE = re.compile(r"^(?:ឃុំ|សង្កាត់|ស្រុក|ខណ្ឌ|ក្រុង|ខេត្ត)\s*")
_NON_WORD_RE = re.compile(r"[\s\-_.,/\\|()\[\]{}:;'\"]+")
_ZERO_WIDTH_RE = re.compile(r"[\u200b\u200c\u200d\ufeff]")


@dataclass(frozen=True, slots=True)
class PriorityEntry:
    com_code: str
    commune_name: str
    district_name: str
    province_name: str
    grade: str
    status: str


@dataclass(frozen=True, slots=True)
class ResolvedCommunePriority:
    com_code: str
    commune: str
    district: str
    province: str
    grade: str
    priority_status: str
    source: str  # "gps", "location_text", or ""


def normalize_com_code(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, (int, float)):
        raw = str(int(value))
    else:
        raw = str(value).strip()
        if raw.endswith(".0"):
            raw = raw[:-2]
    digits = "".join(ch for ch in raw if ch.isdigit())
    return digits.lstrip("0") or digits


def normalize_priority_status(value: object) -> str:
    raw = str(value or "").strip().lower()
    if not raw:
        return ""
    if "first" in raw or raw in {"1", "p1", "1st"}:
        return PRIORITY_FIRST
    if "second" in raw or raw in {"2", "p2", "2nd"}:
        return PRIORITY_SECOND
    if "normal" in raw or raw in {"3", "p3", "n"}:
        return PRIORITY_NORMAL
    return str(value).strip()


def _clean_place_name(text: str) -> str:
    cleaned = _ZERO_WIDTH_RE.sub("", str(text or "")).strip()
    cleaned = unicodedata.normalize("NFC", cleaned)
    cleaned = _KHMER_PREFIX_RE.sub("", cleaned)
    cleaned = _NON_WORD_RE.sub("", cleaned).lower()
    return cleaned


class CommunePriorityLookup:
    """Resolve GPS pins and fallback commune text to Commune + Priority Tier."""

    def __init__(
        self,
        priority_xlsx: Path,
        location_xlsx: Path | None = None,
        pin_geography: ReferencePinGeography | None = None,
    ) -> None:
        self.priority_by_code: dict[str, PriorityEntry] = {}
        self.by_dealer_place: dict[tuple[str, str], list[PinGeography]] = {}
        self.by_place: dict[str, list[PinGeography]] = {}
        self.pin_geography = pin_geography
        self.location_xlsx = location_xlsx

        if priority_xlsx.exists():
            self._load_priority_workbook(priority_xlsx)
        if location_xlsx is not None and location_xlsx.exists():
            self._load_location_names(location_xlsx)

    def _load_priority_workbook(self, path: Path) -> None:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            sheet_name = (
                "Beer Perf. by Commune"
                if "Beer Perf. by Commune" in wb.sheetnames
                else wb.sheetnames[0]
            )
            ws = wb[sheet_name]
            rows = list(ws.iter_rows(min_row=1, values_only=True))
        finally:
            wb.close()

        header_idx = 0
        col_map: dict[str, int] = {}
        for idx, row in enumerate(rows[:10]):
            labels = [str(c or "").strip().lower() for c in row]
            if any("com_code" in lbl or "commune" in lbl for lbl in labels):
                header_idx = idx
                for c_idx, lbl in enumerate(labels):
                    col_map[lbl] = c_idx
                break

        code_idx = col_map.get("com_code", 3)
        prov_idx = col_map.get("province", 0)
        dist_idx = col_map.get("district name", 2)
        comm_idx = col_map.get("commune name", 4)
        grade_idx = col_map.get("grade commune", 5)
        status_idx = col_map.get("status", 6)

        for row in rows[header_idx + 1 :]:
            if len(row) <= max(code_idx, status_idx):
                continue
            code = normalize_com_code(row[code_idx])
            if not code:
                continue
            status = normalize_priority_status(row[status_idx]) or PRIORITY_NORMAL
            entry = PriorityEntry(
                com_code=code,
                commune_name=str(row[comm_idx] or "").strip(),
                district_name=str(row[dist_idx] or "").strip(),
                province_name=str(row[prov_idx] or "").strip(),
                grade=str(row[grade_idx] or "").strip(),
                status=status,
            )
            self.priority_by_code[code] = entry

    def _load_location_names(self, path: Path) -> None:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.active
            rows = list(ws.iter_rows(min_row=1, values_only=True))
        finally:
            wb.close()
        if not rows:
            return
        headers = [str(c or "").strip().lower() for c in rows[0]]

        def _col(*candidates: str, default: int = -1) -> int:
            for cand in candidates:
                if cand in headers:
                    return headers.index(cand)
            return default

        code_i = _col("com_code", default=0)
        pro_en_i = _col("pro_name", default=2)
        dis_en_i = _col("dis_name", default=5)
        com_en_i = _col("com_name", default=8)
        com_kh_i = _col("com_name (khmer)", default=9)
        dealer_i = _col("dealer", default=11)

        for row in rows[1:]:
            if len(row) <= max(code_i, com_en_i):
                continue
            code = normalize_com_code(row[code_i])
            if not code:
                continue
            geo = PinGeography(
                province=str(row[pro_en_i] or "").strip(),
                district=str(row[dis_en_i] or "").strip(),
                com_code=code,
                commune=str(row[com_en_i] or "").strip(),
            )
            dealer = str(row[dealer_i] or "").strip().upper() if dealer_i >= 0 else ""
            names = [
                str(row[com_en_i] or "").strip(),
                str(row[com_kh_i] or "").strip() if com_kh_i >= 0 else "",
            ]
            for raw_name in names:
                key = _clean_place_name(raw_name)
                if len(key) < 3:
                    continue
                self.by_place.setdefault(key, []).append(geo)
                if dealer:
                    self.by_dealer_place.setdefault((dealer, key), []).append(geo)

    def priority_for_code(self, com_code: object) -> PriorityEntry | None:
        code = normalize_com_code(com_code)
        if not code:
            return None
        return self.priority_by_code.get(code)

    def resolve_pin(
        self,
        latitude: float | None,
        longitude: float | None,
        *,
        dealer: str = "",
        location_text: str = "",
    ) -> ResolvedCommunePriority:
        # 1. GPS pin -> ReferencePinGeography -> Commune_Priority
        if (
            latitude is not None
            and longitude is not None
            and self.pin_geography is not None
        ):
            geo = self.pin_geography.resolve(float(latitude), float(longitude))
            if geo is not None and (geo.com_code or geo.commune):
                code = normalize_com_code(geo.com_code)
                entry = self.priority_by_code.get(code)
                return ResolvedCommunePriority(
                    com_code=code,
                    commune=geo.commune or (entry.commune_name if entry else ""),
                    district=geo.district or (entry.district_name if entry else ""),
                    province=geo.province or (entry.province_name if entry else ""),
                    grade=entry.grade if entry else "",
                    priority_status=entry.status if entry else PRIORITY_NORMAL,
                    source="gps",
                )

        # 2. Fallback: match commune name inside location_text (e.g. Engagement messages)
        if location_text:
            matched = self._match_location_text(location_text, dealer=dealer)
            if matched is not None:
                code = normalize_com_code(matched.com_code)
                entry = self.priority_by_code.get(code)
                return ResolvedCommunePriority(
                    com_code=code,
                    commune=matched.commune or (entry.commune_name if entry else ""),
                    district=matched.district or (entry.district_name if entry else ""),
                    province=matched.province or (entry.province_name if entry else ""),
                    grade=entry.grade if entry else "",
                    priority_status=entry.status if entry else PRIORITY_NORMAL,
                    source="location_text",
                )

        return ResolvedCommunePriority(
            com_code="",
            commune="",
            district="",
            province="",
            grade="",
            priority_status="",
            source="",
        )

    def _match_location_text(self, text: str, *, dealer: str = "") -> PinGeography | None:
        cleaned_full = _clean_place_name(text)
        if not cleaned_full:
            return None
        dealer_key = str(dealer or "").strip().upper()

        # Extract explicit Khmer commune chunks (`ឃុំ...`, `សង្កាត់...`) and delimited chunks
        kh_commune_tokens = [
            _clean_place_name(m.group(1))
            for m in re.finditer(r"(?:ឃុំ|សង្កាត់)\s*([^\s,;\n/|]+)", text)
        ]
        chunks = [c for c in kh_commune_tokens if len(c) >= 3] + [
            _clean_place_name(part)
            for part in re.split(r"[,;\n/|]+", text)
            if len(_clean_place_name(part)) >= 3
        ]
        if dealer_key:
            for chunk in chunks:
                hits = self.by_dealer_place.get((dealer_key, chunk))
                if hits:
                    return hits[0]
            # Longest commune name contained in cleaned_full for this dealer
            dealer_candidates = [
                (place_key, geos[0])
                for (dlr, place_key), geos in self.by_dealer_place.items()
                if dlr == dealer_key and len(place_key) >= 4 and place_key in cleaned_full
            ]
            if dealer_candidates:
                dealer_candidates.sort(key=lambda item: len(item[0]), reverse=True)
                return dealer_candidates[0][1]

        for chunk in chunks:
            hits = self.by_place.get(chunk)
            if len(hits or []) == 1:
                return hits[0]
        return None


@lru_cache(maxsize=4)
def default_commune_priority(
    project_root: Path | None = None,
) -> CommunePriorityLookup:
    root = Path(project_root) if project_root else Path(__file__).resolve().parent.parent
    priority_xlsx = root / "reference" / "Commune_Priority.xlsx"
    location_xlsx = root / "reference" / "Location_All.xlsx"
    pin_geo = default_pin_geography(root)
    return CommunePriorityLookup(
        priority_xlsx=priority_xlsx,
        location_xlsx=location_xlsx,
        pin_geography=pin_geo,
    )
