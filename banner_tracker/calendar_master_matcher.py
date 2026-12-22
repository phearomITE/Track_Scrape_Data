"""Master Outlet matching engine for CMFB Calendar 2027 tracking.

Matches Telegram-scraped Calendar reports (with user pin locations) against
the regional Master Outlet workbooks (R1_Outlet.xlsx .. R8_Outlet.xlsx) using:
  - Outlet Name
  - Phone Number (normalized Cambodia phone formats)
  - Latitude / Longtitude (Haversine distance with 30m boundary)
  - PRO_Name (Province)
  - DIS_Name (District)
"""
from __future__ import annotations

import math
import re
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path
from typing import Iterable, Sequence

import openpyxl

from .calendar_parser import CalendarReport

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_MASTER_DIR = ROOT / "reference" / "calendar_master_outlets"
DEFAULT_GPS_BOUNDARY_METERS = 30.0
_GRID_DEG = 0.001  # ~111m latitude bucket for O(1) spatial candidate lookup


@dataclass(frozen=True)
class MasterOutlet:
    region: str
    dealer: str
    outlet_code: str
    outlet_name: str
    phone_number: str
    latitude: float | None
    longitude: float | None
    status: str
    com_code: str
    pro_name: str
    dis_code: str
    dis_name: str
    com_name: str
    # Pre-normalized fields for fast matching
    name_norm: str
    phone_tokens: tuple[str, ...]
    pro_norm: str
    dis_norm: str


@dataclass
class OutletMatchResult:
    report: CalendarReport
    matched: bool
    master: MasterOutlet | None = None
    distance_m: float | None = None
    gps_within_boundary: bool = False
    phone_match: bool = False
    name_match: bool = False
    pro_match: bool = False
    dis_match: bool = False
    matched_rule: str = "Not in Master"

    @property
    def match_status(self) -> str:
        return "Matched" if self.matched else "Unmatched"

    @property
    def pro_dis_match(self) -> bool:
        return self.pro_match and self.dis_match


def haversine_meters(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """Calculate great-circle distance in meters between two WGS84 coordinates."""
    radius_m = 6371000.0
    p1 = math.radians(lat1)
    p2 = math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2.0) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2.0) ** 2
    return 2.0 * radius_m * math.asin(min(1.0, math.sqrt(a)))


def normalize_phone_tokens(raw_phone: object) -> tuple[str, ...]:
    """Extract normalized Cambodia phone number tokens (e.g. '85512345678' -> '12345678')."""
    if raw_phone is None:
        return ()
    text = str(raw_phone).strip()
    if not text or text == "0":
        return ()

    # Handle floats read from Excel (e.g. 85512345678.0)
    if re.fullmatch(r"\d+\.0+", text):
        text = text.split(".", 1)[0]

    # Split multiple phone numbers separated by /, comma, newline, or multiple spaces
    parts = re.split(r"[,;/\n]+|\s{2,}", text)
    tokens: list[str] = []
    for part in parts:
        # Also handle two 8-10 digit numbers separated by single space (e.g. "017759775 098867986")
        subparts = re.findall(r"\+?\d[\d\-\.\s]{6,15}\d", part) or [part]
        for sp in subparts:
            digits = re.sub(r"\D+", "", sp)
            if digits.startswith("855"):
                digits = digits[3:]
            digits = digits.lstrip("0")
            if 7 <= len(digits) <= 10 and digits not in tokens:
                tokens.append(digits)
    return tuple(tokens)


def normalize_name(text: object) -> str:
    """Normalize outlet name for comparison."""
    if text is None:
        return ""
    s = str(text).strip().casefold()
    # Remove decorative punctuation while preserving Khmer and Latin letters/numbers
    s = re.sub(r"[\*_\-\.\(\)\[\],;:/\\]+", " ", s)
    return " ".join(s.split())


def normalize_geo_name(text: object) -> str:
    """Normalize Province/District name for tolerant comparison."""
    if text is None:
        return ""
    s = str(text).strip().casefold()
    s = re.sub(r"[^a-z0-9\u1780-\u17ff]+", "", s)
    return s


def _name_similarity(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    return SequenceMatcher(None, a, b).ratio()


def _geo_match(a: str, b: str) -> bool:
    """Match normalized province/district names, tolerating Latin romanization variants (e.g. Chrouy Changvar vs Chraoy Chongvar)."""
    if not a or not b:
        return False
    if a == b:
        return True
    return SequenceMatcher(None, a, b).ratio() >= 0.82


def _grid_key(lat: float, lon: float) -> tuple[int, int]:
    return (int(math.floor(lat / _GRID_DEG)), int(math.floor(lon / _GRID_DEG)))


class MasterOutletIndex:
    """Indexed repository of Master Outlets for fast multi-rule matching."""

    def __init__(self, outlets: Sequence[MasterOutlet]) -> None:
        self.outlets: list[MasterOutlet] = list(outlets)
        self._by_phone: dict[str, list[MasterOutlet]] = {}
        self._by_name: dict[str, list[MasterOutlet]] = {}
        self._by_grid: dict[tuple[int, int], list[MasterOutlet]] = {}

        for outlet in self.outlets:
            for tok in outlet.phone_tokens:
                self._by_phone.setdefault(tok, []).append(outlet)
            if outlet.name_norm:
                self._by_name.setdefault(outlet.name_norm, []).append(outlet)
            if outlet.latitude is not None and outlet.longitude is not None:
                gk = _grid_key(outlet.latitude, outlet.longitude)
                self._by_grid.setdefault(gk, []).append(outlet)

    @property
    def total_count(self) -> int:
        return len(self.outlets)

    @classmethod
    def from_directory(cls, master_dir: Path | None = None) -> "MasterOutletIndex":
        directory = Path(master_dir) if master_dir else DEFAULT_MASTER_DIR
        if not directory.is_dir():
            return cls([])

        outlets: list[MasterOutlet] = []
        for xlsx_path in sorted(directory.glob("*.xlsx")):
            if xlsx_path.name.startswith("~$"):
                continue
            wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
            try:
                ws = wb.active
                headers: list[str] = []
                for row_idx, row in enumerate(ws.iter_rows(values_only=True)):
                    if row_idx == 0:
                        headers = [str(c or "").strip().casefold() for c in row]
                        continue
                    if not row:
                        continue

                    # Map by header name with positional fallback
                    def _get(col_names: tuple[str, ...], pos: int) -> object:
                        for name in col_names:
                            if name in headers:
                                idx = headers.index(name)
                                if idx < len(row):
                                    return row[idx]
                        return row[pos] if pos < len(row) else None

                    outlet_name = str(_get(("outlet name",), 3) or "").strip()
                    if not outlet_name:
                        continue

                    lat_raw = _get(("latitude", "lat"), 5)
                    lon_raw = _get(("longtitude", "longitude", "lon"), 6)
                    try:
                        lat = float(lat_raw) if lat_raw is not None and str(lat_raw).strip() != "" else None
                    except (ValueError, TypeError):
                        lat = None
                    try:
                        lon = float(lon_raw) if lon_raw is not None and str(lon_raw).strip() != "" else None
                    except (ValueError, TypeError):
                        lon = None

                    phone_raw = _get(("phone number", "phone"), 4)
                    phone_str = ""
                    if phone_raw is not None:
                        phone_str = str(phone_raw).strip()
                        if re.fullmatch(r"\d+\.0+", phone_str):
                            phone_str = phone_str.split(".", 1)[0]

                    code_raw = _get(("outlet code",), 2)
                    code_str = ""
                    if code_raw is not None:
                        code_str = str(code_raw).strip()
                        if re.fullmatch(r"\d+\.0+", code_str):
                            code_str = code_str.split(".", 1)[0]

                    pro_name = str(_get(("pro_name", "province"), 9) or "").strip()
                    dis_name = str(_get(("dis_name", "district"), 11) or "").strip()

                    outlets.append(
                        MasterOutlet(
                            region=str(_get(("region",), 0) or "").strip(),
                            dealer=str(_get(("dealer",), 1) or "").strip(),
                            outlet_code=code_str,
                            outlet_name=outlet_name,
                            phone_number=phone_str,
                            latitude=lat,
                            longitude=lon,
                            status=str(_get(("statue", "status"), 7) or "").strip(),
                            com_code=str(_get(("com_code",), 8) or "").strip(),
                            pro_name=pro_name,
                            dis_code=str(_get(("dis_code",), 10) or "").strip(),
                            dis_name=dis_name,
                            com_name=str(_get(("com_name",), 12) or "").strip(),
                            name_norm=normalize_name(outlet_name),
                            phone_tokens=normalize_phone_tokens(phone_raw),
                            pro_norm=normalize_geo_name(pro_name),
                            dis_norm=normalize_geo_name(dis_name),
                        )
                    )
            finally:
                wb.close()
        return cls(outlets)

    def _nearby_by_gps(
        self, lat: float, lon: float, boundary_m: float = DEFAULT_GPS_BOUNDARY_METERS
    ) -> list[tuple[float, MasterOutlet]]:
        """Find all master outlets within boundary_m meters using 3x3 spatial grid neighborhood."""
        gx, gy = _grid_key(lat, lon)
        # Number of grid cells to search around (gx, gy)
        cell_radius = max(1, int(math.ceil(boundary_m / 90.0)))
        hits: list[tuple[float, MasterOutlet]] = []
        for dx in range(-cell_radius, cell_radius + 1):
            for dy in range(-cell_radius, cell_radius + 1):
                for m in self._by_grid.get((gx + dx, gy + dy), ()):
                    if m.latitude is None or m.longitude is None:
                        continue
                    dist = haversine_meters(lat, lon, m.latitude, m.longitude)
                    if dist <= boundary_m:
                        hits.append((dist, m))
        hits.sort(key=lambda item: item[0])
        return hits

    def match_report(
        self,
        report: CalendarReport,
        gps_boundary_m: float = DEFAULT_GPS_BOUNDARY_METERS,
    ) -> OutletMatchResult:
        """Match a single Telegram CalendarReport against Master Outlets."""
        if not self.outlets:
            return OutletMatchResult(report=report, matched=False, matched_rule="Master List Empty")

        r_phones = set(normalize_phone_tokens(report.phone))
        r_name = normalize_name(report.outlet_name)
        r_pro = normalize_geo_name(report.province)
        r_dis = normalize_geo_name(report.district)
        has_gps = report.latitude is not None and report.longitude is not None

        # Collect unique candidate master outlets by object id
        candidates: dict[int, MasterOutlet] = {}

        # 1. Candidates within GPS 30m boundary
        if has_gps:
            for _dist, m in self._nearby_by_gps(report.latitude, report.longitude, gps_boundary_m):
                candidates[id(m)] = m

        # 2. Candidates matching normalized Phone Number
        for tok in r_phones:
            for m in self._by_phone.get(tok, ()):
                candidates[id(m)] = m

        # 3. Candidates matching exact normalized Outlet Name
        if r_name:
            for m in self._by_name.get(r_name, ()):
                candidates[id(m)] = m

        if not candidates:
            return OutletMatchResult(report=report, matched=False, matched_rule="Not in Master")

        best_score: tuple | None = None
        best_result: OutletMatchResult | None = None

        for m in candidates.values():
            dist: float | None = None
            if has_gps and m.latitude is not None and m.longitude is not None:
                dist = haversine_meters(report.latitude, report.longitude, m.latitude, m.longitude)

            gps_ok = dist is not None and dist <= gps_boundary_m
            phone_ok = bool(r_phones and m.phone_tokens and (r_phones & set(m.phone_tokens)))
            name_sim = _name_similarity(r_name, m.name_norm) if (r_name and m.name_norm) else 0.0
            name_ok = bool(r_name and m.name_norm and (r_name == m.name_norm or name_sim >= 0.85))
            pro_ok = _geo_match(r_pro, m.pro_norm)
            dis_ok = _geo_match(r_dis, m.dis_norm)

            # Qualification rule:
            # Must satisfy at least one strong identity signal:
            #   (a) GPS within 30m boundary, OR
            #   (b) Exact Phone Number match, OR
            #   (c) Outlet Name match + PRO_Name & DIS_Name match
            qualifies = gps_ok or phone_ok or (name_ok and pro_ok and dis_ok)
            if not qualifies:
                continue

            # Ranking tuple (higher is better):
            # Prioritize multi-field agreement, then phone/gps/name, then smallest distance
            score = (
                int(gps_ok) + int(phone_ok) + int(name_ok),
                int(gps_ok and phone_ok),
                int(phone_ok),
                int(gps_ok),
                int(name_ok),
                int(pro_ok) + int(dis_ok),
                round(name_sim, 3),
                -(dist if dist is not None else 999999.0),
            )

            if best_score is None or score > best_score:
                best_score = score
                rules_hit: list[str] = []
                if gps_ok:
                    rules_hit.append(f"GPS (<={int(gps_boundary_m)}m)")
                if phone_ok:
                    rules_hit.append("Phone")
                if name_ok:
                    rules_hit.append("Name")
                if pro_ok and dis_ok:
                    rules_hit.append("PRO/DIS")
                elif pro_ok:
                    rules_hit.append("PRO")

                best_result = OutletMatchResult(
                    report=report,
                    matched=True,
                    master=m,
                    distance_m=round(dist, 1) if dist is not None else None,
                    gps_within_boundary=gps_ok,
                    phone_match=phone_ok,
                    name_match=name_ok,
                    pro_match=pro_ok,
                    dis_match=dis_ok,
                    matched_rule=" + ".join(rules_hit) if rules_hit else "Matched",
                )

        if best_result is not None:
            return best_result

        return OutletMatchResult(report=report, matched=False, matched_rule="Not in Master")

    def match_reports(
        self,
        reports: Iterable[CalendarReport],
        gps_boundary_m: float = DEFAULT_GPS_BOUNDARY_METERS,
    ) -> list[OutletMatchResult]:
        return [self.match_report(r, gps_boundary_m=gps_boundary_m) for r in reports]


_CACHED_INDEX: MasterOutletIndex | None = None


def default_master_outlet_index(master_dir: Path | None = None) -> MasterOutletIndex:
    """Load (and cache) the default Master Outlet index from reference/calendar_master_outlets."""
    global _CACHED_INDEX
    if master_dir is not None:
        return MasterOutletIndex.from_directory(master_dir)
    if _CACHED_INDEX is None:
        _CACHED_INDEX = MasterOutletIndex.from_directory(DEFAULT_MASTER_DIR)
    return _CACHED_INDEX
