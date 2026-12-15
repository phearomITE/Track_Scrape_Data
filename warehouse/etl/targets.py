from __future__ import annotations

import csv
from decimal import Decimal, InvalidOperation
import re
from datetime import date
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook

from banner_tracker.groups import region_for_dealer


SHEET_PATTERN = re.compile(r"^Target_(\d{2})(?:-(\d{4}))?$", re.IGNORECASE)


def discover_target_workbooks(primary: Path, extra_directory: Path | None = None) -> list[Path]:
    """Return target workbooks in deterministic order without duplicates.

    ``primary`` remains compatible with the original single-workbook setup.
    Optional historical workbooks or monthly CSV files can be dropped into ``extra_directory``;
    this is useful for January-July targets without rewriting the August and
    September workbook.
    """
    candidates: list[Path] = [primary]
    if extra_directory and extra_directory.exists():
        candidates.extend(sorted(extra_directory.glob("*.xlsx")))
        candidates.extend(sorted(extra_directory.glob("*.xlsm")))
        candidates.extend(sorted(extra_directory.glob("*.csv")))

    result: list[Path] = []
    seen: set[Path] = set()
    for candidate in candidates:
        resolved = candidate.resolve()
        if resolved in seen:
            continue
        seen.add(resolved)
        if candidate.exists():
            result.append(candidate)
    if not result:
        raise FileNotFoundError(
            f"No target workbook found. Checked {primary.resolve()}"
            + (f" and {extra_directory.resolve()}" if extra_directory else "")
        )
    return result


def read_dealer_targets(path: Path, default_year: int = 2026) -> list[dict]:
    """Read Target_MM[-YYYY] sheets, forward-fill regions, and omit totals.

    Historical workbooks supplied by the business use names such as
    ``Target_01`` while the current workbook uses ``Target_08-2026``. Sheets
    without a year use ``default_year``. Blank dealer targets are interpreted
    as zero because the approved January-July workbook uses blank cells for
    zero allocations (notably April 2026).
    """
    if not path.exists():
        raise FileNotFoundError(f"Target workbook not found: {path.resolve()}")
    if path.suffix.lower() == ".csv":
        return _read_csv_targets(path)
    workbook = load_workbook(path, read_only=True, data_only=True)
    targets: list[dict] = []
    for sheet in workbook.worksheets:
        match = SHEET_PATTERN.match(sheet.title.strip())
        if not match:
            continue
        month = int(match.group(1))
        year = int(match.group(2) or default_year)
        if month < 1 or month > 12:
            raise ValueError(f"Invalid target month in sheet {sheet.title!r}")
        target_month = date(year, month, 1).isoformat()
        current_region = ""
        for region_value, dealer_value, target_value, *_ in sheet.iter_rows(min_row=2, values_only=True):
            region = str(region_value or "").strip().upper()
            dealer = str(dealer_value or "").strip().upper()
            if region.startswith("TOTAL") or region.startswith("GRAND TOTAL"):
                continue
            if dealer.startswith("TOTAL") or dealer.startswith("GRAND TOTAL"):
                continue
            if region:
                current_region = region
            if not dealer:
                continue
            if not current_region:
                raise ValueError(
                    f"Missing region in {sheet.title} before dealer {dealer}"
                )
            canonical_region = region_for_dealer(dealer)
            if not canonical_region:
                raise ValueError(
                    f"Unknown dealer in {sheet.title}: {dealer}. "
                    "Add it to banner_tracker/groups.py before loading targets."
                )
            if target_value is None or str(target_value).strip() == "":
                target = 0
            else:
                try:
                    target = int(float(str(target_value).replace(",", "").strip()))
                except (TypeError, ValueError) as exc:
                    raise ValueError(f"Invalid target in {sheet.title} for {dealer}: {target_value!r}") from exc
            if target < 0:
                raise ValueError(f"Negative target in {sheet.title} for {dealer}")
            targets.append({
                "target_month": target_month,
                # Dealer is authoritative. The source workbook uses merged or
                # blank Region cells and relies on forward-fill; one misplaced
                # boundary previously loaded KRG7 as R4 instead of R5.
                "region": canonical_region,
                "dealer_code": dealer,
                "banner_target": target,
                "source_sheet": sheet.title,
            })
    workbook.close()
    if not targets:
        raise ValueError(f"No Target_MM[-YYYY] dealer rows found in {path}")
    return targets


def read_all_dealer_targets(paths: Iterable[Path], default_year: int = 2026) -> list[dict]:
    """Read and combine workbooks, rejecting duplicate month/dealer values."""
    combined: dict[tuple[str, str], dict] = {}
    origins: dict[tuple[str, str], str] = {}
    for path in paths:
        for row in read_dealer_targets(path, default_year=default_year):
            key = (row["target_month"], row["dealer_code"])
            if key in combined:
                previous = combined[key]
                if (
                    previous["banner_target"] != row["banner_target"]
                    or previous["region"] != row["region"]
                ):
                    raise ValueError(
                        "Conflicting target for "
                        f"{key[0]} / {key[1]} in {origins[key]} and {path.name}"
                    )
                continue
            combined[key] = row
            origins[key] = path.name
    if not combined:
        raise ValueError("No dealer target rows were found in the supplied workbooks")
    return [combined[key] for key in sorted(combined)]


def _read_csv_targets(path: Path) -> list[dict]:
    """Read approved monthly allocations shared by Excel and the warehouse."""
    targets = []
    seen = set()
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream)
        required = {"target_month", "region", "dealer_code", "banner_target"}
        if not required.issubset(reader.fieldnames or []):
            raise ValueError(f"Missing target CSV columns in {path.name}")
        for row in reader:
            dealer = row["dealer_code"].strip().upper()
            region = region_for_dealer(dealer)
            if not region:
                raise ValueError(f"Unknown dealer in {path.name}: {dealer}")
            month = date.fromisoformat(row["target_month"].strip())
            if month.day != 1:
                raise ValueError("target_month must be the first day of the month")
            try:
                value = Decimal(row["banner_target"].strip())
                if not value.is_finite() or value < 0 or value != value.to_integral_value():
                    raise ValueError("Target must be a nonnegative integer")
                target = int(value)
            except (InvalidOperation, ValueError) as exc:
                raise ValueError(f"Invalid target in {path.name} for {dealer}") from exc
            if row["region"].strip().upper() != region:
                raise ValueError(f"Incorrect region in {path.name} for {dealer}")
            key = (month.isoformat(), dealer)
            if key in seen:
                raise ValueError(f"Duplicate target in {path.name}: {key}")
            seen.add(key)
            targets.append({"target_month": month.isoformat(), "region": region,
                            "dealer_code": dealer, "banner_target": target,
                            "source_sheet": path.stem})
    if not targets:
        raise ValueError(f"No dealer target rows found in {path.name}")
    return targets
