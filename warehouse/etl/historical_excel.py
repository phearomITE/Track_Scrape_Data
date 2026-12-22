from __future__ import annotations

import hashlib
import io
import re
import zipfile
from datetime import date, datetime, time
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel


BRAND_COLUMNS = (
    "CBC", "CB 4.4", "CB Black", "CB Lite", "C-Cola", "C-ED", "C-Sport",
    "CB Wedding", "Dazz", "DAZZ ZERO", "Exprez", "Wurkz Ice", "Wurkz",
    "Water", "IZE",
)
SUPPORT_REFERENCE = re.compile(r"_Banner_Formula_Data!\$[A-Z]+\$(\d+)", re.I)


def _synthetic_group_id(dealer: str) -> int:
    digest = hashlib.sha256(f"clean-history:{dealer}".encode()).digest()
    return -(7_000_000_000_000_000 + int.from_bytes(digest[:6], "big"))


def _integer(value, default=None):
    if value in (None, ""):
        return default
    try:
        return int(float(str(value).strip()))
    except (TypeError, ValueError):
        return default


def _normalized_header(value: object) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip()).casefold()


def _historical_message_id(source_name: str, source_row: int) -> int:
    digest = hashlib.sha256(f"{source_name}:{source_row}".encode()).digest()
    return 800_000_000_000_000 + int.from_bytes(digest[:6], "big")


def _excel_datetime(value: object, epoch) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, time.min)
    if isinstance(value, (int, float)):
        try:
            converted = from_excel(value, epoch)
        except (TypeError, ValueError, OverflowError):
            return None
        return converted if isinstance(converted, datetime) else None
    if isinstance(value, str) and value.strip():
        candidate = value.strip()
        try:
            return datetime.fromisoformat(candidate)
        except ValueError:
            for pattern in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y"):
                try:
                    return datetime.strptime(candidate, pattern)
                except ValueError:
                    continue
    return None


def _coordinate(value: object, *, latitude: bool) -> float | None:
    if value in (None, ""):
        return None
    text = str(value).strip()
    # Five July latitude cells contain a pasted suffix such as
    # ``11.809670,104`` or a trailing comma. Longitude is already present in
    # its own column, so the first numeric token is the intended latitude.
    if "," in text:
        text = text.split(",", 1)[0].strip()
    try:
        number = round(float(text), 6)
    except (TypeError, ValueError):
        return None
    minimum, maximum = (-90, 90) if latitude else (-180, 180)
    return number if minimum <= number <= maximum else None


def read_banner_history_archive(path: Path) -> tuple[list[dict], list[dict]]:
    """Read the authoritative January-July monthly Banner workbooks.

    The supplied files are prior exports, so their visible brand quantity
    columns are authoritative. Header-row, header-name, and Excel serial-date
    variations are normalized without re-parsing the historical raw text.
    """
    if not path.exists():
        raise FileNotFoundError(f"Banner history archive not found: {path.resolve()}")

    forms: list[dict] = []
    details: list[dict] = []
    cambodia = ZoneInfo("Asia/Phnom_Penh")
    required_headers = {
        "region", "dealer", "outlet name", "outlet type", "phone",
        "banner", "latitude", "longitude", "message date", "message id", "sender",
        "raw", *(_normalized_header(brand) for brand in BRAND_COLUMNS),
    }

    with zipfile.ZipFile(path) as archive:
        workbook_names = sorted(
            name for name in archive.namelist()
            if name.casefold().endswith(".xlsx") and not Path(name).name.startswith("~$")
        )
        if len(workbook_names) != 7:
            raise ValueError(
                f"Expected 7 monthly Banner workbooks in {path.name}; found {len(workbook_names)}"
            )

        for workbook_name in workbook_names:
            month_match = re.match(r"(0[1-7])\.", Path(workbook_name).name)
            if not month_match:
                raise ValueError(f"Cannot determine expected month from {workbook_name}")
            expected_month = int(month_match.group(1))
            book = load_workbook(
                io.BytesIO(archive.read(workbook_name)), read_only=True, data_only=True
            )
            try:
                if "Deployed_Telegram" not in book.sheetnames:
                    raise ValueError(f"{workbook_name} is missing Deployed_Telegram")
                sheet = book["Deployed_Telegram"]
                header_row = None
                headers: list[str] = []
                for row_number, row in enumerate(
                    sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 10), values_only=True),
                    start=1,
                ):
                    candidate = [_normalized_header(value) for value in row]
                    if "region" in candidate and "dealer" in candidate:
                        header_row = row_number
                        headers = candidate
                        break
                if header_row is None:
                    raise ValueError(f"Cannot find header row in {workbook_name}")

                aliases = {
                    "banner type": "banner",
                    "message": "message date",
                    "raw text": "raw",
                    "has location": "has",
                }
                headers = [aliases.get(name, name) for name in headers]
                index = {name: position for position, name in enumerate(headers) if name}
                missing = sorted(required_headers - index.keys())
                if missing:
                    raise ValueError(
                        f"{workbook_name} is missing columns: {', '.join(missing)}"
                    )

                for source_row, row in enumerate(
                    sheet.iter_rows(min_row=header_row + 1, values_only=True),
                    start=header_row + 1,
                ):
                    region = str(row[index["region"]] or "").strip().upper()
                    dealer = str(row[index["dealer"]] or "").strip().upper()
                    if not region and not dealer:
                        continue
                    reported = _excel_datetime(row[index["message date"]], book.epoch)
                    # A handful of visually formatted trailing rows contain a
                    # dealer label but no date, message, coordinates, or brand
                    # values. They are not reports and are intentionally skipped.
                    if not region or not dealer or reported is None:
                        continue
                    if reported.year != 2026 or reported.month != expected_month:
                        raise ValueError(
                            f"Unexpected report date in {workbook_name} row {source_row}: {reported!r}"
                        )
                    if reported.tzinfo is None:
                        reported = reported.replace(tzinfo=cambodia)

                    message_id = _integer(row[index["message id"]])
                    if message_id is None:
                        message_id = _historical_message_id(workbook_name, source_row)
                    group_id = _synthetic_group_id(dealer)
                    banner_text = str(row[index["banner"]] or "").strip()
                    latitude = _coordinate(row[index["latitude"]], latitude=True)
                    longitude = _coordinate(row[index["longitude"]], latitude=False)
                    form = {
                        "group_id": group_id, "message_id": message_id,
                        "submitted_at": reported.isoformat(), "sender_id": None,
                        "sender_name": (
                            str(row[index["sender"]] or "").strip()
                            or "Historical Sender Unavailable"
                        ),
                        "sender_username": "", "region": region, "dealer": dealer,
                        "form_dealer": dealer,
                        "outlet_name": str(row[index["outlet name"]] or "").strip(),
                        "phone": str(row[index["phone"]] or "").strip(),
                        "outlet_type": str(row[index["outlet type"]] or "").strip(),
                        "original_banner_text": banner_text,
                        "latitude": latitude, "longitude": longitude,
                        "gps_status": (
                            "GPS_MATCHED_HISTORY"
                            if latitude is not None and longitude is not None
                            else "GPS_MISSING"
                        ),
                        "parse_status": "HISTORICAL_CLEAN",
                        "raw_text": str(row[index["raw"]] or ""),
                        "product_display": "", "remark_issues": "",
                        "source_file": workbook_name, "source_row": source_row,
                    }
                    forms.append(form)
                    for brand in BRAND_COLUMNS:
                        quantity = _integer(row[index[_normalized_header(brand)]], 0) or 0
                        if quantity < 0:
                            raise ValueError(
                                f"Negative {brand} quantity in {workbook_name} row {source_row}"
                            )
                        if quantity:
                            details.append({
                                "group_id": group_id, "message_id": message_id,
                                "banner_name": brand, "quantity": quantity,
                                "original_token": banner_text, "status": "OK",
                                "source_file": workbook_name, "source_row": source_row,
                            })
            finally:
                book.close()

    if not forms:
        raise ValueError(f"No January-July Banner history rows found in {path}")
    return forms, details


def read_clean_banner_history(path: Path) -> tuple[list[dict], list[dict]]:
    """Read the supplied cleaned August workbook without re-parsing Banner text.

    Visible brand quantities are authoritative. The hidden support sheet is
    used only to retain its audited Telegram message ID for every visible row.
    """
    if not path.exists():
        raise FileNotFoundError(f"Clean Banner history workbook not found: {path.resolve()}")
    values_book = load_workbook(path, read_only=True, data_only=True)
    formulas_book = load_workbook(path, read_only=True, data_only=False)
    try:
        values = values_book["Deployed_Telegram"]
        formulas = formulas_book["Deployed_Telegram"]
        support = values_book["_Banner_Formula_Data"]
        headers = [str(cell.value or "").strip() for cell in values[2]]
        index = {name: position for position, name in enumerate(headers)}
        required = {
            "Region", "Dealer", "Outlet Name", "Outlet Type", "Phone", "Banner",
            "Latitude", "Longitude", "Message date", "Sender", "Raw", "Telegram ID",
            *BRAND_COLUMNS,
        }
        missing = sorted(required - index.keys())
        if missing:
            raise ValueError(f"Clean Banner workbook is missing columns: {', '.join(missing)}")

        support_rows = {
            row_number: tuple(cell.value for cell in row)
            for row_number, row in enumerate(support.iter_rows(min_row=2), start=2)
        }
        forms: list[dict] = []
        details: list[dict] = []
        value_rows = values.iter_rows(min_row=3, values_only=True)
        formula_rows = formulas.iter_rows(min_row=3, values_only=True)
        cambodia = ZoneInfo("Asia/Phnom_Penh")
        for source_row, (row, formula_row) in enumerate(zip(value_rows, formula_rows), start=3):
            dealer = str(row[index["Dealer"]] or "").strip().upper()
            region = str(row[index["Region"]] or "").strip().upper()
            if not dealer or not region:
                continue
            reported = row[index["Message date"]]
            if isinstance(reported, date) and not isinstance(reported, datetime):
                reported = datetime.combine(reported, time.min)
            if not isinstance(reported, datetime) or reported.year != 2026 or reported.month != 8:
                raise ValueError(f"Invalid August report date at Deployed_Telegram row {source_row}: {reported!r}")
            if reported.tzinfo is None:
                reported = reported.replace(tzinfo=cambodia)

            # A few audited rows intentionally hard-code one corrected brand
            # quantity. Find the support reference in any remaining brand cell.
            formula_text = " ".join(
                str(formula_row[index[brand]] or "") for brand in BRAND_COLUMNS
            )
            match = SUPPORT_REFERENCE.search(formula_text)
            support_row_number = int(match.group(1)) if match else source_row - 1
            support_row = support_rows.get(support_row_number, ())
            support_dealer = str(support_row[1] or "").strip().upper() if len(support_row) > 2 else ""
            message_id = _integer(support_row[2] if len(support_row) > 2 else None)
            if support_dealer and support_dealer != dealer:
                raise ValueError(
                    f"Support/deployed dealer mismatch at row {source_row}: {support_dealer} != {dealer}"
                )
            if message_id is None:
                message_id = 900_000_000_000 + source_row

            group_id = _synthetic_group_id(dealer)
            sender_id = _integer(row[index["Telegram ID"]])
            latitude = row[index["Latitude"]]
            longitude = row[index["Longitude"]]
            banner_text = str(row[index["Banner"]] or "").strip()
            form = {
                "group_id": group_id, "message_id": message_id,
                "submitted_at": reported.isoformat(), "sender_id": sender_id,
                "sender_name": str(row[index["Sender"]] or "").strip(), "sender_username": "",
                "region": region, "dealer": dealer, "form_dealer": dealer,
                "outlet_name": str(row[index["Outlet Name"]] or "").strip(),
                "phone": str(row[index["Phone"]] or "").strip(),
                "outlet_type": str(row[index["Outlet Type"]] or "").strip(),
                "original_banner_text": banner_text, "latitude": latitude, "longitude": longitude,
                "gps_status": "GPS_MATCHED_HISTORY" if latitude is not None and longitude is not None else "GPS_MISSING",
                "parse_status": "HISTORICAL_CLEAN", "raw_text": str(row[index["Raw"]] or ""),
                "product_display": "", "remark_issues": "",
                "source_file": path.name, "source_row": source_row,
            }
            forms.append(form)
            for brand in BRAND_COLUMNS:
                quantity = _integer(row[index[brand]], 0) or 0
                if quantity < 0:
                    raise ValueError(f"Negative {brand} quantity at row {source_row}")
                if quantity:
                    details.append({
                        "group_id": group_id, "message_id": message_id,
                        "banner_name": brand, "quantity": quantity,
                        "original_token": banner_text, "status": "OK",
                        "source_file": path.name, "source_row": source_row,
                    })
        if not forms:
            raise ValueError(f"No August Banner history rows found in {path}")
        return forms, details
    finally:
        values_book.close()
        formulas_book.close()
