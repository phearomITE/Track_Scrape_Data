"""Export Car Compliance Group R1–R8 and KA messages to the supplied workbook.

Run: python car_compliance_scraper.py --from-date 2026-09-01 --to-date 2026-09-25
Uses the existing TELEGRAM_API_ID/HASH/PHONE and TELEGRAM_SESSION settings.
"""
from __future__ import annotations

import argparse
import asyncio
import re
from datetime import date, datetime, time, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

from openpyxl import load_workbook
from openpyxl.styles import Alignment

from banner_tracker.settings import Settings

ROOT = Path(__file__).resolve().parent
GROUPS = {f"Car Compliance Group R{i}": f"R{i}" for i in range(1, 9)}
GROUPS["Car Compliance Group KA"] = "KA"
PLATE = re.compile(r"\b\d[A-Z]{1,3}\s*[-–]?\s*\d{4}\b", re.I)
LABELS = {
    "dealer": r"dealer|ដេប៉ូ", "id": r"(?:employee\s*)?id|អត្តលេខ",
    "name": r"name|ឈ្មោះ", "plate": r"plate(?:\s*number)?|ស្លាកលេខ",
    "km": r"(?:current\s*)?km|គីឡូម៉ែត្រ", 
    "change": r"km\s*change(?:\s*oil)?|km\s*(?:ប្តូរ|ប្ដូរ)|change\s*oil|ប្ដូរប្រេង|ប្តូរប្រេង",
    "next": r"km\s*next(?:\s*oil)?|next\s*(?:oil|change|km)|លើកក្រោយ",
}
NUMBER = re.compile(r"\d[\d,.]*")


def parse_message(text: str) -> dict:
    """Only accept messages containing a plate and at least one mileage field."""
    fields: dict[str, str] = {}
    for line in text.splitlines():
        line = line.strip().lstrip("-• ")
        for key, pattern in LABELS.items():
            match = re.match(rf"^(?:{pattern})\s*[:：=\-]\s*(.+)$", line, re.I)
            if match:
                fields[key] = match.group(1).strip()
                break
    plate = PLATE.search(fields.get("plate", "") or text)
    if not plate:
        return {}
    fields["plate"] = plate.group().upper().replace(" ", "").replace("–", "-")
    for key in ("km", "change", "next"):
        m = NUMBER.search(fields.get(key, ""))
        fields[key] = int(m.group().replace(",", "").split(".")[0]) if m else None
    if all(fields[k] is None for k in ("km", "change", "next")):
        return {}
    return fields


def export(rows: list[dict], template: Path, output: Path) -> None:
    wb = load_workbook(template)
    master = wb["Master_Data"]
    oil = wb["Change Oil"]
    # Keep template headers, formats and KB Vehicle Master intact.
    for ws in (master, oil):
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
    for n, row in enumerate(rows, 1):
        p = row["fields"]
        master.append([row["region"], p.get("dealer", ""), row["date"],
                       p.get("id", ""), p.get("name", ""), p["plate"],
                       p["km"], p["change"], p["next"]])
        r = n + 1
        oil.append([n, row["date"], p.get("dealer", ""), p["plate"],
                    p.get("id", ""), p.get("name", ""), p["km"],
                    f'=IF(OR(I{r}="",J{r}=""),"",J{r}-I{r})',
                    p["change"], p["next"],
                    f'=IF(OR(G{r}="",J{r}=""),"",J{r}-G{r})'])
        master.cell(r, 3).number_format = oil.cell(r, 2).number_format = "yyyy-mm-dd"
        for ws in (master, oil):
            for cell in ws[r]:
                cell.alignment = Alignment(vertical="center")
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


async def scrape(start: date, end: date, *, allow_partial_export: bool = True) -> list[dict]:
    from telethon import TelegramClient
    settings = Settings.load()
    client = TelegramClient(str(settings.session_path), settings.api_id, settings.api_hash)
    await client.start(phone=settings.phone or None)
    tz = ZoneInfo(settings.timezone)
    result = []
    found = set()
    try:
        async for dialog in client.iter_dialogs():
            title = dialog.name.strip()
            if title not in GROUPS:
                continue
            found.add(title)
            lower = datetime.combine(start, time.min, tzinfo=tz)
            upper = datetime.combine(end + timedelta(days=1), time.min, tzinfo=tz)
            async for msg in client.iter_messages(dialog.entity, offset_date=upper):
                local = msg.date.astimezone(tz)
                if local < lower:
                    break
                fields = parse_message(msg.raw_text or "")
                if fields:
                    result.append({"region": GROUPS[title], "date": local.date(),
                                   "fields": fields, "chat": dialog.id, "message": msg.id})
    finally:
        await client.disconnect()
    if missing := set(GROUPS) - found:
        message = "Groups unavailable (check account membership and exact titles): " + ", ".join(sorted(missing))
        if not allow_partial_export:
            raise RuntimeError(message)
        print("WARNING:", message)
    result.sort(key=lambda x: (x["date"], x["chat"], x["message"]))
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--from-date", type=date.fromisoformat, required=True)
    parser.add_argument("--to-date", type=date.fromisoformat, required=True)
    parser.add_argument("--template", type=Path, default=ROOT / "templates" / "Template_Car Compliance.xlsx")
    parser.add_argument("--output", type=Path, default=ROOT / "exports" / "Car_Compliance.xlsx")
    args = parser.parse_args()
    if args.from_date > args.to_date:
        parser.error("--from-date must be on or before --to-date")
    if not args.template.is_file():
        parser.error(f"Template missing: {args.template}")
    rows = asyncio.run(scrape(args.from_date, args.to_date))
    export(rows, args.template, args.output)
    print(f"Exported {len(rows)} car compliance messages to {args.output}")


if __name__ == "__main__":
    main()
