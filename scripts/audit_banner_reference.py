from __future__ import annotations

import argparse
import json
from pathlib import Path

from banner_tracker.parser import BANNER_LABEL_RE, extract_banner_text, has_banner_label


def plain_text(value: object) -> str:
    if isinstance(value, str):
        return value
    if isinstance(value, list):
        return "".join(
            item if isinstance(item, str) else str(item.get("text", ""))
            for item in value
            if isinstance(item, (str, dict))
        )
    return ""


def audit(path: Path) -> dict[str, int | float | str]:
    payload = json.loads(path.read_text(encoding="utf-8"))
    reference_forms = detected = nonempty = 0
    missed_ids: list[int] = []
    for message in payload.get("messages", []):
        text = plain_text(message.get("text"))
        # The exact matcher defines labels already observed in historical data.
        if not BANNER_LABEL_RE.search(text):
            continue
        reference_forms += 1
        if has_banner_label(text):
            detected += 1
            nonempty += bool(extract_banner_text(text))
        else:
            missed_ids.append(int(message.get("id") or 0))
    return {
        "source_group": str(payload.get("name") or path.stem),
        "json_messages": len(payload.get("messages", [])),
        "reference_banner_forms": reference_forms,
        "detected_banner_forms": detected,
        "nonempty_banner_values": nonempty,
        "missed_banner_forms": len(missed_ids),
        "coverage_percent": round(100 * detected / max(reference_forms, 1), 2),
    }


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Audit Banner-field coverage against Telegram JSON.")
    parser.add_argument("json_file", type=Path)
    args = parser.parse_args()
    print(json.dumps(audit(args.json_file), ensure_ascii=False, indent=2))
