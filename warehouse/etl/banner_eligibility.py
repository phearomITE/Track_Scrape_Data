from __future__ import annotations

import re
import unicodedata


def has_meaningful_banner_text(value: str | None) -> bool:
    """Warehouse copy of the Excel export's Banner Type eligibility rule.

    Parsed detail rows are retained in Silver for audit, but Gold must only
    count a report when its Banner Type contains a meaningful reported value.
    In particular, bare category labels such as ``Water`` and ``Soft Drink``
    do not state a quantity and are not installations.
    """
    normalized = unicodedata.normalize("NFKC", value or "")
    normalized = normalized.replace("\u00a0", " ").replace("\u200b", "").strip()
    empty_markers = {
        "", "0", "00", "0.0", "0.00", "n/a", "na", "none", "nil", "null",
        "new banner", "no banner", "not have", "no have", "rt", "ds", "d.s",
        "posm", "program", "programme", "banner type", "banner",
    }
    if normalized.casefold() in empty_markers:
        return False

    non_banner_value = re.sub(r"[\s._-]+", "", normalized.casefold())
    if (
        re.fullmatch(r"(?:tshirt|poster)\d*", non_banner_value)
        or re.fullmatch(r"(?:អាវយឺត|មួកប៉ារ៉េ)\d*", non_banner_value)
        or re.fullmatch(r"dealer:?\s*[a-z]{2,5}\d+", normalized.casefold())
    ):
        return False

    components = [part.strip() for part in re.split(r"[/|;,]+", normalized) if part.strip()]
    category_pattern = re.compile(r"(?i)^\s*(?:beer|soft\s*drink|water)\s*(?::|=|-)?\s*(.*)$")
    if components and all(category_pattern.match(part) for part in components):
        component_values = [category_pattern.match(part).group(1).strip() for part in components]

        def component_has_value(component: str) -> bool:
            cleaned = component.strip().casefold()
            if cleaned in empty_markers:
                return False
            remaining = "".join(character for character in cleaned if character.isalnum())
            return bool(remaining) and (not remaining.isdigit() or int(remaining) != 0)

        return any(component_has_value(component) for component in component_values)

    return bool("".join(character for character in normalized if character.isalnum()))
