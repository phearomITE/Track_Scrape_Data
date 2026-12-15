import re
import unicodedata

OUTLET_TYPES = {"WS":"WS", "W/S":"WS", "W.S":"WS", "WHOLESALE":"WS", "RT":"RT", "R/T":"RT", "R.T":"RT", "RETAIL":"RT", "DS":"DS", "D/S":"DS", "DRINK SHOP":"DS", "ON":"ON", "O/N":"ON"}

def clean_text(value):
    if value is None: return None
    text = unicodedata.normalize("NFKC", str(value)).strip()
    return re.sub(r"\s+", " ", text) or None

def normalize_code(value):
    text = clean_text(value)
    return text.upper().replace(" ", "") if text else None

def normalize_outlet_type(value):
    text = clean_text(value)
    if not text: return "UNKNOWN"
    return OUTLET_TYPES.get(text.upper(), text.upper())

def valid_coordinate(lat, lon):
    try: return -90 <= float(lat) <= 90 and -180 <= float(lon) <= 180
    except (TypeError, ValueError): return False

