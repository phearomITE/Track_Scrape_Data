# PARASOL SCRAPING & TRACKING RULES (Banner_Tracking_Data_Warehouse)

## 1. Telegram Source & Date Filter
- **Primary Source (Recommended — Already Filtered 24/7)**:
  - Group: `Group_SO_Controll` (`chat_id = -1003887339884`) → Topic: **`Parasol`**
- **Fallback / Raw Source (65 Dealer Groups R1–R8)**:
  - Apply full 3-component pairing + qualification rules below before accepting a record.
- **Timezone**: `Asia/Phnom_Penh` (`UTC+7`). Filter by `Message date` within the target date range.

---

## 2. Valid Parasol Record Qualification Rules
A Telegram submission is counted as a **valid Parasol record** ONLY when ALL 3 components exist from the same sender in the same group/topic:
1. **Valid Outlet Form** (message text or photo caption):
   - Must contain `Outlet Name:` AND `Dealer:` (accept separators `:`, `៖`, `：`, `=`, `-`; ignore `*` bold markdown & zero-width spaces `\u200b`), **OR**
   - At least **3 GP fields** (`Emergency Outlet`, `Attacking Stock`, `Tour Program`, `Key Wholesale`, `Water`, `C-Cola`, `Ize PET 300`, `Ize PET 1500/1.5`) and NOT a `Morning Talk` message.
2. **At least 1 Photo** (single photo, image document, or Telegram album `media_group_id`).
3. **Valid Cambodia GPS Pin** (Telegram location pin OR `lat, lon` in text, inside Cambodia bounds: `lat 9.5–15.0`, `lon 102.0–108.0`).
4. **Parasol Qualification Condition** (EITHER A or B):
   - **Condition A (POSM)**: `POSM:` field is non-empty (e.g., `Parasol`, `1`, `Water Parasol`, `Wurkz Parasol`, `CB Beer Parasol`, `Exprez Parasol`, `IZE Parasol`, `Dazz Parasol`, `Vikingz Parasol`, `CB Lite Parasol`).
   - **Condition B (4-SKU Execution)**: All 4 fields are non-empty:
     - `Water`
     - `C-Cola` (or `C Cola` / `CCola`)
     - `CB ED` (or `ED` / `CB-ED`)
     - `Exprez` (or `Express`)

---

## 3. Message Pairing & Deduplication Rules
- **Album Grouping**: Collapse all photos sharing the same `media_group_id` into **1 logical outlet visit** (do NOT double-count multi-photo albums).
- **Pin Pairing (1-to-1, Never Reused)**:
  - Priority 1: Direct reply between form/photo and GPS pin.
  - Priority 2: Nearest same-sender GPS pin within **±5 minutes**.
- **Unique Deduplication Key**:
  - `Key = f"{Dealer}|{Message ID}"` (or `f"{chat_id}:{album_id_or_mid}"`).
  - Never insert duplicate rows for the same `Key`.

---

## 4. Field Extraction Rules (Raw Data Sheet)
Extract into these exact columns:
`No | Region | Dealer | Outlet Name | Outlet Type | Phone | POSM | PROGRAM | Latitude | Longitude | Image | Province | District | Has | Message date | Message ID | Sender | Raw | Day | Month | Total Parasol`

- **Region & Dealer**: Normalize `Dealer` uppercase (e.g., `CA1`, `SRP1`, `KPT2`); map `Region` (`R1`–`R8`) from the 65-dealer master list.
- **Outlet Name**: Value after `Outlet Name:` (clean whitespace/emojis).
- **Outlet Type** (normalize into 3 buckets for District sheet):
  - `DS` → matches `DS`, `Dealer Shop`, `Direct Shop`
  - `WS` → matches `WS`, `Wholesale`, `Key Wholesale`
  - `Other Outlet` → `Retail`, `HORECA`, `Eatery`, `Grocery`, or blank/other
- **Phone**: First valid Cambodia phone number (`0\d{8,9}` or `+855\d{8,9}`).
- **POSM**: Raw value after `POSM:` (if blank and matched via 4-SKU rule, label `Parasol (4-SKU)`).
- **PROGRAM**: Value after `Program:` / `Tour Program:` / `Emergency Outlet:` / `Attacking Stock:`.
- **Latitude / Longitude**: Decimal degrees from paired GPS pin.
- **Province / District**: Reverse-geocode `(Latitude, Longitude)` using Cambodia polygon boundaries (`Location_All.xlsx` / GeoJSON) matched to the 210 District master rows.
- **Image**: Downloaded image filename / URL / Telegram message link (`https://t.me/c/{chat_short}/{mid}`).
- **Has**: `Yes` if photo + GPS + form all present, else `Partial`.
- **Day / Month**: Integer day (`1`–`31`) and month name (`Nov`, `Dec`, etc.) in `Asia/Phnom_Penh`.
- **Total Parasol** (Quantity):
  - Parse integer quantity from `POSM:` if a number is present (e.g., `Parasol 2` or `2 pcs` → `2`, cap sanity check `1–20`).
  - Default = **`1`** per qualifying outlet visit if no explicit number is written.

---

## 5. Brand / SKU Matrix Rules (`Key | Dealer | Message ID | CBC ... IZE`)
Parse brand quantities from `POSM` / form text into the 15 brand columns:
`CBC | CB 4.4 | CB Black | CB Lite | C-Cola | C-ED | C-Sport | CB Wedding | Dazz | DAZZ ZERO | Exprez | Wurkz Ice | Wurkz | Water | IZE`
- Match brand keywords (case-insensitive) and extract count (default `1` if brand mentioned without number, `0` if not mentioned).

---

## 6. Aggregation Rules (Summary & District Sheets)
1. **By Day (`1`–`31`)**:
   - `SUM(Total Parasol)` for that `Dealer` (or `Dealer + Province + District`) where `Day == d`.
2. **By Week (`W1`–`W5`)**:
   - `W1`: Days `1–7` · `W2`: Days `8–14` · `W3`: Days `15–21` · `W4`: Days `22–28` · `W5`: Days `29–31`.
3. **Actual Usage MTD**:
   - `SUM(Day 1..31)` (equals `SUM(W1..W5)`).
4. **District Sheet (`# Outlets | DS | WS | Other Outlet`)**:
   - `# Outlets`: Count of unique valid Parasol visits in that `(Dealer, Province, District)`.
   - `DS` / `WS` / `Other Outlet`: Count of visits by normalized `Outlet Type` (`DS + WS + Other Outlet == # Outlets`).
5. **Totals**:
   - `TOTAL R1` .. `TOTAL R8` = `SUM` of dealers in each region.
   - `GRAND TOTAL` = `SUM(TOTAL R1 .. TOTAL R8)`.
