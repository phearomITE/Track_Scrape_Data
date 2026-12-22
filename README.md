# Banner/Outlet Tracking + Central Product Display

## Daily single-day run with cumulative monthly exports

`DATE_MODE = 'single_day'` limits only the live Telegram scrape. Every stable
monthly Excel export is rebuilt from all saved rows from the first day of
`REPORT_MONTH` through `SELECTED_DAY`. For example, selecting `2026-09-17`
scrapes only 17-Sep but produces September workbooks containing 1--17 Sep.

When `AUTO_RECOVER_MISSING_MONTH_DAYS = True`, the notebook first checks that
the local SQLite database really contains complete Banner coverage for the
monthly export window. Missing historical days are backfilled automatically
once. After they are recovered, later `single_day` runs refresh only the
selected day and reuse all earlier stored days.

This behavior is enforced in Banner, Outlet Visit, Product Display, Report GP,
Combined Tracking Summary, and the five-file export bundle. For the next day,
change only `SELECTED_DAY`; keep all three recovery/export flags set to `True`.

The same rule applies to `range`: the selected range controls scraping, while
the export remains cumulative from month day 1 through `DATE_TO`. Existing
stored days are reused and are not scraped again unless selected.

## Local Docker warehouse edition

The supported warehouse runtime is local Docker only: PostgreSQL plus the ETL
container, Bronze/Silver/Gold schemas, data-quality checks and reconciliation.
Power BI, API, frontend, monitoring and cloud services are not required. Start
with [`docs/POSTGRESQL_DOCKER_GUIDE.md`](docs/POSTGRESQL_DOCKER_GUIDE.md).

See [the production runbook](docs/PRODUCTION_RUNBOOK.md) for warehouse operations.

Production Telegram scraper with separated source rules and automatic monthly filenames:

- `All Banner Tracking in <Mon>'<YY>.xlsx`: original 65 Execution groups only.
- `Outlet Visit in <Mon>'<YY>.xlsx`: original 65 Execution groups only.
- `Product Display in <Mon>'<YY>.xlsx`: all 65 dealer Execution groups; includes entered * Product Display values and clickable Image links.
- `Report GP in <Mon>'<YY>.xlsx`: role, pin-location, outlet-type, and SKU execution
  summary from the original 65 Execution groups.
- `Combined Tracking Summary in <Mon>'<YY>.xlsx`: workbook-based combined totals.
- `Market Activities in <Mon>'<YY>.xlsx`: exact group
  `Nationwide_P&SE Team Activities, Market`, with N., Sender_Name, Timestamp,
  Text, Dealer, Outlet Name, Latitude, Longitude, and Product Display.

Dealer and Region for Product Display are read from each report body. Forwarded
reports prefer the original Telegram author when Telegram exposes that identity.

`Market_Activities_Jupyter.ipynb` accepts `Product Display` or
`Products display`, mixed capitalization, blank values, missing colons, and
the field spelling `Outlet na`. GPS matching prioritizes direct replies, then
same-sender/time matches, then one unambiguous pin in a forwarded form bundle.

## Automatic monthly run

Every notebook has the same normal monthly setting:

```python
REPORT_MONTH = '2026-09'
DATE_MODE = 'month_to_date'
FORCE_LIVE_SCRAPE = False
```

For a normal September run, change only `REPORT_MONTH` to `2026-09` and run the
cells from top to bottom. On 1-Sep the range is 1-Sep only; on 17-Sep it is
1-Sep through 17-Sep. After September ends, selecting `2026-09` uses the full
1-Sep through 30-Sep month. Future months are rejected so an unreported day is
never marked complete. Filenames, workbook titles, and `Summary By Date` day
groups update automatically (30 days in September, 31 in October, and 28/29 in
February).

## Region and Dealer data-quality repair

Dealer is now the authoritative key for Region. During startup and export the
project automatically maps every approved dealer to R1--R8, replaces historical
Region lookup formulas/zero values with static Region values, removes blank or
non-65-dealer rows from the `Deployed_Telegram` filter range, and repairs the
existing SQLite data in place. Telegram checkpoints are preserved, so this fix
does not require a history re-scrape.

- Python 3.11 virtual environment
- Telethon Telegram history scraping
- 65 expected Execution groups
- Product Display shares the 65 dealer Execution sources
- Banner Type normalization and review handling
- GPS matching
- Outlet Visit tracking
- Optional forced re-scrape for a selected reporting month
- Approved month-specific Banner templates preserved. September uses
  `templates\All Banner Tracking in Sep'26.xlsx`, including its new TG values.
- Deterministic Windows launchers
- Telegram connection timeout/retry diagnostics



## Manual Base -> Continue Scrape

For an existing base covering 01/08/2026 through 18/08/2026, the project first
uses `manual_base\base.xlsx` when supplied. If `manual_base` is empty, it
automatically uses the included `templates\All Banner Tracking in Aug'26.xlsx`.
Then run:

```powershell
.\run_discover.bat
.\run_manual_base.bat
.\run_base_status.bat
.\run_scrape_continue.bat
```

The supplied workbook is the authoritative base through **18-Aug-2026**. Its
message IDs may come from forwarded posts, so the first continuation uses a
fixed date boundary of `2026-08-18 23:59:59 Asia/Phnom_Penh` for all 65 groups.
After that first scan, every group stores its own real Telegram Message ID.
Later runs request only messages newer than that saved per-group ID.
# Historical Aug 2026 manual-base continuation workflow

This build uses the uploaded `All Banner Tracking in Aug'26.xlsx` workbook as
both the historical base and the export template. The included base covers the
user-provided history through 18 August 2026.

Recommended Windows order:

1. `run_discover.bat` — connects with the existing `data/banner_tracker`
   session and validates all 65 Execution Excellent groups.
2. `run_manual_base.bat` — imports `manual_base/base.xlsx`. If that file is not
   present, the command uses the only `.xlsx` file in that folder, then falls
   back to the included Aug'26 workbook under `templates`.
   This command does not connect to Telegram and does not require a new login.
3. `run_base_status.bat` — initially shows 65 date checkpoints at the end of
   18-Aug; after continuation it shows real per-group Message-ID checkpoints.
4. `run_scrape_continue.bat` — continues Banner/Outlet Visit from the 65 group
   checkpoints. Product Display uses separate per-day coverage for those same
   65 groups. It writes all five exports.

The same workflow is available in `Banner_Tracking_Jupyter.ipynb`. Run its
cells from top to bottom.

Important behavior:

- Database identity is `(Telegram Group ID, Telegram Message ID)`.
- Excel row numbers are never used as Telegram IDs.
- Historical rows without a Message ID receive a stable negative internal key
  and a date-only continuation checkpoint.
- Historical workbook Message IDs are preserved as data but never trusted as
  continuation IDs for the 65 original groups.
- Telegram media is not downloaded.
- Re-running base import, continuation, or export does not duplicate stored
  Telegram messages.
- Do not run `run_manual_base.bat` again after the first successful install;
  that command intentionally resets tracking data to the authoritative base.
- Each daily run maintains exactly five stable Excel files and never creates
  timestamped duplicates: Banner, Outlet Visit, Product Display, Combined Summary,
  and Report GP.
- Before export, the project automatically recovers Banner Type and Outlet Visit
  values from the original 65-group saved sources where appropriate.
- Product Display exports use active dealer Execution groups. The central
  `Display Product` group is excluded.
- Product Display remains a field-presence metric: recognizable field lines
  count once, including Yes, No and blank values. Detail writes numeric 1.
- This upgrade resets Product Display coverage once to collect dealer-group
  reports and photo links. Banner and Outlet Visit coverage is preserved.
- Detail columns G and H are * Product Display and Image. Column G contains
  the entered Yes/No value (blank when no recognized value was entered).
  Image opens a verified photo or album in its original Telegram group. Photos
  are matched by report caption, album ID or explicit reply chain; otherwise
  Image is blank. You must be a member of the group to open private links.
- TOTAL R1–R8 rows are removed from Detail, Summary and Performance.
  GRAND TOTAL remains and sums data rows directly.
- Product Display `Performance` removes Username. `Telegram Name` remains the
  live Telegram profile, while `Name` comes from `R1-R8-Master List.xlsx` by
  Telegram ID (for example `Cheat Un` → `UN Cheat`). `ID` is always nonblank.
- District and Commune are resolved offline from `reference/Map_KML.kml`, which
  contains 1,652 commune polygons and all 65 dealer assignments. Multiple pins
  by the same person inside the same official district/commune count once. The
  source pins and resolved names remain auditable in the detail sheets.
- Telegram continuation/rebuild uses **Banner 19-Aug-2026 to now**, while the
  completed Banner workbook preserves its historical 01--18 Aug base. Outlet
  Visit starts 18-Aug and Product Display starts 01-Aug.
- Outlet Visit export does not include the former `Raw Data` sheet. Its
  `Summary By Date` sheet groups each calendar day of the selected month above
  eight execution columns: Emergency Outlet, Attacking Stock Outlet, Tour
  Program Outlet, Key Wholesale, Water, C-Cola, Ize PET 300mL, and Ize PET
  1500mL. `WEEKLY PROGRESS` is visible above the week headers and links to the
  Grand Total for each separate day; it is not cumulative. Rows remain grouped
  by Region, Dealer, and Telegram Name.
- `Daily Summary` and `Summary By Date` keep `Total Outlet` and no longer include
  the old metric-sum `Total` column. The dealer `Summary` sheet also ends with
  `Total Outlet`, which counts only completed form-plus-pin-map pairs for each
  dealer. A report without both Lat and Lon remains auditable but contributes 0
  to Total Outlet. The eight activity metrics remain independent. Summary formulas
  use only the populated data range, reducing Excel recalculation time.
- `Outlet_Visit` now includes `District` and `Commune` names beside Lat/Lon.
  `Daily Summary` and `Summary By Date` keep the Telegram profile in `Telegram Name`,
  map staff `Name` from the master list by nonblank Telegram `ID`, and count
  unique official District and Commune areas per user. Outlet Type variants such
  as W/S, W.S, R/T, R.T, D/S, and O/N are normalized automatically.
- Emergency Outlet parsing also accepts the common truncated label
  `Emergency Outle`, with or without `:`, `=`, or spacing before the value.
- Report GP uses the uploaded staff master to count every active SO and SS row by
  Telegram ID and Region. Add/remove staff in the master, or set Status to
  Goodbye/Inactive/Resigned; the next export rebuilds the regional totals.
  All eight metrics—Emergency Outlet, Attacking Stock Outlet, Tour
  Program Outlet, Key Wholesale, Water, C-Cola, Ize PET 300mL, and Ize PET
  1500mL—have separate `WS`, `Retail`, `DS`, and `ON` columns. Run it independently
  with `Report_GP_Jupyter.ipynb`. Remarks remain one report per row on
  `Remark Detail`, and all matched report-reply pin locations remain auditable on
  `Pin Detail`. `Report with Dealer` follows the same GP template and lists all
  65 dealers in R1--R8 order with dealer-level role, location, and SKU totals.
- `Report_GP_Jupyter.ipynb`, `banner_tracker/report_gp_exporter.py`, both Report GP
  templates, and the selected month's `Report GP` export are preserved in every full
  package. Updating another tracker never deletes or replaces the Report GP files.
- Fast mode is exact: completion is stored for every source group and every local
  date, including days with zero messages. A saved row on a date is not treated as
  proof that all groups were scanned. Only genuinely missing contiguous ranges are
  requested from Telegram; later runs skip completed ranges and avoid another long
  full-history scan.
- `export_product_display` now validates the date order and month, checks 65-group
  Product Display coverage, and automatically scrapes only genuinely missing
  days before Excel export. It refuses to create a silent zero workbook if a
  Telegram range remains incomplete. Completed dates export from SQLite without
  reconnecting to Telegram.
- The full five-workbook local export was benchmarked at 84.94 seconds on the
  bundled data through 25-Aug-2026. Completed Telegram ranges are skipped before
  export. Run `scripts/qa_identity_commune_report_gp.py` for the fast post-export
  identity, commune, role-count, and formula check.
- The Combined Summary reads the three finished Excel files (not a separate,
  differently filtered database query). It includes Banner and Product Display
  from 01-Aug, Outlet Visit from 18-Aug, inserts `TOTAL R1` through `TOTAL R8`
  immediately after each date/region block like Daily Summary, and finishes with
  one `GRAND TOTAL` row.
- Five guideline/reference accounts are still scraped, stored, and included in
  the selected month's `All Banner Tracking`: `CH Phy Roun GPS`, `LOEM Sovannvong`, `Dany.P`,
  `Bo Pisey-CE`, and `Pheak HAV ( GPS )`. Their normalized aliases are retained too.
  Combined Summary does not apply a second sender filter: it uses every row already
  present in the three approved source workbooks, so its Banner grand totals reconcile
  exactly to the selected month's `All Banner Tracking`. Outlet Visit and Product Display retain
  their own project-specific source filters.
  When upgrading an existing database, the first continuation run performs one
  duplicate-safe replay from 19-Aug through today to recover reports older code
  may have skipped from these accounts. A durable marker prevents any repeat;
  later runs return to normal per-group Telegram Message-ID checkpoints.
- The Banner output keeps exactly two visible sheets: `Deployed_Telegram` and
  `Banner(R1-R8)`. Required support sheets remain hidden for template formulas.
- Existing 01--18 Aug rows are preserved only for the August workbook. Later
  monthly workbooks remove template history outside the selected month before
  appending that month's meaningful Banner rows to the 34-column
  `Deployed_Telegram` structure without duplication.
- Dealer/day/brand/region/grand totals in `Banner(R1-R8)` are recalculated by
  Python during export, so Excel manual-calculation mode cannot show stale totals.
- A nonblank monthly `TG` formula/value is preserved. September therefore uses
  the target from its `Sep'26` allocation sheet instead of the August target table.
- The invalid `Banner(R1-R8)!B1 = B1` template formula is removed. Day and Month
  helper values in `Deployed_Telegram` are rewritten from the actual Message date,
  preventing stale filters and Excel circular-reference warnings.
- Rerunning the Connect cell reuses the current Jupyter Telegram client. Short
  Telethon session locks are retried; a persistent lock reports that another
  notebook/kernel must be closed without deleting the authorized session.
- Dealer `PPT3` belongs to **R5**. The group validator, approved template,
  historical base, and existing SQLite rows are corrected automatically; no
  history reset or full re-scrape is required.
# Data warehouse edition

For PostgreSQL, ETL, data quality, orchestration, and Power BI setup, start with
`docs/architecture/WAREHOUSE_FLOW.md`. The original scraper and Excel export workflow below is
preserved.

## Report GP Pin Detail columns

Pin Detail columns G, H and I are Key Wholesale, Tour Program Outlet and Image.
The activity columns use the same numeric 0/1 flags as Report GP totals.
Lat and Lon move to J and K; the existing Open Map link moves to O. Image
opens the verified photo/album in the original Telegram group.
Run Report_GP_Jupyter.ipynb with FORCE_LIVE_SCRAPE=True once to collect photo
metadata for existing reports; old exports alone do not contain photo IDs.
Both source notebooks are configured for 1–30 September 2026.

## Excel removed Image hyperlinks

Image and Map links now use native HYPERLINK formulas, avoiding worksheet
hyperlink records Excel may remove on repair. Restart the notebook kernel and
rerun the export cell after installing this update.

## Daily seven-report automation

Run `powershell.exe -NoProfile -ExecutionPolicy Bypass -File scripts/install_scrape_schedule.ps1` to install the Windows task for 07:40 Cambodia time. Python 3.11 with requirements.txt installed, the local .env, and an authorized Telegram session are required. Run `py -3.11 main.py discover` interactively on a new computer before scheduling.

The task runs while the Windows user is signed in, including when the screen is locked. Keep this computer powered on and connected to the internet. It requests wake from sleep where Windows and the hardware support it. A missed start runs when available.

Each run reports through the previous Cambodia day. For example, the 15 December 2026 run at 07:40 reports through 14 December 2026. Banner refreshes its recent lookback window ending on the report date. Calendar, Parasol (dealer Execution groups), and Wall Banner rescan from the start of that reporting month through the report date. All four export monthly totals through the report date. Excel files are saved in `exports` and execution logs in `logs/scrape_*.log`.

Cooler Box 22L refreshes its monthly workbook through the same cutoff. Critical Location and Engagement Project use the live tracking code from their notebooks and write a separate workbook for each Cambodia reporting day. Each scheduled run refreshes the two most recent closed days. The runner also records progress in `data/daily_location_progress.json` and retries gaps in those two daily report streams on the next run. A Cooler Box topic that fails after retries stops that export and appears in the run log.

Use `py -3.11 scripts/daily_scrape.py --dry-run` to preview commands or `--check-session` to verify Telegram authentication. Run `powershell.exe -NoProfile -ExecutionPolicy Bypass -File scripts/daily_scrape.ps1` for a manual run. A report failure is recorded and the remaining reports are attempted.

