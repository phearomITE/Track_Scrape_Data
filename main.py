from __future__ import annotations

import argparse
import asyncio
import json
import os
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo

from banner_tracker.database import Database
from banner_tracker.exporter import export_excel
from banner_tracker.product_display_exporter import export_product_display
from banner_tracker.outlet_visit_exporter import export_outlet_visit
from banner_tracker.combined_summary_exporter import export_combined_summary
from banner_tracker.report_gp_exporter import export_report_gp
from banner_tracker.parser import BannerNormalizer
from banner_tracker.base_importer import import_excel_base
from banner_tracker.settings import Settings
from banner_tracker.report_bundle import (
    BANNER_TRACKING_START_DATE,
    COMBINED_BANNER_START_DATE,
    OUTLET_VISIT_START_DATE,
    PRODUCT_DISPLAY_START_DATE,
    export_five_reports,
)
from banner_tracker.reporting_period import month_start, monthly_filename


def _validated_product_display_range(date_from: str, date_to: str) -> tuple[str, str]:
    """Validate one monthly Product Display export range before touching data."""
    try:
        start = date.fromisoformat(str(date_from))
        end = date.fromisoformat(str(date_to))
    except ValueError as exc:
        raise ValueError("Product Display dates must use YYYY-MM-DD.") from exc
    if start > end:
        raise ValueError(
            f"Product Display --from {start} cannot be after --to {end}."
        )
    if (start.year, start.month) != (end.year, end.month):
        raise ValueError("Product Display export dates must stay inside one month.")
    minimum = date.fromisoformat(PRODUCT_DISPLAY_START_DATE)
    if end < minimum:
        raise ValueError(
            f"The earliest Product Display date is {PRODUCT_DISPLAY_START_DATE}."
        )
    return max(start, minimum).isoformat(), end.isoformat()


async def _scrape_missing_product_display(settings, db, missing_ranges) -> None:
    """Fetch only missing dealer Execution days before a CLI export."""
    from banner_tracker.telegram_service import TelegramBannerTracker, local_day_range

    tracker = TelegramBannerTracker(settings, db)
    await tracker.start(
        code_callback=lambda: input("Enter Telegram login code: ").strip(),
        password_callback=lambda: input("Enter Telegram 2FA password: ").strip(),
    )
    try:
        if not db.product_display_groups():
            rows = await tracker.discover_product_display_group()
            if not any(row.get("status") == "OK" for row in rows):
                raise RuntimeError(
                    f"Telegram group '{settings.product_display_group_name}' was not found."
                )
        totals = {"ranges": len(missing_ranges), "messages": 0,
                  "product_display_forms": 0, "locations": 0, "errors": 0}
        for range_from, range_to in missing_ranges:
            telegram_from, telegram_to = local_day_range(
                range_from, range_to, settings.timezone
            )
            part = await tracker.backfill_product_display(
                telegram_from, telegram_to, force=True, update_checkpoint=False,
            )
            for key in ("messages", "product_display_forms", "locations", "errors"):
                totals[key] += int(part.get(key, 0))
        print(json.dumps({"missing_product_display_scrape": totals}, indent=2))
        if totals["errors"]:
            raise RuntimeError(
                "Product Display scrape had an error. No incomplete export was created."
            )
    finally:
        await tracker.disconnect()


def parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description=(
            "Banner and Outlet Visit tracking from 65 Execution groups, plus "
            "Product Display tracking from the 65 dealer Execution groups"
        )
    )
    sub = p.add_subparsers(dest="command", required=True)
    for command in ('scrape_outlet_visit', 'audit_outlet_visit'):
        item = sub.add_parser(command, help='Refresh Outlet Visit from Telegram' if command.startswith('scrape') else 'Show saved reports and scan coverage by dealer/day')
        item.add_argument('--from', dest='date_from', required=True)
        item.add_argument('--to', dest='date_to', required=True)
    sub.add_parser("discover", help="Find Execution groups and save their IDs")
    sub.add_parser("refresh_gp_members", help="Refresh members of the 65 Execution groups for GP export")
    backfill = sub.add_parser("backfill", help="Scrape historical messages")
    backfill.add_argument("--from", dest="date_from", required=True, help="YYYY-MM-DD")
    backfill.add_argument("--to", dest="date_to", required=True, help="YYYY-MM-DD inclusive")
    backfill.add_argument("--force", action="store_true",
                          help="Ignore the matching history checkpoint and re-scrape the full range")
    sub.add_parser("live", help="Track new messages continuously")
    rescrape = sub.add_parser(
        "rescrape_aug26",
        help="Force re-scrape Banner data from 19/08/2026 through today",
    )
    rescrape.add_argument("--from", dest="date_from", default=BANNER_TRACKING_START_DATE, help="YYYY-MM-DD")
    rescrape.add_argument("--to", dest="date_to", default=datetime.now().strftime("%Y-%m-%d"),
                          help="YYYY-MM-DD inclusive; defaults to today")
    product_rescrape = sub.add_parser(
        "rescrape_product_display",
        help="Force re-scrape Product Display from the 65 Execution groups",
    )
    product_rescrape.add_argument(
        "--from", dest="date_from", default=PRODUCT_DISPLAY_START_DATE,
        help="YYYY-MM-DD; defaults to 2026-08-01",
    )
    product_rescrape.add_argument(
        "--to", dest="date_to", default=datetime.now().strftime("%Y-%m-%d"),
        help="YYYY-MM-DD inclusive; defaults to today",
    )
    export = sub.add_parser("export", help="Export the approved two-visible-sheet Banner workbook")
    export.add_argument("--from", dest="date_from", required=True, help="YYYY-MM-DD")
    export.add_argument("--to", dest="date_to", required=True, help="YYYY-MM-DD inclusive")
    export.add_argument("--output", help="Optional output .xlsx path")
    product = sub.add_parser(
        "export_product_display",
        help=("Scrape only missing Display Product days, then export Product "
              "Display Detail, Summary and Performance"),
    )
    product.add_argument("--from", dest="date_from", required=True, help="YYYY-MM-DD")
    product.add_argument("--to", dest="date_to", required=True, help="YYYY-MM-DD inclusive")
    product.add_argument("--output", help="Optional output .xlsx path")
    outlet = sub.add_parser("export_outlet_visit", help="Export Outlet Visit, Raw, Clean Detail and Summary")
    outlet.add_argument("--from", dest="date_from", required=True, help="YYYY-MM-DD")
    outlet.add_argument("--to", dest="date_to", required=True, help="YYYY-MM-DD inclusive")
    outlet.add_argument("--output", help="Optional output .xlsx path")
    report_gp = sub.add_parser("export_report_gp", help="Export Report GP from the 65 Execution groups")
    report_gp.add_argument("--from", dest="date_from", required=True, help="YYYY-MM-DD")
    report_gp.add_argument("--to", dest="date_to", required=True, help="YYYY-MM-DD inclusive")
    report_gp.add_argument("--output", help="Output .xlsx name; multi-day ranges append each date")
    report_gp.add_argument("--include-today", action="store_true", help="Compatibility flag; selected-date GP export already includes today")
    report_gp.add_argument("--so-master", help="GP SO roster workbook; defaults to GP_SO_MASTER_PATH or templates/SO_List.xlsx")
    report_gp.add_argument("--allow-partial", action="store_true",
                           help="Legacy partial override; selected-date GP still requires scans for all 65 groups")
    combined = sub.add_parser("export_combined", help="Export the combined daily Telegram-name summary")
    combined.add_argument("--from", dest="date_from", required=True, help="YYYY-MM-DD")
    combined.add_argument("--to", dest="date_to", required=True, help="YYYY-MM-DD inclusive")
    combined.add_argument("--output", help="Optional output .xlsx path")
    rebuild_outlet = sub.add_parser(
        "rebuild_outlet_visit", help="Parse Outlet Visit forms from already-saved Telegram text"
    )
    rebuild_outlet.add_argument("--from", dest="date_from", help="Optional YYYY-MM-DD")
    rebuild_outlet.add_argument("--to", dest="date_to", help="Optional YYYY-MM-DD")
    rebuild = sub.add_parser("rebuild_banner_data", help="Reparse saved Banner Type text and correct totals")
    rebuild.add_argument("--from", dest="date_from", help="Optional YYYY-MM-DD")
    rebuild.add_argument("--to", dest="date_to", help="Optional YYYY-MM-DD")
    sub.add_parser("status", help="Show configured group and data counts")
    base = sub.add_parser(
        "import_base",
        help="Install the authoritative 01-18 Aug workbook and reset tracking data",
    )
    base.add_argument("--file", dest="file", help="Optional Excel path; otherwise auto-detect manual_base/*.xlsx")
    base.add_argument("--from", dest="date_from", default="2026-08-01", help="YYYY-MM-DD")
    base.add_argument("--to", dest="date_to", default="2026-08-18", help="YYYY-MM-DD inclusive")
    sub.add_parser("base_status", help="Show imported base count and per-group continuation checkpoints")
    sub.add_parser("scrape_continue", help="Scrape only messages newer than each imported per-group checkpoint")
    daily_banner = sub.add_parser(
        "scrape_banner_daily",
        help="Non-interactive daily Banner-only scrape for automation",
    )
    daily_banner.add_argument(
        "--report-date", help="Last local date to scrape, YYYY-MM-DD; defaults to today",
    )
    daily_banner.add_argument(
        "--lookback-days", type=int,
        default=int(os.getenv("BANNER_DAILY_LOOKBACK_DAYS", "1")),
        help="Re-read today plus this many previous local days; default 1",
    )
    bundle = sub.add_parser("export_all", help="Export five stable Banner, Outlet Visit, Product Display, Combined and Report GP files")
    bundle.add_argument("--from", dest="date_from", required=True, help="YYYY-MM-DD")
    bundle.add_argument("--to", dest="date_to", required=True, help="YYYY-MM-DD inclusive")
    sub.add_parser("telegram_test", help="Test Telegram network and session only")
    return p


async def telegram_command(args, settings, db) -> None:
    from banner_tracker.telegram_service import TelegramBannerTracker, local_day_range
    tracker = TelegramBannerTracker(settings, db)

    def telegram_code_callback():
        if args.command == "scrape_banner_daily":
            raise RuntimeError(
                "Telegram session is not authorized. Run run_telegram_test.bat "
                "interactively once before enabling daily automation."
            )
        return input("Enter Telegram login code: ").strip()

    def telegram_password_callback():
        if args.command == "scrape_banner_daily":
            raise RuntimeError(
                "Telegram 2FA is required. Run run_telegram_test.bat "
                "interactively once before enabling daily automation."
            )
        return input("Enter Telegram 2FA password: ").strip()

    await tracker.start(
        code_callback=telegram_code_callback,
        password_callback=telegram_password_callback,
    )
    try:
        if args.command == "telegram_test":
            me = await tracker.client.get_me()
            print("\nTELEGRAM TEST: OK")
            if me:
                name = " ".join(x for x in [getattr(me, "first_name", ""), getattr(me, "last_name", "")] if x).strip()
                print(f"Account : {name or 'Unknown'}")
                print(f"Username: @{getattr(me, 'username', '')}" if getattr(me, 'username', None) else "Username: -")
        elif args.command == "discover":
            rows = await tracker.discover_groups()
            ok = [x for x in rows if x["status"] == "OK"]
            review = [x for x in rows if x["status"] != "OK"]
            print(f"Expected Execution groups: {settings.expected_groups}")
            print(f"Found valid Execution groups: {len(ok)}")
            print(f"Name review: {len(review)}")
            for row in rows: print(f"{row['status']:18} {row['name']} | {row['group_id']}")
            if len(ok) != settings.expected_groups:
                print("WARNING: group count is not equal to EXPECTED_GROUPS. Review missing or renamed groups.")
            product_rows = rows
            product_ok = [x for x in product_rows if x["status"] == "OK"]
            print(f"\nProduct Display source: {len(product_ok)} of 65 dealer Execution groups")
            if len(product_ok) != 65:
                print("WARNING: Product Display requires all 65 Execution groups.")
            mapping_rows = await tracker.discover_banner_mapping_group()
            for row in mapping_rows:
                print(f"{row['status']:18} {row['name']} | {row['group_id']}")
        elif args.command == 'refresh_gp_members':
            if len(db.groups()) != settings.expected_groups:
                await tracker.discover_groups()
            if len(db.groups()) != settings.expected_groups:
                raise RuntimeError('Expected 65 active Execution groups. Run discover and review missing groups.')
            print(json.dumps(await tracker.refresh_group_members(), indent=2))
        elif args.command == 'scrape_outlet_visit':
            start, end = local_day_range(args.date_from, args.date_to, settings.timezone)
            if start >= end:
                raise ValueError('--from must not be after --to')
            groups = list(db.groups())
            from banner_tracker.groups import DEALER_TO_REGION
            registered = {r['dealer'] for r in groups}
            missing = sorted(set(DEALER_TO_REGION) - registered)
            if missing:
                raise RuntimeError(f'Missing Execution groups: {missing}. Run python main.py discover first.')
            result = await tracker.backfill(start, end, force=True, track='OUTLET_VISIT', update_checkpoint=False)
            print(json.dumps(result, indent=2))
            if result.get('errors') or result.get('skipped_groups') or result.get('groups') != len(groups):
                raise RuntimeError('Scrape incomplete. Resolve group errors and rerun; no automatic export performed.')
            print('Scan finished. Reports posted after this scan require another refresh.')
        elif args.command == "backfill":
            start, end = local_day_range(args.date_from, args.date_to, settings.timezone)
            execution = await tracker.backfill(start, end, force=args.force)
            if not db.product_display_groups():
                rows = await tracker.discover_product_display_group()
                if not any(row.get("status") == "OK" for row in rows):
                    raise RuntimeError(
                        f"Telegram group '{settings.product_display_group_name}' was not found."
                    )
            product = await tracker.backfill_product_display(start, end, force=args.force)
            print(json.dumps({"execution_65_groups": execution, "display_product_group": product}, indent=2))
        elif args.command == "live":
            await tracker.listen()
        elif args.command == "scrape_continue":
            groups = db.groups()
            if not groups:
                raise RuntimeError("No active groups found. Run discover first.")
            base_status = db.base_status()
            if int(base_status["forms"] or 0) <= 0:
                raise RuntimeError(
                    "Base database is empty. Put your manually prepared Excel base "
                    "in the manual_base folder and run run_manual_base.bat first."
                )
            if int(base_status["groups_with_checkpoints"] or 0) < len(groups):
                raise RuntimeError(
                    f"Base checkpoints are incomplete: {base_status['groups_with_checkpoints']}/{len(groups)} groups. "
                    "Run run_manual_base.bat once to reinstall the authoritative 01-18 Aug base."
                )
            print("\n=== CONTINUE SCRAPE FROM MANUAL BASE ===")
            print(f"Existing Banner forms : {base_status['forms']}")
            print(f"Existing date range   : {base_status['date_from']} -> {base_status['date_to']}")
            print(f"Groups with checkpoints: {base_status['groups_with_checkpoints']}/{len(groups)}")
            print(f"  Message ID checkpoints: {base_status['groups_with_message_id_checkpoints']}")
            print(f"  Date fallback checkpoints: {base_status['groups_with_date_fallback']}")
            print("Telegram Message ID is used per group; Excel row count is NEVER used as a checkpoint.")
            result = await tracker.sync_new_messages()
            print(json.dumps({"execution_65_groups": result}, indent=2))
            if int(result.get("errors", 0)):
                raise RuntimeError(
                    f"Continuation finished with {result['errors']} group error(s). "
                    "Successful groups kept their checkpoints; rerun after fixing the reported errors."
                )
            if int(result.get("messages", 0)) == 0:
                print("No new Execution-group messages were found after the saved checkpoints.")
            if not db.product_display_groups():
                print(
                    f"Product Display group is not saved; discovering exact group "
                    f"'{settings.product_display_group_name}'..."
                )
                product_discovery = await tracker.discover_product_display_group()
                if not any(row.get("status") == "OK" for row in product_discovery):
                    raise RuntimeError(
                        f"Telegram group '{settings.product_display_group_name}' was not found."
                    )
            date_to = datetime.now(ZoneInfo(settings.timezone)).date().isoformat()
            product_start, product_end = local_day_range(
                PRODUCT_DISPLAY_START_DATE, date_to, settings.timezone
            )
            product_result = await tracker.sync_product_display_new_messages(
                product_start, product_end
            )
            print(json.dumps({"display_product_group": product_result}, indent=2))
            if int(product_result.get("errors", 0)):
                raise RuntimeError(
                    "Product Display continuation finished with an error. "
                    "Rerun after fixing the printed Telegram error."
                )
            # Telegram continuation remains checkpoint-based across all saved
            # history, while each Excel bundle contains only the current local
            # reporting month. On 1-Sep this means 1-Sep only; later runs add
            # only the genuinely missing September tail.
            report_from = month_start(date_to[:7]).isoformat()
            exported = export_five_reports(db, settings, report_from, date_to)
            for label, path in exported.items():
                print(f"\n{label.upper()}: {path.resolve()}")
        elif args.command == "scrape_banner_daily":
            if args.lookback_days < 0 or args.lookback_days > 7:
                raise ValueError("--lookback-days must be between 0 and 7")
            if not db.groups():
                raise RuntimeError("No Execution groups configured. Run discover once.")
            local_today = (datetime.strptime(args.report_date, "%Y-%m-%d").date()
                           if args.report_date else datetime.now(ZoneInfo(settings.timezone)).date())
            local_from = (local_today - timedelta(days=args.lookback_days)).isoformat()
            start, end = local_day_range(local_from, local_today.isoformat(), settings.timezone)
            print(f"BANNER DAILY SCRAPE: {local_from} -> {local_today.isoformat()}")
            result = await tracker.backfill(
                start, end, force=True, track="BANNER", update_checkpoint=True
            )
            print(json.dumps({"banner_daily": result}, indent=2))
            if int(result.get("errors", 0)):
                raise RuntimeError(
                    f"Banner daily scrape failed in {result['errors']} group(s). "
                    "Warehouse loading was not started."
                )
            # Reparse the lookback window so parser-rule deployments also
            # correct already-saved/edited messages before warehouse ETL.
            rebuild = db.rebuild_banner_details(
                BannerNormalizer(settings.aliases_path),
                local_from,
                local_today.isoformat(),
            )
            print(json.dumps({"banner_daily_rebuild": rebuild}, indent=2))
        elif args.command == "rescrape_aug26":
            # A fresh project may not have the 65 groups saved yet. Discover
            # automatically so the command is safe after a clean setup.
            if not db.groups():
                print("No active groups found; running discover automatically...")
                rows = await tracker.discover_groups()
                ok = [x for x in rows if x.get("status") == "OK"]
                print(f"Discovered valid groups: {len(ok)}/{settings.expected_groups}")
                if not ok:
                    raise RuntimeError("No valid Telegram groups were discovered.")
            start, end = local_day_range(args.date_from, args.date_to, settings.timezone)
            print(f"\n=== FULL BANNER RE-SCRAPE ===")
            print(f"From: {args.date_from}  To: {args.date_to}")
            print(f"Expected groups: {settings.expected_groups}")
            print("Checkpoint skipping is DISABLED for this command.\n")
            if not db.banner_mapping_groups():
                await tracker.discover_banner_mapping_group()
            result = await tracker.backfill_banner_sources(start, end, force=True)
            print(json.dumps({"scrape": result}, indent=2))
            rebuild = db.rebuild_banner_details(
                BannerNormalizer(settings.aliases_path), args.date_from, args.date_to
            )
            print(json.dumps({"rebuild_banner_data": rebuild}, indent=2))
            output = settings.export_dir / monthly_filename("banner", args.date_from[:7])
            exported = export_excel(
                db, settings.banner_template_for_month(args.date_from[:7]),
                output, args.date_from, args.date_to
            )
            print(f"\nFINAL EXCEL: {exported.resolve()}")
        elif args.command == "rescrape_product_display":
            if not db.product_display_groups():
                rows = await tracker.discover_product_display_group()
                if not any(row.get("status") == "OK" for row in rows):
                    raise RuntimeError(
                        f"Telegram group '{settings.product_display_group_name}' was not found."
                    )
            product_start, product_end = _validated_product_display_range(
                args.date_from, args.date_to
            )
            start, end = local_day_range(product_start, product_end, settings.timezone)
            print("\n=== PRODUCT DISPLAY RE-SCRAPE ===")
            print(f"Source group: {settings.product_display_group_name}")
            print(f"From: {product_start}  To: {product_end}")
            result = await tracker.backfill_product_display(start, end, force=True)
            print(json.dumps(result, indent=2))
            db.rebuild_product_display(product_start, product_end)
            output = settings.export_dir / monthly_filename(
                "product_display", product_start[:7]
            )
            template = settings.template_path.parent / "Template_Product_Display.xlsx"
            exported = export_product_display(
                db, template, output, product_start, product_end,
                settings.staff_master_path,
            )
            print(f"\nFINAL PRODUCT DISPLAY EXCEL: {exported.resolve()}")
    finally:
        await tracker.disconnect()


def main() -> None:
    args = parser().parse_args()
    settings = Settings.load(require_telegram=args.command in {
        "discover", "backfill", "live", "rescrape_aug26",
        "rescrape_product_display", "telegram_test", "scrape_continue",
        "scrape_outlet_visit", "scrape_banner_daily", "refresh_gp_members",
    })
    settings.ensure_directories()
    db = Database(settings.database_path)
    if args.command in {
        "discover", "backfill", "live", "rescrape_aug26",
        "rescrape_product_display", "telegram_test", "scrape_continue",
        "scrape_outlet_visit", "scrape_banner_daily", "refresh_gp_members",
    }:
        asyncio.run(telegram_command(args, settings, db))
    elif args.command == 'audit_outlet_visit':
        from banner_tracker.coverage_audit import audit_outlet_coverage
        print(json.dumps(audit_outlet_coverage(db,args.date_from,args.date_to), indent=2))
    elif args.command == "import_base":
        from pathlib import Path
        from banner_tracker.base_importer import resolve_manual_base_path
        manual_dir = Path(__file__).resolve().parent / "manual_base"
        source = resolve_manual_base_path(Path(args.file) if args.file else None, manual_dir)
        print(f"Historical base: {source.resolve()}")
        result = import_excel_base(
            db, BannerNormalizer(settings.aliases_path), source,
            args.date_from, args.date_to,
            reset_existing=True,
            timezone_name=settings.timezone,
        )
        print(json.dumps(result, indent=2, ensure_ascii=False))
        print(
            "\nBase import complete. All 65 groups start after 18-Aug-2026. "
            "The first continuation replaces each date boundary with that group's real Telegram Message ID."
        )
    elif args.command == "export":
        normalizer = BannerNormalizer(settings.aliases_path)
        banner_start = max(args.date_from, BANNER_TRACKING_START_DATE)
        db.recover_forms_from_saved_sources(normalizer, banner_start, args.date_to)
        db.rebuild_banner_details(normalizer, banner_start, args.date_to)
        output = settings.export_dir / monthly_filename("banner", args.date_from[:7])
        if args.output:
            from pathlib import Path
            output = Path(args.output)
        print(export_excel(
            db, settings.banner_template_for_month(args.date_from[:7]),
            output, args.date_from, args.date_to,
        ).resolve())
    elif args.command == "export_product_display":
        product_start, product_end = _validated_product_display_range(
            args.date_from, args.date_to
        )
        missing_ranges = db.missing_track_ranges(
            "PRODUCT_DISPLAY", product_start, product_end, force=False
        )
        if missing_ranges:
            print(
                "Product Display data is incomplete; scraping only missing days "
                f"from the 65 dealer Execution groups: "
                f"{missing_ranges}"
            )
            telegram_settings = Settings.load(require_telegram=True)
            telegram_settings.ensure_directories()
            asyncio.run(_scrape_missing_product_display(
                telegram_settings, db, missing_ranges
            ))
            still_missing = db.missing_track_ranges(
                "PRODUCT_DISPLAY", product_start, product_end, force=False
            )
            if still_missing:
                raise RuntimeError(
                    f"Product Display dates are still incomplete: {still_missing}. "
                    "The workbook was not exported."
                )
        db.rebuild_product_display(product_start, product_end)
        output = settings.export_dir / monthly_filename(
            "product_display", product_start[:7]
        )
        if args.output:
            from pathlib import Path
            output = Path(args.output)
        template = settings.template_path.parent / "Template_Product_Display.xlsx"
        print(export_product_display(
            db, template, output, product_start, product_end,
            settings.staff_master_path,
        ).resolve())
    elif args.command == "export_outlet_visit":
        outlet_start = max(args.date_from, OUTLET_VISIT_START_DATE)
        output = settings.export_dir / monthly_filename("outlet_visit", args.date_from[:7])
        if args.output:
            from pathlib import Path
            output = Path(args.output)
        print(export_outlet_visit(
            db, output, outlet_start, args.date_to, settings.staff_master_path
        ).resolve())
    elif args.command == "export_report_gp":
        from pathlib import Path
        outlet_start = max(args.date_from, OUTLET_VISIT_START_DATE)
        from banner_tracker.gp_daily_export import export_report_gp_daily
        for exported in export_report_gp_daily(
            db, settings.export_dir, outlet_start, args.date_to,
            settings.report_gp_template_path, settings.staff_master_path,
            so_master_path=Path(args.so_master) if args.so_master else settings.gp_so_master_path,
            require_complete_al_scan=not args.allow_partial,
            output_path=Path(args.output) if args.output else None,
            allow_current_day_snapshot=args.include_today,
        ):
            print(exported.resolve())
    elif args.command == "export_combined":
        from pathlib import Path
        normalizer = BannerNormalizer(settings.aliases_path)
        banner_start = max(args.date_from, BANNER_TRACKING_START_DATE)
        combined_banner_start = max(args.date_from, COMBINED_BANNER_START_DATE)
        outlet_start = max(args.date_from, OUTLET_VISIT_START_DATE)
        product_start = max(args.date_from, PRODUCT_DISPLAY_START_DATE)
        db.recover_forms_from_saved_sources(normalizer, banner_start, args.date_to)
        db.rebuild_banner_details(normalizer, banner_start, args.date_to)
        db.rebuild_outlet_visits(outlet_start, args.date_to)
        db.rebuild_product_display(product_start, args.date_to)
        report_month = args.date_from[:7]
        output = settings.export_dir / monthly_filename("combined_summary", report_month)
        if args.output:
            output = Path(args.output)
        banner_source = settings.export_dir / monthly_filename("banner", report_month)
        outlet_source = settings.export_dir / monthly_filename("outlet_visit", report_month)
        product_source = settings.export_dir / monthly_filename("product_display", report_month)
        print(export_combined_summary(
            db, output, product_start, args.date_to,
            banner_start_date=combined_banner_start,
            outlet_start_date=outlet_start,
            product_start_date=product_start,
            banner_workbook=banner_source,
            outlet_workbook=outlet_source,
            product_workbook=product_source,
        ).resolve())
    elif args.command == "export_all":
        outputs = export_five_reports(db, settings, args.date_from, args.date_to)
        for label, path in outputs.items():
            print(f"{label}: {path.resolve()}")
    elif args.command == "rebuild_banner_data":
        result = db.rebuild_banner_details(
            BannerNormalizer(settings.aliases_path), args.date_from, args.date_to
        )
        print(json.dumps(result, indent=2))
    elif args.command == "rebuild_outlet_visit":
        print(json.dumps(db.rebuild_outlet_visits(args.date_from, args.date_to), indent=2))
    elif args.command == "base_status":
        status = db.base_status()
        print(json.dumps(status, indent=2, ensure_ascii=False))
        print("\nPer-group continuation checkpoints:")
        for row in status["checkpoints"]:
            print(f"{row['region']}-{row['dealer']:<8} last_message_id={row['last_message_id']} last_message_date={row['last_message_date']}")
    elif args.command == "status":
        with db.connect() as con:
            counts = {
                "execution_groups": con.execute(
                    """SELECT COUNT(*) FROM telegram_groups
                       WHERE is_active=1 AND source_kind='EXECUTION'"""
                ).fetchone()[0],
                "product_display_groups": con.execute(
                    """SELECT COUNT(*) FROM telegram_groups
                       WHERE is_active=1 AND source_kind='PRODUCT_DISPLAY'"""
                ).fetchone()[0],
                "forms": con.execute("SELECT COUNT(*) FROM banner_forms").fetchone()[0],
                "banner_details": con.execute("SELECT COUNT(*) FROM banner_details").fetchone()[0],
                "gps_matched": con.execute("SELECT COUNT(*) FROM banner_forms WHERE gps_status='GPS_MATCHED'").fetchone()[0],
                "review": con.execute("SELECT COUNT(*) FROM banner_forms WHERE parse_status!='OK'").fetchone()[0],
                "outlet_visits": con.execute("SELECT COUNT(*) FROM outlet_visits").fetchone()[0],
                "product_display_forms": con.execute(
                    """SELECT COUNT(*) FROM banner_forms f
                       JOIN telegram_groups g ON g.group_id=f.group_id
                       WHERE g.source_kind='PRODUCT_DISPLAY'
                         AND f.product_display='Yes'"""
                ).fetchone()[0],
            }
        print(json.dumps(counts, indent=2))


if __name__ == "__main__":
    main()
