"""CLI entry point for the PMAY-G AwaasPlus 2024 Sanction Report Bot."""

from __future__ import annotations

import argparse
import os
from pathlib import Path

from dotenv import load_dotenv

from config import BotConfig, DEFAULT_OUTPUT_XLSX
from excel_exporter import (
    export_master_workbook,
    export_per_block_workbooks,
    export_per_gp_workbooks,
)
from storage import CheckpointStore


def _parse_csv_arg(raw: str | None) -> list[str]:
    if not raw or raw.strip().upper() == "ALL":
        return []
    return [part.strip() for part in raw.split(",") if part.strip()]


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Export PMAY-G AwaasPlus 2024 Sanction eligibility reports to formatted Excel "
            "(manual CAPTCHA login in visible Chromium)."
        )
    )
    parser.add_argument(
        "--block",
        default=None,
        help="Comma-separated block name(s), e.g. GEEDAM,DANTEWADA (default: env or ALL).",
    )
    parser.add_argument(
        "--gp",
        default=None,
        help="Comma-separated Gram Panchayat name(s) to filter (default: ALL).",
    )
    parser.add_argument(
        "--scheme",
        default=None,
        help="Comma-separated Scheme name(s) to filter (default: env or ALL).",
    )
    parser.add_argument(
        "--category",
        default=None,
        help="Comma-separated Social Category filter, e.g. SC/ST or ALL (default: SC/ST).",
    )
    parser.add_argument(
        "--output",
        default=None,
        help=f"Master Excel output path (default: {DEFAULT_OUTPUT_XLSX}).",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=None,
        help="Delay in seconds between View Details clicks (default: 0.8).",
    )
    parser.add_argument(
        "--per-gp",
        action="store_true",
        help="Also generate one standalone Excel file per Gram Panchayat in output/by_gp/.",
    )
    parser.add_argument(
        "--no-per-block",
        action="store_true",
        help="Skip generating per-block Excel files in output/by_block/.",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Re-scrape slices and beneficiaries already saved in data/progress.jsonl.",
    )
    parser.add_argument(
        "--inspect",
        action="store_true",
        help="Log in manually, navigate to Sanction page, and dump DOM snapshots to debug/.",
    )
    parser.add_argument(
        "--export-only",
        action="store_true",
        help="Rebuild formatted Excel file(s) from data/progress.jsonl without launching browser.",
    )
    parser.add_argument(
        "--minimize",
        action="store_true",
        help="Minimize browser window automatically after manual CAPTCHA login.",
    )
    return parser


def main() -> None:
    load_dotenv()
    args = build_parser().parse_args()

    blocks_raw = args.block if args.block is not None else os.getenv("PMAYG_BLOCKS", "ALL")
    schemes_raw = args.scheme if args.scheme is not None else os.getenv("PMAYG_SCHEMES", "ALL")
    categories_raw = (
        args.category if args.category is not None else os.getenv("PMAYG_CATEGORIES", "SC/ST")
    )
    output_path = Path(
        args.output or os.getenv("PMAYG_OUTPUT_XLSX", str(DEFAULT_OUTPUT_XLSX))
    )
    delay = (
        args.delay
        if args.delay is not None
        else float(os.getenv("PMAYG_ACTION_DELAY", "0.8"))
    )

    cfg = BotConfig(
        user_id=os.getenv("PMAYG_USER_ID", ""),
        password=os.getenv("PMAYG_PASSWORD", ""),
        financial_year=os.getenv("PMAYG_FINANCIAL_YEAR", "2026-27"),
        blocks=_parse_csv_arg(blocks_raw),
        gram_panchayats=_parse_csv_arg(args.gp),
        schemes=_parse_csv_arg(schemes_raw),
        categories=_parse_csv_arg(categories_raw),
        output_xlsx=output_path,
        action_delay_sec=max(0.2, delay),
        export_by_block=not args.no_per_block,
        export_by_gp=args.per_gp,
        force_rescrape=args.force,
        inspect_only=args.inspect,
        minimize_after_login=args.minimize,
    )

    if args.export_only:
        store = CheckpointStore(cfg.checkpoint_file, cfg.completed_slices_file)
        grouped = store.records_by_block()
        master = export_master_workbook(grouped, cfg.output_xlsx)
        print(f"[EXPORT] Master Excel written: {master} ({len(store.all_records())} records)")
        if cfg.export_by_block:
            block_paths = export_per_block_workbooks(grouped, cfg.output_xlsx.parent / "by_block")
            print(f"[EXPORT] Per-block files written: {len(block_paths)}")
        if cfg.export_by_gp:
            gp_paths = export_per_gp_workbooks(grouped, cfg.output_xlsx.parent / "by_gp")
            print(f"[EXPORT] Per-GP files written: {len(gp_paths)}")
        return

    from bot import PmaygSanctionBot

    bot = PmaygSanctionBot(cfg)
    bot.run()


if __name__ == "__main__":
    main()
