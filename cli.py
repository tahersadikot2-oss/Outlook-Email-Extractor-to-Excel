"""Command-line interface."""

from __future__ import annotations

import argparse
import logging
import sys
from datetime import datetime
from pathlib import Path

from . import __version__
from .config import EXCEL_CELL_LIMIT, ExportConfig
from .exporter import run_export
from .outlook_client import FOLDER_IDS


def _date(value: str) -> datetime:
    try:
        return datetime.strptime(value, "%Y-%m-%d")
    except ValueError:
        raise argparse.ArgumentTypeError(f"'{value}' is not a valid date (use YYYY-MM-DD)")


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="outlook-export",
        description="Export Outlook emails received on/after a date to an Excel file.",
    )
    p.add_argument("--start-date", type=_date, default=datetime(2024, 4, 1),
                   help="Include emails received on or after this date (YYYY-MM-DD). Default: 2024-04-01")
    p.add_argument("--end-date", type=_date, default=None,
                   help="Exclude emails received on or after this date (YYYY-MM-DD).")
    p.add_argument("-o", "--output", type=Path, default=Path("Outlook_Emails.xlsx"),
                   help="Output .xlsx path. Default: ./Outlook_Emails.xlsx")
    p.add_argument("--folder", choices=sorted(FOLDER_IDS), default="inbox",
                   help="Outlook folder to export. Default: inbox")
    p.add_argument("--no-body", action="store_true", help="Skip email bodies (smaller, faster, more private).")
    p.add_argument("--max-body-chars", type=int, default=EXCEL_CELL_LIMIT,
                   help=f"Truncate long text fields. Default: {EXCEL_CELL_LIMIT}")
    p.add_argument("-v", "--verbose", action="store_true", help="Verbose logging.")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        datefmt="%H:%M:%S",
    )
    if args.end_date and args.end_date <= args.start_date:
        print("error: --end-date must be after --start-date", file=sys.stderr)
        return 2

    config = ExportConfig(
        start_date=args.start_date,
        end_date=args.end_date,
        output_file=args.output,
        folder=args.folder,
        include_body=not args.no_body,
        max_body_chars=args.max_body_chars,
    )
    try:
        df = run_export(config)
    except Exception as exc:
        logging.getLogger(__name__).error("Export failed: %s", exc)
        return 1

    print(f"\nExported {len(df)} email(s) to {config.output_file}")
    return 0
