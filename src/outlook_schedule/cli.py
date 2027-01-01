"""Command-line interface for refreshing the Excel schedule."""

from __future__ import annotations

import argparse
import calendar
import sys
from datetime import date, datetime
from pathlib import Path

from outlook_schedule.config import load_config
from outlook_schedule.export_source import find_export_file
from outlook_schedule.graph import GraphError
from outlook_schedule.refresh import refresh_from_export, refresh_from_graph


def main(argv: list[str] | None = None) -> int:
    """Parse arguments and run the requested command. Returns a process exit code."""
    parser = _build_parser()
    args = parser.parse_args(argv)
    if args.command != "refresh":
        parser.print_help()
        return 2
    try:
        return _run_refresh(args)
    except (FileNotFoundError, ValueError, GraphError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="outlook-schedule",
        description="Refresh an Excel schedule from a shared Outlook calendar.",
    )
    sub = parser.add_subparsers(dest="command")
    refresh = sub.add_parser("refresh", help="Read the calendar and write the workbook.")
    refresh.add_argument(
        "--source",
        choices=("graph", "export"),
        default="export",
        help="graph reads Microsoft Graph; export reads a CSV or ICS file.",
    )
    refresh.add_argument("--from", dest="date_from", help="Inclusive start date (YYYY-MM-DD).")
    refresh.add_argument("--to", dest="date_to", help="Inclusive end date (YYYY-MM-DD).")
    refresh.add_argument("--dry-run", action="store_true", help="Parse and report without writing the workbook.")
    refresh.add_argument("--export-file", help="CSV or ICS file to read when --source export.")
    refresh.add_argument("--output", help="Workbook path. Defaults to OUTPUT_PATH.")
    refresh.add_argument("--env-file", default=".env", help="Path to a .env file.")
    return parser


def _run_refresh(args: argparse.Namespace) -> int:
    config = load_config(env_file=args.env_file if Path(args.env_file).exists() else None)
    today = date.today()
    start = _parse_cli_date(args.date_from) if args.date_from else today.replace(day=1)
    last_day = calendar.monthrange(today.year, today.month)[1]
    end = _parse_cli_date(args.date_to) if args.date_to else today.replace(day=last_day)
    if end < start:
        raise ValueError("--to must be on or after --from.")
    output = Path(args.output) if args.output else config.output_path

    if args.source == "export":
        export_path = Path(args.export_file) if args.export_file else find_export_file(config.export_dir)
        result = refresh_from_export(
            export_path=export_path,
            output_path=output,
            start=start,
            end=end,
            dry_run=args.dry_run,
            convention=config.convention,
            display_timezone=config.display_timezone,
        )
    else:
        result = refresh_from_graph(
            config=config,
            start=start,
            end=end,
            dry_run=args.dry_run,
            output_path=output,
        )

    mode = "Dry-run" if args.dry_run else "Refresh"
    print(
        f"{mode}: {result.entry_count} entries, {result.exception_count} exceptions "
        f"from {result.source}."
    )
    if result.written:
        print(f"Wrote {result.output_path}")
    else:
        print("No workbook written.")
    return 0


def _parse_cli_date(value: str) -> date:
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError as exc:
        raise ValueError(f"Dates must use YYYY-MM-DD, got {value!r}.") from exc
