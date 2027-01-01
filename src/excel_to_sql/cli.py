"""Command-line interface for the Excel-to-SQL pipeline."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from excel_to_sql.config import ConfigError
from excel_to_sql.loader import LoaderError
from excel_to_sql.pipeline import initialise_database, run_pipeline
from excel_to_sql.reader import ReaderError


def build_parser() -> argparse.ArgumentParser:
    """Return the argument parser for ``excel-to-sql``."""
    parser = argparse.ArgumentParser(
        prog="excel-to-sql",
        description=(
            "Load messy Excel workbooks into a validated SQLite database. "
            "Point --database-url at PostgreSQL to use the same pipeline there."
        ),
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    load_parser = subparsers.add_parser(
        "load",
        help="Read workbooks, validate rows, and upsert accepted records.",
    )
    _add_shared_arguments(load_parser)
    load_parser.add_argument(
        "--input-dir",
        type=Path,
        help="Directory containing the workbooks named in the config.",
    )
    load_parser.add_argument(
        "--report-dir",
        type=Path,
        help="Directory for rejected_rows.csv and load_summary.json.",
    )
    load_parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Validate and write reports without changing the database.",
    )

    init_parser = subparsers.add_parser(
        "init",
        help="Create empty tables for the configured schema.",
    )
    _add_shared_arguments(init_parser)
    return parser


def main(argv: list[str] | None = None) -> int:
    """Parse arguments and run the requested command."""
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        if args.command == "init":
            url = initialise_database(args.config, database_url=args.database_url)
            print(f"Initialised database at {url}")
            return 0

        result = run_pipeline(
            args.config,
            input_dir=args.input_dir,
            database_url=args.database_url,
            report_dir=args.report_dir,
            dry_run=args.dry_run,
        )
    except (ConfigError, ReaderError, LoaderError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1

    mode = "Dry run" if result.dry_run else "Load"
    print(f"{mode} finished against {result.database_url}")
    for source in result.sources:
        print(
            f"  {source.source_id}: read {source.rows_read}, "
            f"loaded {source.rows_loaded}, rejected {source.rows_rejected}"
        )
    print(
        f"Totals: read {result.rows_read}, loaded {result.rows_loaded}, "
        f"rejected {result.rows_rejected}"
    )
    if result.rejected_report:
        print(f"Rejected rows: {result.rejected_report}")
    if result.summary_report:
        print(f"Summary: {result.summary_report}")
    return 0


def _add_shared_arguments(parser: argparse.ArgumentParser) -> None:
    parser.add_argument(
        "--config",
        type=Path,
        default=Path("config/pipeline.yaml"),
        help="Path to the pipeline YAML file (default: config/pipeline.yaml).",
    )
    parser.add_argument(
        "--database-url",
        help="SQLAlchemy database URL. Overrides database.url in the config.",
    )
