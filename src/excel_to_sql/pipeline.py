"""Orchestrate reading, validation, de-duplication, and upsert."""

from __future__ import annotations

from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any

from excel_to_sql.config import PipelineConfig, load_config
from excel_to_sql.loader import (
    create_db_engine,
    fetch_key_set,
    prepare_database,
    record_load_run,
    redact_database_url,
    source_key_values,
    upsert_records,
    utc_now,
)
from excel_to_sql.reader import SOURCE_ROW_COLUMN, ReaderError, read_source
from excel_to_sql.report import write_reports
from excel_to_sql.schema import build_metadata
from excel_to_sql.transform import RejectedRow, apply_foreign_keys, transform_sheet


@dataclass
class SourceResult:
    """Counts for one configured source."""

    source_id: str
    table: str
    workbook: str
    sheet: str
    rows_read: int
    rows_loaded: int
    rows_rejected: int


@dataclass
class LoadResult:
    """Outcome of a full pipeline run."""

    dry_run: bool
    database_url: str
    sources: list[SourceResult] = field(default_factory=list)
    rejected: list[RejectedRow] = field(default_factory=list)
    rejected_report: Path | None = None
    summary_report: Path | None = None

    @property
    def rows_read(self) -> int:
        return sum(source.rows_read for source in self.sources)

    @property
    def rows_loaded(self) -> int:
        return sum(source.rows_loaded for source in self.sources)

    @property
    def rows_rejected(self) -> int:
        return sum(source.rows_rejected for source in self.sources)


def run_pipeline(
    config_path: str | Path = "config/pipeline.yaml",
    *,
    input_dir: str | Path | None = None,
    database_url: str | None = None,
    report_dir: str | Path | None = None,
    dry_run: bool = False,
) -> LoadResult:
    """Run the Excel-to-SQL load described by ``config_path``.

    CLI flags override the matching values in the config file.
    """
    config = load_config(config_path)
    config = _apply_overrides(
        config,
        input_dir=input_dir,
        database_url=database_url,
        report_dir=report_dir,
    )
    return execute(config, dry_run=dry_run)


def execute(config: PipelineConfig, *, dry_run: bool = False) -> LoadResult:
    """Run a load from an already parsed configuration."""
    started_at = utc_now()
    engine = create_db_engine(config.database_url)
    metadata = build_metadata(config)

    if not dry_run:
        prepare_database(engine, metadata)

    known_keys = _seed_known_keys(engine, metadata, config, dry_run=dry_run)
    result = LoadResult(
        dry_run=dry_run,
        database_url=redact_database_url(config.database_url),
    )

    try:
        for source in config.sources:
            sheet = read_source(config.input_dir, source, config.header_search_rows)
            transformed = transform_sheet(sheet, source)
            accepted, fk_rejected = apply_foreign_keys(
                transformed.records,
                source,
                known_keys,
                sheet.workbook,
                sheet.sheet,
            )
            rejected = [*transformed.rejected, *fk_rejected]
            clean_records = [_without_source_row(record) for record in accepted]

            if not dry_run:
                table = metadata.tables[source.table]
                upsert_records(engine, table, clean_records, source.key)

            known_keys.setdefault(source.table, set()).update(
                source_key_values(clean_records, source)
            )

            result.sources.append(
                SourceResult(
                    source_id=source.id,
                    table=source.table,
                    workbook=source.workbook,
                    sheet=source.sheet,
                    rows_read=transformed.rows_read,
                    rows_loaded=len(clean_records),
                    rows_rejected=len(rejected),
                )
            )
            result.rejected.extend(rejected)

        summary = _summary_payload(config, result, started_at)
        rejected_path, summary_path = write_reports(
            config.report_dir, result.rejected, summary
        )
        result.rejected_report = rejected_path
        result.summary_report = summary_path

        if not dry_run:
            record_load_run(
                engine,
                metadata,
                started_at=started_at,
                finished_at=utc_now(),
                database_url=config.database_url,
                dry_run=False,
                rows_read=result.rows_read,
                rows_loaded=result.rows_loaded,
                rows_rejected=result.rows_rejected,
                status="completed",
            )
    except Exception:
        if not dry_run and _load_runs_ready(engine):
            record_load_run(
                engine,
                metadata,
                started_at=started_at,
                finished_at=utc_now(),
                database_url=config.database_url,
                dry_run=False,
                rows_read=result.rows_read,
                rows_loaded=result.rows_loaded,
                rows_rejected=result.rows_rejected,
                status="failed",
            )
        raise
    finally:
        engine.dispose()

    return result


def initialise_database(
    config_path: str | Path = "config/pipeline.yaml",
    *,
    database_url: str | None = None,
) -> str:
    """Create empty tables for the configured schema and return the URL used."""
    config = load_config(config_path)
    if database_url:
        config = replace(config, database_url=database_url)
    engine = create_db_engine(config.database_url)
    try:
        prepare_database(engine, build_metadata(config))
    finally:
        engine.dispose()
    return redact_database_url(config.database_url)


def _apply_overrides(
    config: PipelineConfig,
    *,
    input_dir: str | Path | None,
    database_url: str | None,
    report_dir: str | Path | None,
) -> PipelineConfig:
    updates: dict[str, Any] = {}
    if input_dir is not None:
        updates["input_dir"] = Path(input_dir)
    if database_url is not None:
        updates["database_url"] = database_url
    if report_dir is not None:
        updates["report_dir"] = Path(report_dir)
    return replace(config, **updates) if updates else config


def _seed_known_keys(
    engine,
    metadata,
    config: PipelineConfig,
    *,
    dry_run: bool,
) -> dict[str, set[Any]]:
    known: dict[str, set[Any]] = {}
    tables_and_keys = {source.table: source.key for source in config.sources}
    for table_name, key in tables_and_keys.items():
        table = metadata.tables[table_name]
        if dry_run:
            try:
                known[table_name] = fetch_key_set(engine, table, key)
            except Exception:
                known[table_name] = set()
        else:
            known[table_name] = fetch_key_set(engine, table, key)
    return known


def _without_source_row(record: dict[str, Any]) -> dict[str, Any]:
    clean = dict(record)
    clean.pop(SOURCE_ROW_COLUMN, None)
    return clean


def _summary_payload(
    config: PipelineConfig, result: LoadResult, started_at
) -> dict[str, Any]:
    return {
        "started_at": started_at.isoformat(),
        "finished_at": utc_now().isoformat(),
        "dry_run": result.dry_run,
        "database_url": result.database_url,
        "input_dir": str(config.input_dir),
        "totals": {
            "rows_read": result.rows_read,
            "rows_loaded": result.rows_loaded,
            "rows_rejected": result.rows_rejected,
        },
        "sources": [
            {
                "source_id": source.source_id,
                "table": source.table,
                "workbook": source.workbook,
                "sheet": source.sheet,
                "rows_read": source.rows_read,
                "rows_loaded": source.rows_loaded,
                "rows_rejected": source.rows_rejected,
            }
            for source in result.sources
        ],
    }


def _load_runs_ready(engine) -> bool:
    from sqlalchemy import inspect

    return inspect(engine).has_table("load_runs")


# Re-export for callers that catch reader problems at the pipeline boundary.
__all__ = [
    "LoadResult",
    "ReaderError",
    "execute",
    "initialise_database",
    "run_pipeline",
]
