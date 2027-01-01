"""Build SQLAlchemy table metadata from the pipeline configuration."""

from __future__ import annotations

from sqlalchemy import (
    Boolean,
    Column,
    Date,
    DateTime,
    Float,
    ForeignKey,
    Integer,
    MetaData,
    String,
    Table,
    Text,
)

from excel_to_sql.config import PipelineConfig, SourceSpec

TYPE_MAP = {
    "string": String,
    "integer": Integer,
    "number": Float,
    "date": Date,
    "boolean": Boolean,
}


def build_metadata(config: PipelineConfig) -> MetaData:
    """Create table metadata for every source, plus the load-run log."""
    metadata = MetaData()
    tables: dict[str, Table] = {}

    for source in config.sources:
        if source.table in tables:
            _assert_compatible(tables[source.table], source)
            continue
        tables[source.table] = _table_for_source(metadata, source)

    Table(
        "load_runs",
        metadata,
        Column("run_id", Integer, primary_key=True, autoincrement=True),
        Column("started_at", DateTime, nullable=False),
        Column("finished_at", DateTime),
        Column("database_url", Text),
        Column("dry_run", Boolean, nullable=False, default=False),
        Column("rows_read", Integer),
        Column("rows_loaded", Integer),
        Column("rows_rejected", Integer),
        Column("status", String, nullable=False),
    )
    return metadata


def _table_for_source(metadata: MetaData, source: SourceSpec) -> Table:
    columns: list[Column] = []
    fk_by_column = {item.column: item for item in source.foreign_keys}

    for spec in source.columns:
        sqlalchemy_type = TYPE_MAP[spec.type]()
        extras = []
        if spec.name in fk_by_column:
            target = fk_by_column[spec.name]
            extras.append(
                ForeignKey(f"{target.references_table}.{target.references_column}")
            )
        columns.append(
            Column(
                spec.name,
                sqlalchemy_type,
                *extras,
                primary_key=spec.name in source.key,
                nullable=not spec.required and spec.name not in source.key,
            )
        )

    return Table(source.table, metadata, *columns)


def _assert_compatible(table: Table, source: SourceSpec) -> None:
    existing = {column.name for column in table.columns}
    incoming = {column.name for column in source.columns}
    if existing != incoming:
        raise ValueError(
            f"Source {source.id} maps to table {source.table} with columns "
            f"{sorted(incoming)}, but an earlier source defined {sorted(existing)}."
        )
    existing_key = tuple(column.name for column in table.primary_key.columns)
    if existing_key != source.key:
        raise ValueError(
            f"Source {source.id} uses key {source.key}, but table {source.table} "
            f"already uses {existing_key}."
        )
