"""Create tables and upsert validated records through SQLAlchemy."""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any, Iterable

from sqlalchemy import MetaData, Table, create_engine, event, inspect, select
from sqlalchemy.engine import Engine, make_url
from sqlalchemy.engine.url import URL

from excel_to_sql.config import SourceSpec


class LoaderError(RuntimeError):
    """Raised when the database cannot be prepared or written."""


def create_db_engine(database_url: str) -> Engine:
    """Return an engine for SQLite or any other SQLAlchemy URL."""
    engine = create_engine(database_url, future=True)
    if engine.dialect.name == "sqlite":
        _enable_sqlite_foreign_keys(engine)
    return engine


def prepare_database(engine: Engine, metadata: MetaData) -> None:
    """Create missing tables. Existing tables are left in place."""
    metadata.create_all(engine)


def fetch_key_set(engine: Engine, table: Table, key_columns: tuple[str, ...]) -> set[Any]:
    """Return the set of existing key values for a single-column key.

    Composite keys are returned as tuples.
    """
    if not inspect(engine).has_table(table.name):
        return set()

    columns = [table.c[name] for name in key_columns]
    with engine.connect() as connection:
        rows = connection.execute(select(*columns)).all()

    if len(key_columns) == 1:
        return {row[0] for row in rows}
    return {tuple(row) for row in rows}


def upsert_records(
    engine: Engine,
    table: Table,
    records: list[dict[str, Any]],
    key_columns: tuple[str, ...],
) -> int:
    """Insert new rows and update existing rows that share the same key.

    Re-running the same load therefore converges on one row per key.
    """
    if not records:
        return 0

    insert = _dialect_insert(engine)
    statement = insert(table).values(records)
    update_columns = {
        column.name: statement.excluded[column.name]
        for column in table.columns
        if column.name not in key_columns
    }
    if update_columns:
        statement = statement.on_conflict_do_update(
            index_elements=list(key_columns),
            set_=update_columns,
        )
    else:
        statement = statement.on_conflict_do_nothing(index_elements=list(key_columns))

    with engine.begin() as connection:
        connection.execute(statement)
    return len(records)


def record_load_run(
    engine: Engine,
    metadata: MetaData,
    *,
    started_at: datetime,
    finished_at: datetime,
    database_url: str,
    dry_run: bool,
    rows_read: int,
    rows_loaded: int,
    rows_rejected: int,
    status: str,
) -> None:
    """Append one row to ``load_runs`` describing this execution."""
    table = metadata.tables["load_runs"]
    with engine.begin() as connection:
        connection.execute(
            table.insert().values(
                started_at=started_at,
                finished_at=finished_at,
                database_url=redact_database_url(database_url),
                dry_run=dry_run,
                rows_read=rows_read,
                rows_loaded=rows_loaded,
                rows_rejected=rows_rejected,
                status=status,
            )
        )


def redact_database_url(database_url: str) -> str:
    """Hide a password if the URL contains one."""
    url: URL = make_url(database_url)
    return url.render_as_string(hide_password=True)


def utc_now() -> datetime:
    """Return a timezone-aware UTC timestamp."""
    return datetime.now(timezone.utc)


def table_row_count(engine: Engine, table_name: str) -> int:
    """Return the number of rows in ``table_name``."""
    metadata = MetaData()
    table = Table(table_name, metadata, autoload_with=engine)
    with engine.connect() as connection:
        return len(connection.execute(select(table)).all())


def _dialect_insert(engine: Engine):
    dialect = engine.dialect.name
    if dialect == "sqlite":
        from sqlalchemy.dialects.sqlite import insert

        return insert
    if dialect == "postgresql":
        from sqlalchemy.dialects.postgresql import insert

        return insert
    raise LoaderError(
        f"Upsert is implemented for SQLite and PostgreSQL, not {dialect!r}. "
        "Change the database URL to one of those dialects."
    )


def _enable_sqlite_foreign_keys(engine: Engine) -> None:
    @event.listens_for(engine, "connect")
    def _set_pragma(dbapi_connection, _connection_record) -> None:  # noqa: ANN001
        cursor = dbapi_connection.cursor()
        cursor.execute("PRAGMA foreign_keys=ON")
        cursor.close()


def source_key_values(records: Iterable[dict[str, Any]], source: SourceSpec) -> set[Any]:
    """Collect key values from transformed records."""
    if len(source.key) == 1:
        column = source.key[0]
        return {record[column] for record in records}
    return {tuple(record[column] for column in source.key) for record in records}
