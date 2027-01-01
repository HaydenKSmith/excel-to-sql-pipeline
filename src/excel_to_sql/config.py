"""Load and validate the pipeline YAML configuration."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

import yaml

SUPPORTED_TYPES = frozenset({"string", "integer", "number", "date", "boolean"})


class ConfigError(ValueError):
    """Raised when the pipeline configuration is missing or invalid."""


@dataclass(frozen=True)
class ColumnSpec:
    """Canonical column definition, including accepted spreadsheet headers."""

    name: str
    aliases: tuple[str, ...]
    type: str
    required: bool = False
    allowed: tuple[str, ...] | None = None
    value_aliases: dict[str, str] | None = None


@dataclass(frozen=True)
class ForeignKeySpec:
    """Reference from a source column to a previously loaded table."""

    column: str
    references_table: str
    references_column: str


@dataclass(frozen=True)
class SourceSpec:
    """One workbook sheet mapped onto one database table."""

    id: str
    table: str
    workbook: str
    sheet: str
    key: tuple[str, ...]
    columns: tuple[ColumnSpec, ...]
    foreign_keys: tuple[ForeignKeySpec, ...] = ()

    def column(self, name: str) -> ColumnSpec:
        """Return the column spec with the given canonical name."""
        for column in self.columns:
            if column.name == name:
                return column
        raise KeyError(name)

    def alias_lookup(self) -> dict[str, str]:
        """Map normalised header text to canonical column names."""
        lookup: dict[str, str] = {}
        for column in self.columns:
            for alias in (column.name, *column.aliases):
                lookup[normalise_header(alias)] = column.name
        return lookup


@dataclass(frozen=True)
class PipelineConfig:
    """Fully parsed pipeline configuration."""

    database_url: str
    input_dir: Path
    report_dir: Path
    header_search_rows: int
    sources: tuple[SourceSpec, ...]
    config_path: Path


def normalise_header(value: Any) -> str:
    """Return a comparison key for a spreadsheet header.

    Case, surrounding whitespace, and punctuation are ignored so that
    ``Asset Tag``, ``ASSET_TAG``, and ``asset tag`` all match.
    """
    if value is None:
        return ""
    text = str(value).strip().lower()
    return "".join(character for character in text if character.isalnum())


def load_config(path: str | Path) -> PipelineConfig:
    """Read a YAML config file and return a validated ``PipelineConfig``."""
    config_path = Path(path).expanduser().resolve()
    if not config_path.is_file():
        raise ConfigError(f"Config file not found: {config_path}")

    with config_path.open(encoding="utf-8") as handle:
        raw = yaml.safe_load(handle) or {}

    if not isinstance(raw, dict):
        raise ConfigError("Config root must be a mapping.")

    database = raw.get("database") or {}
    paths = raw.get("paths") or {}
    reader = raw.get("reader") or {}
    sources_raw = raw.get("sources")

    database_url = database.get("url")
    if not database_url or not isinstance(database_url, str):
        raise ConfigError("database.url is required.")

    input_dir = Path(paths.get("input_dir", "sample_data/workbooks"))
    report_dir = Path(paths.get("report_dir", "reports"))
    header_search_rows = int(reader.get("header_search_rows", 15))
    if header_search_rows < 1:
        raise ConfigError("reader.header_search_rows must be at least 1.")

    if not sources_raw or not isinstance(sources_raw, list):
        raise ConfigError("sources must be a non-empty list.")

    sources = tuple(_parse_source(item, index) for index, item in enumerate(sources_raw))
    _validate_source_ids(sources)

    return PipelineConfig(
        database_url=database_url,
        input_dir=input_dir,
        report_dir=report_dir,
        header_search_rows=header_search_rows,
        sources=sources,
        config_path=config_path,
    )


def _parse_source(raw: Any, index: int) -> SourceSpec:
    if not isinstance(raw, dict):
        raise ConfigError(f"sources[{index}] must be a mapping.")

    source_id = _require_str(raw, "id", f"sources[{index}]")
    table = _require_str(raw, "table", source_id)
    workbook = _require_str(raw, "workbook", source_id)
    sheet = _require_str(raw, "sheet", source_id)

    key_raw = raw.get("key")
    if not key_raw or not isinstance(key_raw, list) or not all(isinstance(k, str) for k in key_raw):
        raise ConfigError(f"{source_id}: key must be a non-empty list of column names.")
    key = tuple(key_raw)

    columns_raw = raw.get("columns")
    if not columns_raw or not isinstance(columns_raw, dict):
        raise ConfigError(f"{source_id}: columns must be a non-empty mapping.")

    columns = tuple(_parse_column(name, spec, source_id) for name, spec in columns_raw.items())
    column_names = {column.name for column in columns}

    missing_keys = [name for name in key if name not in column_names]
    if missing_keys:
        raise ConfigError(f"{source_id}: key columns not defined: {missing_keys}")

    foreign_keys = tuple(
        _parse_foreign_key(item, source_id, column_names)
        for item in (raw.get("foreign_keys") or [])
    )

    return SourceSpec(
        id=source_id,
        table=table,
        workbook=workbook,
        sheet=sheet,
        key=key,
        columns=columns,
        foreign_keys=foreign_keys,
    )


def _parse_column(name: str, raw: Any, source_id: str) -> ColumnSpec:
    if not isinstance(name, str) or not name:
        raise ConfigError(f"{source_id}: column names must be non-empty strings.")
    if raw is None:
        raw = {}
    if not isinstance(raw, dict):
        raise ConfigError(f"{source_id}.{name}: column spec must be a mapping.")

    column_type = raw.get("type", "string")
    if column_type not in SUPPORTED_TYPES:
        raise ConfigError(
            f"{source_id}.{name}: unsupported type {column_type!r}. "
            f"Use one of {sorted(SUPPORTED_TYPES)}."
        )

    aliases_raw = raw.get("aliases") or []
    if not isinstance(aliases_raw, list) or not all(isinstance(alias, str) for alias in aliases_raw):
        raise ConfigError(f"{source_id}.{name}: aliases must be a list of strings.")

    allowed_raw = raw.get("allowed")
    allowed: tuple[str, ...] | None = None
    if allowed_raw is not None:
        if not isinstance(allowed_raw, list) or not all(isinstance(item, str) for item in allowed_raw):
            raise ConfigError(f"{source_id}.{name}: allowed must be a list of strings.")
        allowed = tuple(allowed_raw)

    value_aliases_raw = raw.get("value_aliases") or {}
    if not isinstance(value_aliases_raw, dict):
        raise ConfigError(f"{source_id}.{name}: value_aliases must be a mapping.")
    value_aliases = {
        str(key).strip().lower(): str(value) for key, value in value_aliases_raw.items()
    } or None

    return ColumnSpec(
        name=name,
        aliases=tuple(aliases_raw),
        type=column_type,
        required=bool(raw.get("required", False)),
        allowed=allowed,
        value_aliases=value_aliases,
    )


def _parse_foreign_key(raw: Any, source_id: str, column_names: set[str]) -> ForeignKeySpec:
    if not isinstance(raw, dict):
        raise ConfigError(f"{source_id}: each foreign key must be a mapping.")
    column = _require_str(raw, "column", source_id)
    references = _require_str(raw, "references", source_id)
    if column not in column_names:
        raise ConfigError(f"{source_id}: foreign key column {column!r} is not defined.")
    if "." not in references:
        raise ConfigError(
            f"{source_id}: foreign key references must look like table.column."
        )
    table, ref_column = references.split(".", 1)
    if not table or not ref_column:
        raise ConfigError(f"{source_id}: invalid foreign key reference {references!r}.")
    return ForeignKeySpec(column=column, references_table=table, references_column=ref_column)


def _require_str(raw: dict[str, Any], field: str, context: str) -> str:
    value = raw.get(field)
    if not isinstance(value, str) or not value.strip():
        raise ConfigError(f"{context}: {field} is required.")
    return value.strip()


def _validate_source_ids(sources: tuple[SourceSpec, ...]) -> None:
    seen: set[str] = set()
    for source in sources:
        if source.id in seen:
            raise ConfigError(f"Duplicate source id: {source.id}")
        seen.add(source.id)
