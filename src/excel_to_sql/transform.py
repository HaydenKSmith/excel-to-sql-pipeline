"""Map spreadsheet columns, coerce types, validate rows, and drop duplicates."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from typing import Any

import pandas as pd

from excel_to_sql.config import ColumnSpec, SourceSpec, normalise_header
from excel_to_sql.reader import SOURCE_ROW_COLUMN, SheetData

EXCEL_EPOCH = datetime(1899, 12, 30)
DATE_FORMATS = (
    "%Y-%m-%d",
    "%d/%m/%Y",
    "%m/%d/%Y",
    "%d-%m-%Y",
    "%d.%m.%Y",
    "%Y/%m/%d",
    "%d %b %Y",
    "%d %B %Y",
    "%b %d %Y",
    "%B %d %Y",
)
TRUE_VALUES = frozenset({"true", "yes", "y", "1", "t"})
FALSE_VALUES = frozenset({"false", "no", "n", "0", "f"})


@dataclass
class RejectedRow:
    """A source row that will not be written to the database."""

    source_id: str
    workbook: str
    sheet: str
    source_row: int
    table: str
    key_value: str
    reason: str
    detail: str


@dataclass
class TransformResult:
    """Accepted records and rejected rows for one source."""

    records: list[dict[str, Any]] = field(default_factory=list)
    rejected: list[RejectedRow] = field(default_factory=list)
    rows_read: int = 0


def transform_sheet(sheet: SheetData, source: SourceSpec) -> TransformResult:
    """Map, coerce, validate, and de-duplicate one sheet."""
    mapped = map_columns(sheet.frame, source)
    result = TransformResult(rows_read=len(mapped))

    accepted: list[dict[str, Any]] = []
    for row in mapped.to_dict(orient="records"):
        source_row = int(row.pop(SOURCE_ROW_COLUMN))
        record, errors = coerce_and_validate(row, source)
        key_value = _format_key(record, source)
        if errors:
            result.rejected.append(
                RejectedRow(
                    source_id=source.id,
                    workbook=sheet.workbook,
                    sheet=sheet.sheet,
                    source_row=source_row,
                    table=source.table,
                    key_value=key_value,
                    reason="validation_failed",
                    detail="; ".join(errors),
                )
            )
            continue
        record[SOURCE_ROW_COLUMN] = source_row
        accepted.append(record)

    kept, superseded = deduplicate(accepted, source)
    for record in superseded:
        result.rejected.append(
            RejectedRow(
                source_id=source.id,
                workbook=sheet.workbook,
                sheet=sheet.sheet,
                source_row=int(record[SOURCE_ROW_COLUMN]),
                table=source.table,
                key_value=_format_key(record, source),
                reason="duplicate_superseded",
                detail="A later row with the same key was kept.",
            )
        )

    result.records = kept
    return result


def map_columns(frame: pd.DataFrame, source: SourceSpec) -> pd.DataFrame:
    """Rename matching headers to canonical names and drop unused columns."""
    lookup = source.alias_lookup()
    rename: dict[str, str] = {}
    used_canonical: set[str] = set()

    for header in frame.columns:
        if header == SOURCE_ROW_COLUMN:
            continue
        canonical = lookup.get(normalise_header(header))
        if canonical and canonical not in used_canonical:
            rename[header] = canonical
            used_canonical.add(canonical)

    mapped = frame.rename(columns=rename)
    keep = [column.name for column in source.columns if column.name in mapped.columns]
    keep.append(SOURCE_ROW_COLUMN)
    mapped = mapped.loc[:, keep].copy()

    for column in source.columns:
        if column.name not in mapped.columns:
            mapped[column.name] = None
    return mapped


def coerce_and_validate(
    row: dict[str, Any], source: SourceSpec
) -> tuple[dict[str, Any], list[str]]:
    """Coerce one mapped row and collect validation errors."""
    record: dict[str, Any] = {}
    errors: list[str] = []

    for column in source.columns:
        raw_value = row.get(column.name)
        coerced, error = coerce_value(raw_value, column)
        if error:
            errors.append(f"{column.name}: {error}")
            record[column.name] = None
            continue
        if column.required and _is_missing(coerced):
            errors.append(f"{column.name}: required value is missing")
            record[column.name] = None
            continue
        if (
            column.allowed
            and not _is_missing(coerced)
            and str(coerced) not in column.allowed
        ):
            errors.append(
                f"{column.name}: {coerced!r} is not one of {list(column.allowed)}"
            )
        record[column.name] = coerced

    return record, errors


def coerce_value(value: Any, column: ColumnSpec) -> tuple[Any, str | None]:
    """Convert a cell to the configured type. Empty cells become ``None``."""
    if _is_missing(value):
        return None, None

    if column.type == "string":
        text = _as_clean_string(value)
        if text is None:
            return None, None
        return _apply_value_aliases(text, column), None

    if column.type == "integer":
        number, error = _as_number(value)
        if error:
            return None, error
        if number is None:
            return None, None
        if not float(number).is_integer():
            return None, f"{value!r} is not a whole number"
        return int(number), None

    if column.type == "number":
        number, error = _as_number(value)
        if error:
            return None, error
        return number, None

    if column.type == "date":
        parsed, error = _as_date(value)
        if error:
            return None, error
        return parsed, None

    if column.type == "boolean":
        parsed, error = _as_boolean(value)
        if error:
            return None, error
        return parsed, None

    return None, f"unsupported type {column.type!r}"


def deduplicate(
    records: list[dict[str, Any]], source: SourceSpec
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Keep the last row for each key and return the earlier copies separately."""
    last_index: dict[tuple[Any, ...], int] = {}
    for index, record in enumerate(records):
        last_index[_record_key(record, source)] = index

    kept: list[dict[str, Any]] = []
    superseded: list[dict[str, Any]] = []
    for index, record in enumerate(records):
        if last_index[_record_key(record, source)] == index:
            kept.append(record)
        else:
            superseded.append(record)
    return kept, superseded


def apply_foreign_keys(
    records: list[dict[str, Any]],
    source: SourceSpec,
    known_keys: dict[str, set[Any]],
    workbook: str,
    sheet: str,
    source_rows: list[int] | None = None,
) -> tuple[list[dict[str, Any]], list[RejectedRow]]:
    """Reject rows whose foreign keys do not exist in already loaded tables."""
    if not source.foreign_keys:
        return records, []

    accepted: list[dict[str, Any]] = []
    rejected: list[RejectedRow] = []
    for index, record in enumerate(records):
        errors: list[str] = []
        for foreign_key in source.foreign_keys:
            value = record.get(foreign_key.column)
            if _is_missing(value):
                continue
            available = known_keys.get(foreign_key.references_table, set())
            if value not in available:
                errors.append(
                    f"{foreign_key.column}: {value!r} was not found in "
                    f"{foreign_key.references_table}.{foreign_key.references_column}"
                )
        if errors:
            if source_rows:
                source_row = source_rows[index]
            else:
                source_row = int(record.get(SOURCE_ROW_COLUMN) or 0)
            rejected.append(
                RejectedRow(
                    source_id=source.id,
                    workbook=workbook,
                    sheet=sheet,
                    source_row=source_row,
                    table=source.table,
                    key_value=_format_key(record, source),
                    reason="foreign_key_missing",
                    detail="; ".join(errors),
                )
            )
        else:
            accepted.append(record)
    return accepted, rejected


def _apply_value_aliases(text: str, column: ColumnSpec) -> str:
    if not column.value_aliases:
        return text
    mapped = column.value_aliases.get(text.strip().lower())
    return mapped if mapped is not None else text


def _as_clean_string(value: Any) -> str | None:
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    elif isinstance(value, int) and not isinstance(value, bool):
        text = str(value)
    else:
        text = str(value).strip()
    return text or None


def _as_number(value: Any) -> tuple[float | None, str | None]:
    if isinstance(value, bool):
        return None, f"{value!r} is not a number"
    if isinstance(value, (int, float)) and not pd.isna(value):
        return float(value), None
    text = str(value).strip().replace(",", "")
    if not text:
        return None, None
    try:
        return float(text), None
    except ValueError:
        return None, f"{value!r} is not a number"


def _as_date(value: Any) -> tuple[date | None, str | None]:
    if isinstance(value, datetime):
        return value.date(), None
    if isinstance(value, date):
        return value, None
    if isinstance(value, pd.Timestamp):
        return value.date(), None
    if isinstance(value, (int, float)) and not isinstance(value, bool) and not pd.isna(value):
        # Excel stores dates as days since 1899-12-30.
        try:
            return (EXCEL_EPOCH + timedelta(days=float(value))).date(), None
        except (OverflowError, ValueError):
            return None, f"{value!r} is not a valid date"

    text = str(value).strip()
    if not text:
        return None, None
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date(), None
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(text).date(), None
    except ValueError:
        return None, f"{value!r} is not a recognised date"


def _as_boolean(value: Any) -> tuple[bool | None, str | None]:
    if isinstance(value, bool):
        return value, None
    if isinstance(value, (int, float)) and not pd.isna(value):
        if value == 1:
            return True, None
        if value == 0:
            return False, None
        return None, f"{value!r} is not a boolean"
    text = str(value).strip().lower()
    if text in TRUE_VALUES:
        return True, None
    if text in FALSE_VALUES:
        return False, None
    return None, f"{value!r} is not a boolean"


def _is_missing(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str) and not value.strip():
        return True
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def _record_key(record: dict[str, Any], source: SourceSpec) -> tuple[Any, ...]:
    return tuple(record.get(column) for column in source.key)


def _format_key(record: dict[str, Any], source: SourceSpec) -> str:
    parts = []
    for column in source.key:
        value = record.get(column)
        parts.append("" if _is_missing(value) else str(value))
    return "|".join(parts)
