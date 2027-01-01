"""Read a worksheet and locate the header row among title and blank lines."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd

from excel_to_sql.config import SourceSpec, normalise_header

SOURCE_ROW_COLUMN = "_source_row"


class ReaderError(ValueError):
    """Raised when a workbook or sheet cannot be read as expected."""


@dataclass
class SheetData:
    """Raw sheet contents after the header row has been identified."""

    frame: pd.DataFrame
    header_row: int
    workbook: str
    sheet: str


def read_source(
    input_dir: Path,
    source: SourceSpec,
    header_search_rows: int,
) -> SheetData:
    """Open the workbook named by ``source`` and return data rows.

    The header is not assumed to sit on the first line. Title banners and
    blank rows above the real headers are skipped.
    """
    workbook_path = input_dir / source.workbook
    if not workbook_path.is_file():
        raise ReaderError(f"Workbook not found: {workbook_path}")

    try:
        raw = pd.read_excel(
            workbook_path,
            sheet_name=source.sheet,
            header=None,
            dtype=object,
            engine="openpyxl",
        )
    except ValueError as exc:
        raise ReaderError(
            f"{source.workbook}: sheet {source.sheet!r} could not be read ({exc})."
        ) from exc

    if raw.empty:
        raise ReaderError(f"{source.workbook} / {source.sheet}: sheet is empty.")

    header_index = find_header_row(raw, source, header_search_rows)
    headers = [_cell_to_header(value) for value in raw.iloc[header_index].tolist()]
    body = raw.iloc[header_index + 1 :].copy()
    body.columns = _uniquify_headers(headers)
    body[SOURCE_ROW_COLUMN] = [int(index) + 1 for index in body.index]
    body = body.dropna(how="all", subset=[column for column in body.columns if column != SOURCE_ROW_COLUMN])
    body = body.reset_index(drop=True)

    return SheetData(
        frame=body,
        header_row=header_index + 1,
        workbook=source.workbook,
        sheet=source.sheet,
    )


def find_header_row(raw: pd.DataFrame, source: SourceSpec, search_rows: int) -> int:
    """Return the 0-based index of the row that best matches known aliases."""
    lookup = source.alias_lookup()
    limit = min(search_rows, len(raw))
    best_index = -1
    best_score = 0

    for index in range(limit):
        values = raw.iloc[index].tolist()
        matched = {
            lookup[normalise_header(value)]
            for value in values
            if normalise_header(value) in lookup
        }
        score = len(matched)
        if score > best_score:
            best_score = score
            best_index = index

    required_names = {column.name for column in source.columns if column.required}
    if best_index < 0 or best_score == 0:
        raise ReaderError(
            f"{source.workbook} / {source.sheet}: no header row matched the configured aliases."
        )

    header_values = raw.iloc[best_index].tolist()
    matched_required = {
        lookup[normalise_header(value)]
        for value in header_values
        if normalise_header(value) in lookup
    } & required_names
    missing_required = sorted(required_names - matched_required)
    if missing_required:
        raise ReaderError(
            f"{source.workbook} / {source.sheet}: header row {best_index + 1} is missing "
            f"required columns {missing_required}."
        )

    return best_index


def _cell_to_header(value: Any) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return str(value).strip()


def _uniquify_headers(headers: list[str]) -> list[str]:
    """Keep duplicate or blank headers distinct so pandas can label columns."""
    seen: dict[str, int] = {}
    unique: list[str] = []
    for index, header in enumerate(headers):
        base = header or f"_unnamed_{index}"
        count = seen.get(base, 0)
        seen[base] = count + 1
        unique.append(base if count == 0 else f"{base}_{count}")
    return unique
