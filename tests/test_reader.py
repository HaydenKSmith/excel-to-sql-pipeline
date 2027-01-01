"""Tests for workbook reading and header detection."""

from pathlib import Path

import pytest

from excel_to_sql.config import ColumnSpec, SourceSpec
from excel_to_sql.reader import ReaderError, read_source
from tests.conftest import write_workbook


def _locations_source() -> SourceSpec:
    return SourceSpec(
        id="locations",
        table="locations",
        workbook="sites.xlsx",
        sheet="Sites",
        key=("location_code",),
        columns=(
            ColumnSpec("location_code", ("Site Code", "Loc ID"), "string", required=True),
            ColumnSpec("name", ("Site Name",), "string", required=True),
        ),
    )


def test_reader_skips_title_rows_and_blank_lines(tmp_path: Path) -> None:
    write_workbook(
        tmp_path / "sites.xlsx",
        {
            "Sites": [
                ["Facilities register"],
                ["Exported copy"],
                [],
                ["Site Code", "Site Name", "Notes"],
                ["WH-01", "Main Workshop", "keep"],
                [None, None, None],
                ["YD-02", "North Yard", None],
            ]
        },
    )
    sheet = read_source(tmp_path, _locations_source(), header_search_rows=10)
    assert sheet.header_row == 4
    assert list(sheet.frame["Site Code"]) == ["WH-01", "YD-02"]
    assert list(sheet.frame["_source_row"]) == [5, 7]


def test_reader_errors_when_required_header_is_missing(tmp_path: Path) -> None:
    write_workbook(
        tmp_path / "sites.xlsx",
        {"Sites": [["Site Code", "Notes"], ["WH-01", "no name column"]]},
    )
    with pytest.raises(ReaderError, match="missing required columns"):
        read_source(tmp_path, _locations_source(), header_search_rows=5)


def test_reader_errors_when_workbook_is_missing(tmp_path: Path) -> None:
    with pytest.raises(ReaderError, match="Workbook not found"):
        read_source(tmp_path, _locations_source(), header_search_rows=5)
