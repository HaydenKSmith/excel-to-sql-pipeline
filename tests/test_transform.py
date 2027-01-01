"""Tests for mapping, coercion, validation, and de-duplication."""

from datetime import date

import pandas as pd

from excel_to_sql.config import ColumnSpec, SourceSpec
from excel_to_sql.reader import SOURCE_ROW_COLUMN, SheetData
from excel_to_sql.transform import (
    coerce_value,
    deduplicate,
    map_columns,
    transform_sheet,
)


def _status_column() -> ColumnSpec:
    return ColumnSpec(
        name="status",
        aliases=("Status",),
        type="string",
        required=True,
        allowed=("in_service", "retired"),
        value_aliases={"in service": "in_service"},
    )


def _asset_source() -> SourceSpec:
    return SourceSpec(
        id="assets",
        table="assets",
        workbook="assets.xlsx",
        sheet="Equipment",
        key=("asset_tag",),
        columns=(
            ColumnSpec("asset_tag", ("Asset Tag", "Tag #"), "string", required=True),
            ColumnSpec("name", ("Description",), "string", required=True),
            _status_column(),
            ColumnSpec("acquired_on", ("Acquired",), "date"),
            ColumnSpec("hours", ("Hours",), "number"),
            ColumnSpec("requires_calibration", ("Needs Calibration",), "boolean"),
        ),
    )


def test_coerce_string_strips_and_normalises_whole_numbers() -> None:
    column = ColumnSpec("serial_number", (), "string")
    assert coerce_value("  AB-12  ", column) == ("AB-12", None)
    assert coerce_value(44120.0, column) == ("44120", None)


def test_coerce_date_accepts_common_formats() -> None:
    column = ColumnSpec("acquired_on", (), "date")
    assert coerce_value("12/06/2018", column) == (date(2018, 6, 12), None)
    assert coerce_value("2017-11-03", column) == (date(2017, 11, 3), None)
    assert coerce_value(date(2019, 4, 12), column) == (date(2019, 4, 12), None)


def test_coerce_boolean_and_number() -> None:
    flag = ColumnSpec("requires_calibration", (), "boolean")
    hours = ColumnSpec("hours", (), "number")
    assert coerce_value("Yes", flag) == (True, None)
    assert coerce_value("n", flag) == (False, None)
    assert coerce_value("2.5", hours) == (2.5, None)
    value, error = coerce_value("two", hours)
    assert value is None
    assert error is not None


def test_map_columns_uses_aliases_and_keeps_source_row() -> None:
    source = _asset_source()
    frame = pd.DataFrame(
        {
            "Tag #": ["EQ-1"],
            "Description": ["Pump"],
            "Status": ["In Service"],
            "Unused": ["ignore me"],
            SOURCE_ROW_COLUMN: [4],
        }
    )
    mapped = map_columns(frame, source)
    assert list(mapped["asset_tag"]) == ["EQ-1"]
    assert "Unused" not in mapped.columns
    assert list(mapped[SOURCE_ROW_COLUMN]) == [4]


def test_transform_rejects_invalid_rows_and_keeps_last_duplicate() -> None:
    source = _asset_source()
    frame = pd.DataFrame(
        {
            "Asset Tag": ["EQ-1", "EQ-1", None, "EQ-2"],
            "Description": ["Pump", "Pump updated", "No tag", "Gauge"],
            "Status": ["In Service", "in service", "In Service", "broken"],
            "Acquired": ["2019-04-12", "2019-04-12", "2019-04-12", "not a date"],
            "Hours": [1, 1, 1, 1],
            "Needs Calibration": ["No", "No", "No", "Yes"],
            SOURCE_ROW_COLUMN: [4, 5, 6, 7],
        }
    )
    sheet = SheetData(frame=frame, header_row=3, workbook="assets.xlsx", sheet="Equipment")
    result = transform_sheet(sheet, source)

    assert result.rows_read == 4
    assert len(result.records) == 1
    assert result.records[0]["asset_tag"] == "EQ-1"
    assert result.records[0]["name"] == "Pump updated"
    assert result.records[0]["status"] == "in_service"

    reasons = {(row.source_row, row.reason) for row in result.rejected}
    assert (4, "duplicate_superseded") in reasons
    assert (6, "validation_failed") in reasons
    assert (7, "validation_failed") in reasons


def test_deduplicate_keeps_last_record() -> None:
    source = _asset_source()
    records = [
        {"asset_tag": "EQ-1", "name": "First"},
        {"asset_tag": "EQ-2", "name": "Only"},
        {"asset_tag": "EQ-1", "name": "Last"},
    ]
    kept, superseded = deduplicate(records, source)
    assert [row["name"] for row in kept] == ["Only", "Last"]
    assert [row["name"] for row in superseded] == ["First"]
