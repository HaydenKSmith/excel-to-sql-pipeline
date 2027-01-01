"""Tests for YAML configuration loading."""

from pathlib import Path

import pytest

from excel_to_sql.config import ConfigError, load_config, normalise_header


def test_normalise_header_ignores_case_and_punctuation() -> None:
    assert normalise_header("Asset Tag") == "assettag"
    assert normalise_header("ASSET_TAG") == "assettag"
    assert normalise_header("Tag #") == "tag"


def test_load_default_config(default_config_path: Path) -> None:
    config = load_config(default_config_path)
    assert config.database_url.startswith("sqlite:///")
    assert [source.id for source in config.sources] == [
        "locations",
        "assets_register",
        "assets_refresh",
        "maintenance",
    ]
    assets = config.sources[1]
    assert assets.column("asset_tag").required is True
    assert "in service" in (assets.column("status").value_aliases or {})


def test_missing_config_file(tmp_path: Path) -> None:
    with pytest.raises(ConfigError, match="not found"):
        load_config(tmp_path / "missing.yaml")


def test_invalid_column_type(tmp_path: Path) -> None:
    path = tmp_path / "bad.yaml"
    path.write_text(
        """
database:
  url: sqlite:///tmp.db
sources:
  - id: items
    table: items
    workbook: items.xlsx
    sheet: Sheet1
    key: [item_id]
    columns:
      item_id:
        type: money
        required: true
""",
        encoding="utf-8",
    )
    with pytest.raises(ConfigError, match="unsupported type"):
        load_config(path)
