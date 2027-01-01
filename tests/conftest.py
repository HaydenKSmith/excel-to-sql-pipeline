"""Shared fixtures for pipeline tests."""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook

from excel_to_sql.config import load_config


@pytest.fixture
def project_root() -> Path:
    return Path(__file__).resolve().parents[1]


@pytest.fixture
def default_config_path(project_root: Path) -> Path:
    return project_root / "config" / "pipeline.yaml"


@pytest.fixture
def generated_workbooks(project_root: Path, tmp_path: Path) -> Path:
    """Write a fresh copy of the messy workbooks into a temporary directory."""
    import sys

    sys.path.insert(0, str(project_root / "scripts"))
    from generate_workbooks import write_workbooks

    output_dir = tmp_path / "workbooks"
    write_workbooks(output_dir)
    return output_dir


def write_workbook(path: Path, sheets: dict[str, list[list[object]]]) -> Path:
    """Write a workbook from raw row lists, including any title rows."""
    workbook = Workbook()
    first = True
    for sheet_name, rows in sheets.items():
        sheet = workbook.active if first else workbook.create_sheet(sheet_name)
        sheet.title = sheet_name
        first = False
        for row in rows:
            sheet.append(row)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


@pytest.fixture
def load_default_config(default_config_path: Path):
    return load_config(default_config_path)
