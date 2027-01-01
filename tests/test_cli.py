"""Tests for the command-line interface."""

from pathlib import Path

from excel_to_sql.cli import main


def test_cli_load_success(
    default_config_path: Path,
    generated_workbooks: Path,
    tmp_path: Path,
    capsys,
) -> None:
    exit_code = main(
        [
            "load",
            "--config",
            str(default_config_path),
            "--input-dir",
            str(generated_workbooks),
            "--database-url",
            f"sqlite:///{tmp_path / 'equipment.db'}",
            "--report-dir",
            str(tmp_path / "reports"),
        ]
    )
    captured = capsys.readouterr()
    assert exit_code == 0
    assert "Load finished" in captured.out
    assert "Totals:" in captured.out


def test_cli_reports_missing_config(tmp_path: Path, capsys) -> None:
    exit_code = main(["load", "--config", str(tmp_path / "missing.yaml")])
    captured = capsys.readouterr()
    assert exit_code == 1
    assert "error:" in captured.err
