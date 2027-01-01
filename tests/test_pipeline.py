"""End-to-end tests for loading, rejection reports, and idempotent re-runs."""

from pathlib import Path

from sqlalchemy import create_engine, inspect, text

from excel_to_sql.pipeline import run_pipeline


def _count(database_url: str, table: str) -> int:
    engine = create_engine(database_url)
    with engine.connect() as connection:
        value = connection.execute(text(f"SELECT COUNT(*) FROM {table}")).scalar_one()
    engine.dispose()
    return int(value)


def _fetch(database_url: str, sql: str):
    engine = create_engine(database_url)
    with engine.connect() as connection:
        rows = connection.execute(text(sql)).mappings().all()
    engine.dispose()
    return rows


def test_pipeline_loads_generated_workbooks(
    default_config_path: Path,
    generated_workbooks: Path,
    tmp_path: Path,
) -> None:
    database_url = f"sqlite:///{tmp_path / 'equipment.db'}"
    report_dir = tmp_path / "reports"

    result = run_pipeline(
        default_config_path,
        input_dir=generated_workbooks,
        database_url=database_url,
        report_dir=report_dir,
    )

    assert result.rows_loaded > 0
    assert result.rows_rejected > 0
    assert _count(database_url, "locations") == 5
    assert _count(database_url, "assets") == 16
    assert _count(database_url, "maintenance_events") == 10

    van = _fetch(database_url, "SELECT status FROM assets WHERE asset_tag = 'EQ-1006'")
    assert van[0]["status"] == "in_service"

    camera = _fetch(database_url, "SELECT name FROM assets WHERE asset_tag = 'EQ-1015'")
    assert camera[0]["name"] == "Thermal camera"

    rejected = (report_dir / "rejected_rows.csv").read_text(encoding="utf-8")
    assert "validation_failed" in rejected
    assert "duplicate_superseded" in rejected
    assert "foreign_key_missing" in rejected
    assert (report_dir / "load_summary.json").is_file()


def test_rerun_is_idempotent(
    default_config_path: Path,
    generated_workbooks: Path,
    tmp_path: Path,
) -> None:
    database_url = f"sqlite:///{tmp_path / 'equipment.db'}"
    report_dir = tmp_path / "reports"
    kwargs = dict(
        config_path=default_config_path,
        input_dir=generated_workbooks,
        database_url=database_url,
        report_dir=report_dir,
    )

    first = run_pipeline(**kwargs)
    counts_after_first = {
        table: _count(database_url, table)
        for table in ("locations", "assets", "maintenance_events")
    }

    second = run_pipeline(**kwargs)
    counts_after_second = {
        table: _count(database_url, table)
        for table in ("locations", "assets", "maintenance_events")
    }

    assert counts_after_first == counts_after_second
    assert first.rows_loaded == second.rows_loaded
    assert _count(database_url, "load_runs") == 2


def test_dry_run_writes_reports_without_creating_data_rows(
    default_config_path: Path,
    generated_workbooks: Path,
    tmp_path: Path,
) -> None:
    database_url = f"sqlite:///{tmp_path / 'equipment.db'}"
    report_dir = tmp_path / "reports"

    result = run_pipeline(
        default_config_path,
        input_dir=generated_workbooks,
        database_url=database_url,
        report_dir=report_dir,
        dry_run=True,
    )

    assert result.dry_run is True
    assert result.rows_loaded > 0
    assert (report_dir / "rejected_rows.csv").is_file()

    engine = create_engine(database_url)
    inspector = inspect(engine)
    assert not inspector.has_table("assets")
    engine.dispose()
