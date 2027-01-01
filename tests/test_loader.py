"""Tests for upsert behaviour."""

from pathlib import Path

from sqlalchemy import MetaData, create_engine, text

from excel_to_sql.config import load_config
from excel_to_sql.loader import create_db_engine, prepare_database, upsert_records
from excel_to_sql.schema import build_metadata


def test_upsert_updates_existing_key(default_config_path: Path, tmp_path: Path) -> None:
    config = load_config(default_config_path)
    engine = create_db_engine(f"sqlite:///{tmp_path / 'equipment.db'}")
    metadata: MetaData = build_metadata(config)
    prepare_database(engine, metadata)

    locations = metadata.tables["locations"]
    upsert_records(
        engine,
        locations,
        [{"location_code": "WH-01", "name": "Main Workshop", "building": "A", "floor": "G"}],
        ("location_code",),
    )
    upsert_records(
        engine,
        locations,
        [{"location_code": "WH-01", "name": "Main Workshop Bay", "building": "A", "floor": "G"}],
        ("location_code",),
    )

    with engine.connect() as connection:
        rows = connection.execute(text("SELECT location_code, name FROM locations")).all()
    engine.dispose()

    assert rows == [("WH-01", "Main Workshop Bay")]
