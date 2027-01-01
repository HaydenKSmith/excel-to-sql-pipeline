-- Equipment and maintenance records.
-- SQLite dialect. The pipeline creates equivalent tables through SQLAlchemy,
-- so the same layout can be applied to PostgreSQL by changing the database URL.

PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS locations (
    location_code TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    building TEXT,
    floor TEXT
);

CREATE TABLE IF NOT EXISTS assets (
    asset_tag TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    category TEXT,
    location_code TEXT,
    status TEXT NOT NULL,
    serial_number TEXT,
    manufacturer TEXT,
    model TEXT,
    acquired_on DATE,
    requires_calibration INTEGER,
    FOREIGN KEY (location_code) REFERENCES locations (location_code)
);

CREATE TABLE IF NOT EXISTS maintenance_events (
    work_order_id TEXT PRIMARY KEY,
    asset_tag TEXT NOT NULL,
    performed_on DATE NOT NULL,
    maintenance_type TEXT,
    technician TEXT,
    hours REAL,
    notes TEXT,
    FOREIGN KEY (asset_tag) REFERENCES assets (asset_tag)
);

-- One row per pipeline execution. Table contents stay stable across re-runs;
-- this log is the history of those runs.
CREATE TABLE IF NOT EXISTS load_runs (
    run_id INTEGER PRIMARY KEY AUTOINCREMENT,
    started_at TEXT NOT NULL,
    finished_at TEXT,
    database_url TEXT,
    dry_run INTEGER NOT NULL DEFAULT 0,
    rows_read INTEGER,
    rows_loaded INTEGER,
    rows_rejected INTEGER,
    status TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_assets_location ON assets (location_code);
CREATE INDEX IF NOT EXISTS idx_assets_status ON assets (status);
CREATE INDEX IF NOT EXISTS idx_maintenance_asset ON maintenance_events (asset_tag);
CREATE INDEX IF NOT EXISTS idx_maintenance_date ON maintenance_events (performed_on);
