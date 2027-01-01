# Excel to SQL Pipeline

A small, repeatable pipeline that reads messy Excel workbooks, maps inconsistent columns onto a defined schema, validates each row, and upserts the accepted records into a relational database.

![Before and after: a messy equipment register workbook, the loaded assets table, and the rejected-rows report](docs/images/before-after.png)

## Quick start on Windows

Python 3.10 or later is required ([python.org](https://www.python.org/downloads/)).

Double-click `run.bat` in the repository folder. It creates a virtual environment in `.venv`, installs the package, regenerates the sample workbooks, creates the database, and loads the workbooks.

When it finishes, open `data\equipment.db` (for example in a SQLite browser) and `reports\rejected_rows.csv`.

The rest of this README describes the project in detail, including manual setup for Windows, Linux and macOS.

The default store is SQLite. The same code writes to PostgreSQL when the database URL is changed. Re-running the load updates existing keys instead of inserting duplicates, and every run writes a rejected-rows report for anything that could not be loaded.

## The problem

Equipment and maintenance records often live in several workbooks rather than in one system. Typical symptoms:

- The same field is labelled differently from file to file (`Asset Tag`, `Equipment ID`, `Tag #`).
- Title rows and blank lines sit above the real headers.
- Dates, serial numbers, and yes/no flags are stored as mixed types.
- Status values are typed by hand (`In Service`, `in-service`, `Active`).
- The same asset or work order appears more than once.
- Some rows are incomplete, or they point at a site or asset that does not exist.

Copying those sheets into a master spreadsheet does not create a reliable record. Filters drift, duplicates accumulate, and nobody can say which file is current.

## Before and after

**Before.** Records are kept in separate workbooks. People copy rows between files, paste over older values, and answer questions by scanning sheets. There is no single source of truth, and a second person repeating the same tidy-up will not necessarily produce the same result.

**After.** One command reads the workbooks named in the config, normalises headers and values, rejects rows that fail validation, and upserts the rest into SQLite (or PostgreSQL). The database is the record that queries run against. Running the command again after the workbooks change refreshes that record without creating a second copy of each key.

## Approach

The pipeline is driven by `config/pipeline.yaml`. Each source names a workbook, a sheet, a target table, a natural key, and the canonical columns. Column entries list the header aliases the reader should accept, the expected type, whether the value is required, and optional allowed values.

For each source, in config order:

1. **Read** the sheet with pandas and openpyxl. The header row is found by matching aliases, so a title banner above the table is ignored.
2. **Map** matching headers onto canonical column names and drop unused columns.
3. **Normalise** values: trim strings, coerce numbers, dates, and booleans, and map status or work-type synonyms onto the allowed set.
4. **Validate** required fields, types, allowed values, and foreign keys against tables already loaded in this run (or already present in the database).
5. **De-duplicate** on the natural key, keeping the last row in the sheet.
6. **Upsert** accepted rows with SQLAlchemy (`INSERT ... ON CONFLICT DO UPDATE` on SQLite and PostgreSQL).
7. **Report** rejected and superseded rows to `reports/rejected_rows.csv`, with a short `reports/load_summary.json`.

Sources are ordered so that locations load before assets, and assets load before maintenance events. A later workbook can refresh the same asset tags; the upsert keeps one row per tag.

`schema/schema.sql` documents the SQLite layout. The pipeline creates equivalent tables from the config through SQLAlchemy, which is what makes a PostgreSQL URL work without a second loader.

## Project layout

```
.
├── config/pipeline.yaml          # Column aliases, types, keys, load order
├── schema/schema.sql             # SQLite schema for the equipment tables
├── src/excel_to_sql/             # Pipeline package
│   ├── cli.py                    # Command-line interface
│   ├── config.py                 # YAML loading and validation
│   ├── reader.py                 # Workbook and header-row handling
│   ├── transform.py              # Mapping, coercion, validation, de-duplication
│   ├── schema.py                 # SQLAlchemy metadata built from the config
│   ├── loader.py                 # Table creation and upsert
│   ├── report.py                 # Rejected-rows and summary files
│   └── pipeline.py               # End-to-end load
├── scripts/generate_workbooks.py # Builds the messy workbooks
├── sample_data/workbooks/        # Generated .xlsx files used by the default config
├── tests/                        # pytest suite
├── data/                         # Default SQLite file is written here
├── reports/                      # Rejected-rows report and load summary
├── .github/workflows/tests.yml   # CI: install, generate workbooks, run tests
├── pyproject.toml
└── README.md
```

## Requirements

- Python 3.10 or later
- The packages listed in `requirements.txt` (pandas, openpyxl, SQLAlchemy, PyYAML)

## Install

From the repository root:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -e ".[dev]"
```

On Windows, activate the environment with `.venv\Scripts\activate`.

## Generate the workbooks

The repository includes a generator that writes three deliberately inconsistent workbooks:

```bash
python scripts/generate_workbooks.py
```

That command writes:

| File | Sheets | Role |
| --- | --- | --- |
| `sample_data/workbooks/facilities_register.xlsx` | `Sites`, `Equipment` | Locations and the main asset list |
| `sample_data/workbooks/equipment_refresh.xlsx` | `Assets` | Later extract with different headers; updates one asset and adds another |
| `sample_data/workbooks/workshop_log.xlsx` | `Work Orders` | Maintenance events |

The generated files include title rows, mixed date formats, duplicate keys, missing required fields, invalid statuses, and foreign keys that do not resolve. Those rows are expected to appear in the rejected-rows report.

## Run

Create the tables and load the workbooks:

```bash
python -m excel_to_sql init
python -m excel_to_sql load
```

After an editable install, the same commands are available as `excel-to-sql init` and `excel-to-sql load`.

Useful flags:

```bash
python -m excel_to_sql load --dry-run
python -m excel_to_sql load --input-dir sample_data/workbooks --report-dir reports
python -m excel_to_sql load --database-url sqlite:///data/equipment.db
```

`--dry-run` validates the workbooks and writes the reports without changing the database.

A successful load prints one line per source, then totals. The default database file is `data/equipment.db`.

## Inspect the result

Open the database with the SQLite shell:

```bash
sqlite3 data/equipment.db
```

Or run a query directly:

```bash
sqlite3 data/equipment.db "SELECT asset_tag, name, status FROM assets ORDER BY asset_tag;"
```

Rejected rows from the latest run are in `reports/rejected_rows.csv`. Each line records the source, sheet, spreadsheet row number, reason, and detail.

## Example SQL queries

Assets that are not in service, with their site:

```sql
SELECT a.asset_tag, a.name, a.status, l.name AS location
FROM assets AS a
LEFT JOIN locations AS l ON l.location_code = a.location_code
WHERE a.status <> 'in_service'
ORDER BY a.status, a.asset_tag;
```

Instruments that require calibration:

```sql
SELECT asset_tag, name, location_code, serial_number
FROM assets
WHERE requires_calibration = 1
ORDER BY asset_tag;
```

Maintenance hours by asset:

```sql
SELECT a.asset_tag, a.name, COUNT(m.work_order_id) AS jobs, ROUND(SUM(m.hours), 2) AS hours
FROM assets AS a
JOIN maintenance_events AS m ON m.asset_tag = a.asset_tag
GROUP BY a.asset_tag, a.name
ORDER BY hours DESC;
```

Work done in a date range:

```sql
SELECT work_order_id, asset_tag, performed_on, maintenance_type, technician, hours
FROM maintenance_events
WHERE performed_on BETWEEN '2025-03-01' AND '2025-04-30'
ORDER BY performed_on, work_order_id;
```

Asset counts by site and status:

```sql
SELECT l.name AS location, a.status, COUNT(*) AS asset_count
FROM assets AS a
JOIN locations AS l ON l.location_code = a.location_code
GROUP BY l.name, a.status
ORDER BY l.name, a.status;
```

## Configuration

`config/pipeline.yaml` is the place to adapt the pipeline to another set of workbooks.

- `database.url` — SQLAlchemy URL. The default is `sqlite:///data/equipment.db`.
- `paths.input_dir` / `paths.report_dir` — workbook and report directories.
- `reader.header_search_rows` — how many leading rows to scan when looking for headers.
- `sources` — load order. Each source sets `workbook`, `sheet`, `table`, `key`, `columns`, and optional `foreign_keys`.

A column definition looks like this:

```yaml
status:
  aliases: ["Status", "State"]
  type: string
  required: true
  allowed: [in_service, out_of_service, spare, retired]
  value_aliases:
    "in service": in_service
    active: in_service
```

Supported types are `string`, `integer`, `number`, `date`, and `boolean`. Date parsing accepts ISO dates, several day/month and month/day forms, Excel serial numbers, and native Excel date cells.

## Rejected rows and re-runs

A row is kept out of the database when:

- a required field is empty
- a value cannot be coerced to the configured type
- a value is outside the allowed set
- a foreign key does not match a loaded parent row
- an earlier row in the same sheet used the same key (the later row is kept)

The report is overwritten on every run, so it always describes the latest load.

Re-runs are idempotent for the data tables: the same workbooks produce the same keys and values. `load_runs` is an append-only log of executions, so a second successful run adds a log row and leaves `locations`, `assets`, and `maintenance_events` unchanged in size.

## PostgreSQL

Install the optional driver and point the URL at PostgreSQL:

```bash
python -m pip install -e ".[postgres]"
python -m excel_to_sql load --database-url postgresql+psycopg://user:password@localhost:5432/equipment
```

Table creation and upsert use SQLAlchemy dialect support for PostgreSQL. Other database URLs are not supported by the upsert path.

## Tests

```bash
python scripts/generate_workbooks.py
pytest
```

The suite covers config loading, header detection, type coercion, validation, de-duplication, upsert, the command-line interface, a full load of the generated workbooks, and a second run that must leave table counts unchanged.

GitHub Actions runs the same steps on push and pull request (see `.github/workflows/tests.yml`).

## Related projects

- [excel-to-powerbi](https://github.com/HaydenKSmith/excel-to-powerbi): Clean a messy Excel operations workbook with Power Query and build a star-schema Power BI dashboard.
- [excel-report-automation](https://github.com/HaydenKSmith/excel-report-automation): Consolidate weekly site timesheets from several Excel workbooks into one validated master workbook.
- [pdf-table-extractor](https://github.com/HaydenKSmith/pdf-table-extractor): Extract line-item tables from digital and scanned PDF invoices into Excel.

## Licence

MIT. See [LICENSE](LICENSE).
