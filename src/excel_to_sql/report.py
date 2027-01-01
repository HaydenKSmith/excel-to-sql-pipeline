"""Write the rejected-rows report and a short load summary."""

from __future__ import annotations

import csv
import json
from pathlib import Path
from typing import Any

from excel_to_sql.transform import RejectedRow

REJECTED_FIELDNAMES = (
    "source_id",
    "workbook",
    "sheet",
    "source_row",
    "table",
    "key_value",
    "reason",
    "detail",
)


def write_reports(
    report_dir: Path,
    rejected: list[RejectedRow],
    summary: dict[str, Any],
) -> tuple[Path, Path]:
    """Write ``rejected_rows.csv`` and ``load_summary.json``.

    Both files are replaced on every run so the report always describes
    the latest load.
    """
    report_dir.mkdir(parents=True, exist_ok=True)
    rejected_path = report_dir / "rejected_rows.csv"
    summary_path = report_dir / "load_summary.json"

    with rejected_path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=REJECTED_FIELDNAMES)
        writer.writeheader()
        for row in rejected:
            writer.writerow(
                {
                    "source_id": row.source_id,
                    "workbook": row.workbook,
                    "sheet": row.sheet,
                    "source_row": row.source_row,
                    "table": row.table,
                    "key_value": row.key_value,
                    "reason": row.reason,
                    "detail": row.detail,
                }
            )

    with summary_path.open("w", encoding="utf-8") as handle:
        json.dump(summary, handle, indent=2, default=str)
        handle.write("\n")

    return rejected_path, summary_path
