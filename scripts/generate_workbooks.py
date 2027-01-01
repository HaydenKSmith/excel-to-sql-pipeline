#!/usr/bin/env python3
"""Write the messy equipment workbooks used by the pipeline.

The files are intentionally inconsistent: title rows sit above the headers,
column names differ between workbooks, types are mixed, and some rows are
duplicated or incomplete. Re-running this script overwrites the workbooks
in ``sample_data/workbooks``.
"""

from __future__ import annotations

import argparse
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

DEFAULT_OUTPUT = Path("sample_data/workbooks")


def main(argv: list[str] | None = None) -> int:
    """Generate the workbooks and print the output directory."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=DEFAULT_OUTPUT,
        help="Directory that will receive the generated workbooks.",
    )
    args = parser.parse_args(argv)
    write_workbooks(args.output_dir)
    print(f"Wrote workbooks to {args.output_dir.resolve()}")
    return 0


def write_workbooks(output_dir: Path) -> None:
    """Create the three workbooks that the default config expects."""
    output_dir.mkdir(parents=True, exist_ok=True)
    _write_facilities_register(output_dir / "facilities_register.xlsx")
    _write_equipment_refresh(output_dir / "equipment_refresh.xlsx")
    _write_workshop_log(output_dir / "workshop_log.xlsx")


def _write_facilities_register(path: Path) -> None:
    workbook = Workbook()

    sites = workbook.active
    sites.title = "Sites"
    _write_banner(sites, "Facilities register — sites", "Exported from the workshop folder")
    sites.append(["Site Code", "Site Name", "Building", "Floor", "Notes"])
    site_rows = [
        ["WH-01", "Main Workshop", "Building A", "Ground", "Primary bench space"],
        ["YD-02", "North Yard", "Outdoor", None, "Covered parking and stores"],
        ["LB-03", "Calibration Lab", "Building B", 1, "Temperature controlled"],
        ["VH-04", "Vehicle Bay", "Building C", "Ground", None],
        ["ST-05", "Spare Store", "Building A", 1, None],
        [None, None, None, None, None],
        ["WH-01", "Main Workshop", "Building A", "Ground", "Duplicate of the first site row"],
        ["XX-99", None, "Building D", "2", "Missing site name"],
    ]
    for row in site_rows:
        sites.append(row)

    equipment = workbook.create_sheet("Equipment")
    _write_banner(equipment, "Equipment list", "Headers do not match the refresh workbook")
    equipment.append(
        [
            "Asset Tag",
            "Description",
            "Category",
            "Site",
            "Status",
            "Serial No",
            "Manufacturer",
            "Model",
            "Acquired",
            "Needs Calibration",
            "Extra Notes",
        ]
    )
    equipment_rows = [
        ["EQ-1001", "Coolant pump", "pump", "WH-01", "In Service", 44120, "Northline", "CP-4", date(2019, 4, 12), "No", ""],
        ["EQ-1002", "Workshop compressor", "HVAC", "WH-01", "in-service", "NL-8821", "Northline", "AC-20", "12/06/2018", "no", ""],
        ["EQ-1003", "Centre lathe", "machine", "WH-01", "Active", "LT-1902", "Helios", "HL-3", datetime(2016, 9, 1), "N", ""],
        ["EQ-1004", "Bench multimeter", "instrument", "LB-03", "IN SERVICE", "MM-7741", "Fieldkit", "FK-87", "2017-11-03", "Yes", "Annual check"],
        ["EQ-1005", "Yard forklift", "vehicle", "YD-02", "In Service", "FL-2201", "Haulwell", "H25", "03/02/2020", "No", ""],
        ["EQ-1006", "Service van", "vehicle", "VH-04", "out of service", "VN-1188", "Haulwell", "Transit", "21/08/2015", "No", "Gearbox"],
        ["EQ-1007", "Spare motor", "spare", "ST-05", "Spare", "SM-0091", "Northline", "M-4", "2014-01-20", "No", ""],
        ["EQ-1008", "Old pillar drill", "tool", "WH-01", "Retired", "PD-3301", "Helios", "D-12", "2009-05-18", "No", ""],
        ["EQ-1009", "Torque wrench", "tool", "LB-03", "standby", "TW-5510", "Fieldkit", "TW-200", "07/07/2021", "Y", ""],
        ["EQ-1010", "Yard generator", "power", "YD-02", "In Service", "GN-6402", "Voltspan", "G-60", date(2022, 3, 15), "No", ""],
        ["EQ-1011", "Oscilloscope", "instrument", "LB-03", "in service", "OS-2188", "Fieldkit", "OS-100", "2019-10-09", True, ""],
        ["EQ-1012", "Pallet truck", "vehicle", "YD-02", "In Service", "PT-7720", "Haulwell", "PT-2", "11/11/2018", "No", ""],
        ["EQ-1013", "Bench grinder", "tool", "WH-01", "In Service", 88012, "Helios", "BG-6", "2013-02-28", "No", ""],
        ["EQ-1014", "Pressure gauge", "instrument", "LB-03", "In Service", "PG-4419", "Fieldkit", "PG-10", "04/04/2020", "yes", ""],
        ["EQ-1016", "Bench power supply", "instrument", "WH-01", "out of service", "PS-6104", "Voltspan", "PS-30", "2018-07-11", "No", "Awaiting parts"],
        [None, None, None, None, None, None, None, None, None, None, None],
        ["EQ-1001", "Coolant pump", "pump", "WH-01", "In Service", 44120, "Northline", "CP-4", date(2019, 4, 12), "No", "Duplicate tag"],
        [None, "Unlabelled hoist", "tool", "WH-01", "In Service", "HS-1", "Helios", "H-1", "2020-01-01", "No", "Missing tag"],
        ["EQ-1090", None, "tool", "WH-01", "In Service", "XX-2", "Helios", "X-2", "2020-01-01", "No", "Missing name"],
        ["EQ-1091", "Unknown status pump", "pump", "WH-01", "broken", "XX-3", "Northline", "CP-1", "2020-01-01", "No", ""],
        ["EQ-1092", "Bad date gauge", "instrument", "LB-03", "In Service", "XX-4", "Fieldkit", "PG-2", "not a date", "Yes", ""],
        ["EQ-1093", "Orphan press", "machine", "ZZ-99", "In Service", "XX-5", "Helios", "P-9", "2021-06-01", "No", "Unknown site"],
    ]
    for row in equipment_rows:
        equipment.append(row)

    workbook.save(path)


def _write_equipment_refresh(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Assets"
    _write_banner(sheet, "Equipment refresh", "Later extract with different column names")
    sheet.append(
        [
            "Equipment ID",
            "Equipment",
            "Class",
            "Loc",
            "State",
            "S/N",
            "Make",
            "Model No",
            "In Service Date",
            "Calibrate",
        ]
    )
    rows = [
        # Updates the van after the workshop repair.
        ["EQ-1006", "Service van", "vehicle", "VH-04", "In Service", "VN-1188", "Haulwell", "Transit", "21/08/2015", "No"],
        ["EQ-1015", "Thermal camera", "instrument", "LB-03", "In Service", "TC-3001", "Fieldkit", "TC-8", "2024-02-19", "Yes"],
        ["EQ-1015", "Thermal camera", "instrument", "LB-03", "active", "TC-3001", "Fieldkit", "TC-8", "2024-02-19", "Yes"],
        ["EQ-1094", "Refresh row without status", "tool", "WH-01", None, "XX-6", "Helios", "X-6", "2023-01-01", "No"],
    ]
    for row in rows:
        sheet.append(row)
    workbook.save(path)


def _write_workshop_log(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Work Orders"
    _write_banner(sheet, "Workshop log", "Work orders for the current year")
    sheet.append(["WO Number", "Asset", "Date", "Type", "Technician", "Hours", "Notes"])
    rows = [
        ["WO-5001", "EQ-1001", "12/03/2025", "inspection", "A. Cole", 1.5, "Seal check"],
        ["WO-5002", "EQ-1002", date(2025, 3, 18), "PM", "R. Singh", "2", "Filter change"],
        ["WO-5003", "EQ-1004", "2025-03-22", "calibrate", "M. Okonkwo", 2.5, "Within tolerance"],
        ["WO-5004", "EQ-1005", "01/04/2025", "repair", "A. Cole", 4, "Hydraulic hose"],
        ["WO-5005", "EQ-1006", "15/04/2025", "breakdown", "J. Hart", 6.5, "Gearbox rebuild"],
        ["WO-5006", "EQ-1009", datetime(2025, 4, 20), "calibration", "M. Okonkwo", 1, "Passed"],
        ["WO-5007", "EQ-1010", "28/04/2025", "preventive maintenance", "R. Singh", 3, "Load test"],
        ["WO-5008", "EQ-1011", "2025-05-02", "Inspect", "M. Okonkwo", 1.25, "Probe check"],
        ["WO-5009", "EQ-1014", "09/05/2025", "calibration", "M. Okonkwo", 0.75, "Adjusted zero"],
        ["WO-5010", "EQ-1003", "16/05/2025", "inspection", "A. Cole", 2, "Ways cleaned"],
        [None, None, None, None, None, None, None],
        ["WO-5001", "EQ-1001", "12/03/2025", "inspection", "A. Cole", 1.5, "Duplicate work order"],
        ["WO-5090", "EQ-9999", "20/05/2025", "repair", "J. Hart", 2, "Unknown asset"],
        ["WO-5091", "EQ-1001", "not a date", "inspection", "A. Cole", 1, "Bad date"],
        ["WO-5092", "EQ-1002", "21/05/2025", "repair", "R. Singh", "two", "Hours not numeric"],
        [None, "EQ-1003", "22/05/2025", "inspection", "A. Cole", 1, "Missing work order id"],
    ]
    for row in rows:
        sheet.append(row)
    workbook.save(path)


def _write_banner(sheet: Worksheet, title: str, subtitle: str) -> None:
    sheet.append([title])
    sheet.append([subtitle])
    sheet.append([])


if __name__ == "__main__":
    raise SystemExit(main())
