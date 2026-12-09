"""Retest chosen OPEX lines of this month's report (default: CBL Marketing and Media).

The consolidated workbook is captured again (one capture covers every line);
individual workbooks are captured again only for the chosen lines. Every
other line keeps its individual values. The previous report is kept as
OPEX_Actuals_Validation_YYYY-MM_before_retest_<timestamp>.xlsx.

Example:
    python -m scripts.retest_opex_lines --period 2026-10-31 ^
        --aliv-fs "F:\\...\\October 2026.xlsx" ^
        --cbl-fs "\\\\cbl-adam\\...\\1 - CBL Standalone Financials 10.31.26.xlsx" ^
        --tableau "C:\\...\\Cable Bahamas Group_Consolidated Actuals _Finance Reviews.twb"
"""

import argparse
from datetime import date
from pathlib import Path

from automations.actuals.opex_validation_service import rerun_failed_opex_rows
from automations.actuals.validation_output_folders import (
    create_validation_output_folders,
    find_actuals_validation_results_folder,
)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--period", required=True, help="Closed month end, YYYY-MM-DD")
    parser.add_argument("--aliv-fs", required=True)
    parser.add_argument("--cbl-fs", required=True)
    parser.add_argument("--tableau", required=True, help="Consolidated OPEX .twb")
    parser.add_argument(
        "--line", action="append", metavar="COMPANY:LINE",
        help='Line to retest, e.g. "CBL:Marketing" (repeatable). '
             "Default: CBL Marketing and CBL Media.",
    )
    args = parser.parse_args()

    for label, path in (("ALIV statement", args.aliv_fs), ("CBL statement", args.cbl_fs),
                        ("Consolidated workbook", args.tableau)):
        if not Path(path).is_file():
            parser.error(f"{label} not found: {path}")

    lines = {"ALIV": [], "CBL": []}
    for item in args.line or ["CBL:Marketing", "CBL:Media"]:
        company, _, line = item.partition(":")
        company = company.strip().upper()
        if company not in lines or not line.strip():
            parser.error(f'Expected COMPANY:LINE with ALIV or CBL, got "{item}"')
        lines[company].append(line.strip())

    period = date.fromisoformat(args.period)
    output_paths = create_validation_output_folders(
        base_output_folder=Path(find_actuals_validation_results_folder()),
        closed_period=period,
    )
    print(f"Retesting: {lines}", flush=True)
    result = rerun_failed_opex_rows(
        aliv_fs_path=args.aliv_fs,
        cbl_fs_path=args.cbl_fs,
        output_paths=output_paths,
        closed_period=period,
        tableau_workbook_path=args.tableau,
        lines=lines,
    )
    print()
    print("Report          :", result["validation_workbook"])
    print("Previous report :", result["previous_report"])
    print("Retested lines  :", result["retested_lines"])
    print("Individual      :", result["individual_actuals"].get("status"))
    print("Overall status  :", result["overall_status"])


if __name__ == "__main__":
    main()
