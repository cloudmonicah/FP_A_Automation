from __future__ import annotations
from shared.friendly_errors import PlainLanguageError, explain

from pathlib import Path
from typing import Any
from copy import copy
from datetime import datetime
import calendar
import os
import re
import shutil
import zipfile

from openpyxl import load_workbook
from openpyxl.styles import Border, Side
from openpyxl.utils import get_column_letter

# ============================================================
# MONTH / FISCAL CONFIGURATION
# ============================================================

MONTH_ABBR = {
    1: "Jan",
    2: "Feb",
    3: "Mar",
    4: "Apr",
    5: "May",
    6: "Jun",
    7: "Jul",
    8: "Aug",
    9: "Sep",
    10: "Oct",
    11: "Nov",
    12: "Dec",
}

FISCAL_MONTH_ORDER = {
    7: 1,
    8: 2,
    9: 3,
    10: 4,
    11: 5,
    12: 6,
    1: 7,
    2: 8,
    3: 9,
    4: 10,
    5: 11,
    6: 12,
}

MONTH_NUMBER_BY_ABBR = {
    abbreviation.lower(): month_number
    for month_number, abbreviation in MONTH_ABBR.items()
}


# ============================================================
# GENERAL HELPERS
# ============================================================


# openpyxl can only open these; .xls and .xlsb files have to be resaved first.
EDITABLE_SUFFIXES = {".xlsx", ".xlsm"}


def open_workbook_for_edit(workbook_path: str | Path):
    """Open a workbook to change it, keeping the macros of a .xlsm file."""
    workbook_path = Path(workbook_path)
    if workbook_path.suffix.lower() not in EDITABLE_SUFFIXES:
        raise PlainLanguageError(
            f'"{workbook_path.name}" is an {workbook_path.suffix} file, which the app '
            "can't update. Open it in Excel, save it as .xlsx (or .xlsm if it has "
            "macros), then run again."
        )
    return load_workbook(
        workbook_path,
        data_only=False,
        keep_vba=workbook_path.suffix.lower() == ".xlsm",
    )


def close_workbook(workbook) -> None:
    """Close a workbook, including the macro file a .xlsm keeps open.

    openpyxl leaves that file open after close(); on Windows the open file
    then stops the workbook from being moved or replaced.
    """
    try:
        workbook.close()
    finally:
        archive = getattr(workbook, "vba_archive", None)
        if archive is not None:
            archive.close()


def chart_count(workbook_path: str | Path) -> int:
    """Charts in the file. openpyxl drops charts when it saves a workbook."""
    try:
        with zipfile.ZipFile(workbook_path) as archive:
            return sum(
                1
                for name in archive.namelist()
                if name.startswith("xl/charts/chart") and name.endswith(".xml")
            )
    except (zipfile.BadZipFile, OSError):
        return 0


def normalize_text(value: Any) -> str:
    return str(value or "").strip().lower()


def is_formula(value: Any) -> bool:
    return isinstance(value, str) and value.startswith("=")


def get_previous_month(forecast_month: int) -> int:
    if forecast_month == 1:
        return 12

    return forecast_month - 1


# ============================================================
# FORECAST FILE DISCOVERY
# ============================================================


def parse_forecast_filename(
    file_path: Path,
    fiscal_year: str,
) -> dict | None:
    """
    Parse a forecast workbook filename.

    Example:
        FY27 OPEX Human Resources_Sep Forecast.xlsx
    """

    if file_path.name.startswith("~$"):
        return None

    if file_path.suffix.lower() not in {
        ".xlsx",
        ".xlsm",
        ".xls",
        ".xlsb",
    }:
        return None

    if not file_path.name.upper().startswith(fiscal_year.upper()):
        return None

    pattern = re.compile(
        r"^(?P<family>.+)_"
        r"(?P<month>"
        r"Jan|Feb|Mar|Apr|May|Jun|"
        r"Jul|Aug|Sep|Oct|Nov|Dec"
        r") Forecast$",
        re.IGNORECASE,
    )

    match = pattern.match(file_path.stem)

    if not match:
        return None

    family = match.group("family").strip()
    month_abbr = match.group("month").title()
    month_number = MONTH_NUMBER_BY_ABBR[month_abbr.lower()]

    return {
        "file": file_path,
        "family": family,
        "month": month_number,
        "month_abbr": month_abbr,
    }


def find_previous_month_forecast_workbooks(
    source_folder: str | Path,
    fiscal_year: str,
    forecast_month: int,
) -> tuple[list[dict], list[dict]]:
    """
    Find each family's workbook for the month just before the target month.

    Only that month is used. A family with no file for that month gets no new
    workbook (it is not rebuilt from an older month); those families are
    returned as the second list so they can be reported.

    Returns (workbooks to copy, families with no previous-month file).
    """

    source_path = Path(source_folder)

    if not source_path.exists():
        raise FileNotFoundError(f"Forecast source folder not found: {source_path}")

    if forecast_month not in MONTH_ABBR:
        raise ValueError("Forecast month must be between 1 and 12.")

    if forecast_month == 7:
        raise ValueError(
            "July is the initial fiscal-year forecast month. "
            "Use Initial Forecast Month Setup to create July."
        )

    target_fiscal_position = FISCAL_MONTH_ORDER[forecast_month]
    previous_month = get_previous_month(forecast_month)

    previous: dict[str, dict] = {}
    older: dict[str, dict] = {}

    for file_path in source_path.glob("*.xls*"):

        parsed = parse_forecast_filename(
            file_path=file_path,
            fiscal_year=fiscal_year,
        )

        if parsed is None:
            continue

        file_fiscal_position = FISCAL_MONTH_ORDER[parsed["month"]]

        # Never use the target month or a later fiscal month.
        if file_fiscal_position >= target_fiscal_position:
            continue

        family = parsed["family"]

        if parsed["month"] == previous_month:
            previous[family] = parsed
            continue

        latest = older.get(family)
        if latest is None or file_fiscal_position > FISCAL_MONTH_ORDER[latest["month"]]:
            older[family] = parsed

    if not previous:
        raise FileNotFoundError(
            f"No valid {fiscal_year} forecast workbooks "
            f"were found for "
            f"{MONTH_ABBR[previous_month]} in "
            f"{source_path}"
        )

    workbooks = sorted(previous.values(), key=lambda item: item["family"].lower())

    not_created = sorted(
        (
            {
                "family": family,
                "latest_month": info["month_abbr"],
                "latest_file": info["file"].name,
            }
            for family, info in older.items()
            if family not in previous
        ),
        key=lambda item: item["family"].lower(),
    )

    return workbooks, not_created


# ============================================================
# EXCEL HEADER HELPERS
# ============================================================


def find_header(
    worksheet,
    names: set[str],
    max_rows: int = 200,
) -> tuple[int | None, int | None]:
    """Find the first cell whose text is one of ``names``.

    Only the top ``max_rows`` rows are searched: headers sit near the top, and
    sheets with formatting down to row 1,048,576 would otherwise take minutes.
    """

    for row_index, row in enumerate(
        worksheet.iter_rows(
            min_row=1,
            max_row=min(worksheet.max_row, max_rows),
            values_only=True,
        ),
        start=1,
    ):
        for column_index, value in enumerate(row, start=1):
            if normalize_text(value) in names:
                return row_index, column_index

    return None, None


# ============================================================
# FORECAST TYPE
# ============================================================


def forecast_type_for(fiscal_year: str, forecast_month: int, forecast_year: int) -> str:
    """The Forecast Type a month's run uses: the selected month itself.

    October 2026 -> "FY27 Forecast_102026"; January 2027 -> "FY27 Forecast_012027".
    Forecast Start is separate (an editable date) and does not change this.
    """
    return f"{fiscal_year} Forecast_{forecast_month:02d}{forecast_year}"


def shift_table_ranges(ws, at_row: int, delta: int) -> None:
    """Keep Excel Tables and the sheet's filter in step with added/removed rows.

    openpyxl moves cells when rows are inserted or deleted but leaves Table and
    AutoFilter ranges where they were. delta > 0: that many rows were inserted
    at at_row. delta < 0: that many rows were deleted starting at at_row.
    """
    from openpyxl.utils.cell import range_boundaries

    def shifted(ref: str | None) -> str | None:
        if not ref:
            return ref
        min_col, min_row, max_col, max_row = range_boundaries(ref)
        if delta > 0:
            if min_row >= at_row:
                min_row, max_row = min_row + delta, max_row + delta
            elif at_row <= max_row + 1:
                max_row += delta
        else:
            count = -delta
            last_deleted = at_row + count - 1
            if min_row > last_deleted:
                min_row, max_row = min_row - count, max_row - count
            elif max_row >= at_row:
                # Rows of the range that survive: those above and below the cut.
                survivors = max(0, at_row - min_row) + max(0, max_row - last_deleted)
                min_row = min(min_row, at_row)
                max_row = min_row + max(survivors, 1) - 1
        return f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}"

    if not delta:
        return
    for table in ws.tables.values():
        table.ref = shifted(table.ref)
        if table.autoFilter is not None and table.autoFilter.ref:
            table.autoFilter.ref = table.ref
    if ws.auto_filter.ref:
        ws.auto_filter.ref = shifted(ws.auto_filter.ref)


def _lenient_structure(ws, header_row: int, forecast_column: int) -> dict:
    """The heading row's Forecast Type, account, month and total columns,
    without requiring all twelve months (used only to blank a tab)."""
    headers = {}
    month_cols = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(header_row, col).value
        key = _s4norm(value)
        if key:
            headers.setdefault(key, col)
        month = _s4_month(value)
        if month is not None and month not in month_cols:
            month_cols[month] = col
    desc_cols = {}
    for field, aliases in EXCEL_ALIASES.items():
        for header, col in headers.items():
            if header in aliases:
                desc_cols[field] = col
                break
    total_col = next((col for h, col in headers.items() if h in {"grand total", "total"}), None)
    return {
        "header_row": header_row,
        "forecast_type_column": forecast_column,
        "descriptive_columns": desc_cols,
        "month_columns": month_cols,
        "grand_total_column": total_col,
    }


def blank_forecast_sheet(ws, forecast_type: str) -> dict:
    """
    Turn one forecast tab into an empty template for the new month.

    Kept: everything above and including the heading row, one blank line with
    the new Forecast Type in its Forecast Type column and its formulas (the
    row's Grand Total), and the total row with its SUM formulas, re-pointed at
    that blank line. Every other line is removed, and Tables and filters are
    shrunk to match. Step 4 later pastes Tableau's lines over the blank line
    and the totals follow them.

    Returns {"blanked": bool, "reason": str, "lines_removed": int}.
    """

    header_row, forecast_column = find_header(ws, {"forecast type"})
    if header_row is None or forecast_column is None:
        return {"blanked": False, "reason": "Forecast Type not found", "lines_removed": 0}

    try:
        structure = _s4_structure(ws)
    except PlainLanguageError:
        # Not the full Jul-Jun layout: still blank it, using whatever month and
        # total columns the heading row has.
        structure = _lenient_structure(ws, header_row, forecast_column)

    first, last, total_row = _detail_range(ws, structure)
    if last < first:
        # No lines under the headings: nothing to clear.
        last = first - 1

    month_cols = structure["month_columns"]
    gt_col = structure["grand_total_column"]
    ft_col = structure["forecast_type_column"]
    full_year = len(month_cols) == 12

    # The blank line keeps the first line's formulas (taken from the first line
    # that has a Grand Total formula, so the row total survives even when the
    # first line was typed over).
    template_row = first
    for row in range(first, last + 1):
        if gt_col and is_formula(ws.cell(row, gt_col).value):
            template_row = row
            break
    from openpyxl.formula.translate import Translator

    kept_formulas = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(template_row, col).value
        if is_formula(value) and col not in month_cols.values():
            origin = f"{get_column_letter(col)}{template_row}"
            target = f"{get_column_letter(col)}{first}"
            kept_formulas[col] = Translator(value, origin=origin).translate_formula(target)

    # Merged cells inside the lines would break when the rows go.
    for merged in list(ws.merged_cells.ranges):
        if merged.max_row > first and merged.min_row <= max(last, first):
            ws.unmerge_cells(str(merged))

    removed = max(0, last - first)
    if removed:
        ws.delete_rows(first + 1, amount=removed)
        shift_table_ranges(ws, first + 1, -removed)
        if total_row is not None:
            total_row -= removed

    # The blank line: Forecast Type, the row's formulas, nothing else.
    for col in range(1, ws.max_column + 1):
        ws.cell(first, col).value = kept_formulas.get(col)
    ws.cell(first, ft_col).value = forecast_type
    if gt_col and full_year and not is_formula(ws.cell(first, gt_col).value):
        refs = [f"{get_column_letter(month_cols[m])}{first}" for m in FISCAL_MONTH_ORDER]
        ws.cell(first, gt_col).value = "=SUM(" + ",".join(refs) + ")"

    # The total row: column totals pointed at the blank line.
    if total_row is not None:
        for col in (*month_cols.values(), *([gt_col] if gt_col else [])):
            letter = get_column_letter(col)
            ws.cell(total_row, col).value = f"=SUM({letter}{first}:{letter}{first})"

    return {"blanked": True, "reason": "", "lines_removed": removed}


def prepare_blank_forecast_workbook(
    workbook_path: str | Path,
    target_fiscal_year: str,
    forecast_month: int,
    forecast_year: int,
) -> dict:
    """
    Make a copied forecast workbook an empty template for the selected month.

    Every tab with a Forecast Type heading is blanked (see blank_forecast_sheet):
    headings, one blank line with the new Forecast Type, and the row and column
    total formulas are kept; last month's lines are removed. Tabs without a
    Forecast Type heading are left as they are and listed in skipped_sheets.

    Returns the counts plus "kept_formulas": the formulas the saved file should
    hold, so the caller can check they came through the save.
    """

    workbook_path = Path(workbook_path)
    workbook = open_workbook_for_edit(workbook_path)
    forecast_type_value = forecast_type_for(target_fiscal_year, forecast_month, forecast_year)

    worksheets_updated = 0
    lines_removed = 0
    skipped_sheets: list[str] = []
    kept_formulas: dict[str, dict[str, str]] = {}

    try:
        for worksheet in workbook.worksheets:
            result = blank_forecast_sheet(worksheet, forecast_type_value)
            if result["blanked"]:
                worksheets_updated += 1
                lines_removed += result["lines_removed"]
            else:
                skipped_sheets.append(f"{worksheet.title}: {result['reason']}")

            kept_formulas[worksheet.title] = {
                cell.coordinate: cell.value
                for row in worksheet.iter_rows()
                for cell in row
                if is_formula(cell.value)
            }

        workbook.save(workbook_path)

    finally:
        close_workbook(workbook)

    return {
        "worksheets_updated": worksheets_updated,
        # One Forecast Type cell per blanked tab.
        "forecast_values_updated": worksheets_updated,
        "lines_removed": lines_removed,
        "forecast_type": forecast_type_value,
        "skipped_sheets": skipped_sheets,
        "kept_formulas": kept_formulas,
    }


# ============================================================
# FORMULA AUDIT
# ============================================================


def get_formula_cells(
    workbook_path: str | Path,
) -> dict[str, dict[str, str]]:
    """
    Capture all formulas in a workbook without modifying it.
    """

    workbook_path = Path(workbook_path)

    workbook = open_workbook_for_edit(workbook_path)

    formulas: dict[str, dict[str, str]] = {}

    try:

        for worksheet in workbook.worksheets:

            sheet_formulas: dict[str, str] = {}

            for row in worksheet.iter_rows():

                for cell in row:

                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        sheet_formulas[cell.coordinate] = cell.value

            formulas[worksheet.title] = sheet_formulas

    finally:
        close_workbook(workbook)

    return formulas


def count_formulas(
    formula_map: dict[str, dict[str, str]],
) -> int:

    return sum(len(sheet_formulas) for sheet_formulas in formula_map.values())


def compare_formula_preservation(
    source_formulas: dict[str, dict[str, str]],
    destination_formulas: dict[str, dict[str, str]],
) -> dict:

    missing_formulas = []
    changed_formulas = []

    for sheet_name, formulas in source_formulas.items():

        destination_sheet = destination_formulas.get(
            sheet_name,
            {},
        )

        for coordinate, source_formula in formulas.items():

            destination_formula = destination_sheet.get(coordinate)

            if destination_formula is None:

                missing_formulas.append(
                    {
                        "sheet": sheet_name,
                        "cell": coordinate,
                        "formula": source_formula,
                    }
                )

                continue

            if destination_formula != source_formula:

                changed_formulas.append(
                    {
                        "sheet": sheet_name,
                        "cell": coordinate,
                        "before": source_formula,
                        "after": destination_formula,
                    }
                )

    return {
        "source_formula_count": count_formulas(source_formulas),
        "destination_formula_count": count_formulas(destination_formulas),
        "missing_formula_count": len(missing_formulas),
        "changed_formula_count": len(changed_formulas),
        "missing_formulas": missing_formulas,
        "changed_formulas": changed_formulas,
        "formulas_preserved": not missing_formulas and not changed_formulas,
    }


# ============================================================
# CREATE MONTHLY FORECAST WORKBOOKS
# ============================================================


class ForecastFilesExistError(PlainLanguageError, FileExistsError):
    """Existing Files = cancel and some of the month's files already exist."""


def create_forecast_refresh(
    source_folder: str | Path,
    output_folder: str | Path,
    fiscal_year: str,
    forecast_month: int,
    forecast_year: int,
    overwrite_mode: str = "skip",
) -> dict:
    """
    Create the next month's forecast workbooks.

    Process:
        1. Find each family's workbook for the previous month (only that
           month; a family without one gets no new workbook).
        2. Copy it to the output folder, renamed for the selected month.
        3. Blank every tab: keep headings, one line with the new Forecast
           Type, and the row/column total formulas; remove last month's lines.
        4. Verify the kept formulas are in the saved file.
    """

    source_path = Path(source_folder)
    output_path = Path(output_folder)

    if not source_path.exists():
        raise FileNotFoundError(f"Forecast source folder not found: " f"{source_path}")

    if forecast_month not in MONTH_ABBR:
        raise ValueError("Forecast month must be between 1 and 12.")

    if overwrite_mode not in {
        "skip",
        "replace",
        "cancel",
    }:
        raise ValueError("overwrite_mode must be " "'skip', 'replace', or 'cancel'.")

    output_path.mkdir(
        parents=True,
        exist_ok=True,
    )

    previous_month = get_previous_month(forecast_month)

    expected_source_month_abbr = MONTH_ABBR[previous_month]

    target_month_abbr = MONTH_ABBR[forecast_month]

    selected_workbooks, not_created = find_previous_month_forecast_workbooks(
        source_folder=source_path,
        fiscal_year=fiscal_year,
        forecast_month=forecast_month,
    )

    # "cancel" means: change nothing if any of this month's files already
    # exist. Check them all before copying the first one.
    if overwrite_mode == "cancel":
        existing = [
            output_path / f"{info['family']}_{target_month_abbr} Forecast{info['file'].suffix}"
            for info in selected_workbooks
        ]
        existing = [path.name for path in existing if path.exists()]
        if existing:
            shown = "\n".join(f"  - {name}" for name in existing[:10])
            more = f"\n  ...and {len(existing) - 10} more" if len(existing) > 10 else ""
            raise ForecastFilesExistError(
                f"{len(existing)} of this month's forecast files already exist in "
                f"the output folder, so nothing was created (Existing Files = "
                f'"cancel"):\n\n{shown}{more}\n\nChoose "skip" to keep them or '
                '"replace" to recreate them.'
            )

    created: list[Path] = []
    skipped: list[Path] = []
    failed: list[dict[str, str]] = []

    formula_audits: list[dict] = []
    sources_used: list[dict] = []
    warnings: list[dict] = []

    worksheets_updated = 0
    forecast_values_updated = 0

    for workbook_info in selected_workbooks:

        source_file: Path = workbook_info["file"]
        family = workbook_info["family"]
        source_month_abbr = workbook_info["month_abbr"]

        new_filename = (
            f"{family}_" f"{target_month_abbr} Forecast" f"{source_file.suffix}"
        )

        destination = output_path / new_filename

        # Each workbook is built in a temporary file next to its final name and
        # only moved into place once it is complete. A failure part-way through
        # leaves no half-made file behind (which "skip" would later keep), and
        # "replace" keeps last run's file until the new one is ready.
        building = destination.with_name(f"~building {destination.name}")

        try:

            if destination.exists() and overwrite_mode == "skip":

                skipped.append(destination)

                sources_used.append(
                    {
                        "family": family,
                        "source_file": source_file,
                        "source_month": source_month_abbr,
                        "destination": destination,
                        "status": "skipped",
                    }
                )

                continue

            # ----------------------------------------------
            # Count charts before copying.
            # ----------------------------------------------

            source_charts = chart_count(source_file)

            # ----------------------------------------------
            # Build the new monthly workbook.
            # ----------------------------------------------

            shutil.copy2(source_file, building)

            result = prepare_blank_forecast_workbook(
                workbook_path=building,
                target_fiscal_year=fiscal_year,
                forecast_month=forecast_month,
                forecast_year=forecast_year,
            )

            # ----------------------------------------------
            # Confirm the kept formulas (row and column
            # totals, and any other formulas on the blank
            # line) are in the saved file.
            # ----------------------------------------------

            destination_formulas = get_formula_cells(building)

            formula_audit = compare_formula_preservation(
                source_formulas=result["kept_formulas"],
                destination_formulas=destination_formulas,
            )
            charts_lost = source_charts - chart_count(building)
            print(
                f"Formula check {destination.name}: "
                f"{formula_audit['source_formula_count']} before, "
                f"{formula_audit['destination_formula_count']} after, "
                f"{formula_audit['missing_formula_count']} missing, "
                f"{formula_audit['changed_formula_count']} changed",
                flush=True,
            )
            for item in (formula_audit["missing_formulas"] + formula_audit["changed_formulas"])[:20]:
                print(f"  {item['sheet']}!{item['cell']}: {item}", flush=True)

            # ----------------------------------------------
            # Put it in place. Fails (and keeps the old file)
            # if the destination is open in Excel.
            # ----------------------------------------------

            try:
                os.replace(building, destination)
            except PermissionError as exc:
                raise PlainLanguageError(
                    f'"{destination.name}" is open (in Excel or another program), so it '
                    "could not be replaced. Close it and run again."
                ) from exc

            formula_audits.append(
                {
                    "file": destination.name,
                    "source_file": source_file.name,
                    "source_month": source_month_abbr,
                    "target_month": target_month_abbr,
                    "charts_lost": max(charts_lost, 0),
                    **formula_audit,
                }
            )

            problems = []
            if not formula_audit["formulas_preserved"]:
                problems.append(
                    f"{formula_audit['missing_formula_count'] + formula_audit['changed_formula_count']} "
                    "formula(s) are missing or changed"
                )
            if charts_lost > 0:
                problems.append(f"{charts_lost} chart(s) were not kept")
            if result["forecast_values_updated"] == 0:
                problems.append("no Forecast Type cells were found to update")
            if problems:
                warnings.append({"file": destination.name, "problems": problems})

            worksheets_updated += result["worksheets_updated"]

            forecast_values_updated += result["forecast_values_updated"]

            created.append(destination)

            sources_used.append(
                {
                    "family": family,
                    "source_file": source_file,
                    "source_month": source_month_abbr,
                    "destination": destination,
                    "status": "created",
                }
            )

        except Exception as exc:

            failed.append(
                {
                    "file": source_file.name,
                    "path": str(source_file),
                    "error": explain(exc),
                }
            )

        finally:
            try:
                building.unlink(missing_ok=True)
            except OSError:
                pass

    return {
        "files_created": len(created),
        "files_skipped": len(skipped),
        "files_failed": len(failed),
        "unique_workbooks_found": len(selected_workbooks),
        "worksheets_updated": worksheets_updated,
        "forecast_values_updated": forecast_values_updated,
        "expected_source_month": expected_source_month_abbr,
        "target_month": target_month_abbr,
        "output_folder": str(output_path),
        "created_files": created,
        "skipped_files": skipped,
        "failures": failed,
        "sources_used": sources_used,
        # Families with no file for the previous month: no new workbook made.
        "not_created": not_created,
        "warnings": warnings,
        "formula_audits": formula_audits,
    }


# ============================================================
# STAGE 4 - POPULATE / FINALIZE FORECAST FROM TABLEAU
# ============================================================

TABLEAU_ALIASES = {
    "business_code": {"gl business code", "bus code name", "business code", "bus code"},
    "company": {"company", "company name", "entity"},
    "fs_category": {"gl fs category", "fs category", "financial statement category"},
    "account_mapping": {"gl account mapping", "account mapping", "gl mapping"},
    "sub_segment": {
        "gl sub segment code",
        "gl sub segment",
        "sub segment code",
        "sub segment",
        "account",
        "account code",
        "gl account",
    },
    "description": {
        "gl sub account description",
        "gl sub account desc",
        "sub account description",
        "sub account desc",
        "account description",
        "description",
    },
}

EXCEL_ALIASES = TABLEAU_ALIASES


def _s4norm(value: Any) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip().lower())


def _s4number(value: Any):
    if value is None or isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value
    text = str(value).strip()
    if not text:
        return None
    n = text.replace(",", "").replace("$", "")
    if n.startswith("(") and n.endswith(")"):
        n = "-" + n[1:-1]
    try:
        x = float(n)
        return int(x) if x.is_integer() else x
    except ValueError:
        return text


def _s4_tableau_value(row: dict, field: str):
    aliases = TABLEAU_ALIASES[field]
    for header, value in row.items():
        if _s4norm(header) in aliases:
            return value
    return None


def _s4_detail_rows(rows: list[dict]) -> list[dict]:
    result = []
    for row in rows:
        business = _s4norm(_s4_tableau_value(row, "business_code"))
        segment = _s4norm(_s4_tableau_value(row, "sub_segment"))
        desc = _s4norm(_s4_tableau_value(row, "description"))
        if business == "grand total" or desc == "grand total":
            continue
        if segment == "total" and desc == "total":
            continue
        if any(v not in (None, "") for v in row.values()):
            result.append(row)
    return result


def _s4_month(value: Any) -> int | None:
    if isinstance(value, datetime):
        return value.month
    if hasattr(value, "month") and isinstance(getattr(value, "month"), int):
        return int(value.month)
    text = str(value or "").strip()
    if not text or text.startswith("="):
        return None
    low = text.lower()
    for month in range(1, 13):
        if re.search(rf"\b{calendar.month_name[month].lower()}\b", low):
            return month
        if re.search(rf"\b{calendar.month_abbr[month].lower()}\b", low):
            return month
    return None


def _s4_tableau_months(rows: list[dict]) -> dict[int, Any]:
    if not rows:
        raise RuntimeError("No Tableau detail rows supplied.")
    lookup = {}
    for header in rows[0].keys():
        month = _s4_month(header)
        if month is None:
            continue
        if month in lookup:
            raise RuntimeError(f"Duplicate Tableau month: {MONTH_ABBR[month]}")
        lookup[month] = header
    if not lookup:
        raise RuntimeError("No Tableau fiscal month columns were found.")
    missing = [MONTH_ABBR[m] for m in FISCAL_MONTH_ORDER if m not in lookup]
    if missing:
        print(
            "[PARTIAL MONTHS] Missing from Tableau: "
            + ", ".join(missing)
            + ". Excel values for those months will be blank."
        )
    return lookup


def _s4_structure(ws) -> dict:
    header_row, forecast_col = find_header(ws, {"forecast type"})
    if header_row is None or forecast_col is None:
        raise PlainLanguageError(
            f'The "{ws.title}" tab has no "Forecast Type" column heading in its top rows, '
            "so the app can't find where the data starts. Check the tab's heading row."
        )

    headers = {}
    for col in range(1, ws.max_column + 1):
        key = _s4norm(ws.cell(header_row, col).value)
        if key:
            headers[key] = col

    month_cols = {}
    for col in range(1, ws.max_column + 1):
        month = _s4_month(ws.cell(header_row, col).value)
        if month is not None and month not in month_cols:
            month_cols[month] = col

    # Old workbooks may have Jul as a date/value and Aug-Jun as =EDATE formulas.
    if len(month_cols) < 12:
        july_col = month_cols.get(7)
        if july_col is None:
            for col in range(1, ws.max_column + 1):
                if _s4norm(ws.cell(header_row, col).value).startswith("jul"):
                    july_col = col
                    break
        if july_col is not None and july_col + 11 <= ws.max_column:
            month_cols = {
                month: july_col + offset
                for offset, month in enumerate(FISCAL_MONTH_ORDER)
            }

    missing = [MONTH_ABBR[m] for m in FISCAL_MONTH_ORDER if m not in month_cols]
    if missing:
        raise PlainLanguageError(
            f'The "{ws.title}" tab is missing month columns for {", ".join(missing)}. '
            "It needs one column for each month, July to June, in the heading row."
        )

    desc_cols = {}
    for field, aliases in EXCEL_ALIASES.items():
        for header, col in headers.items():
            if header in aliases:
                desc_cols[field] = col
                break

    total_col = None
    for header, col in headers.items():
        if header in {"grand total", "total"}:
            total_col = col
            break
    if total_col is None:
        raise PlainLanguageError(
            f'The "{ws.title}" tab has no "Grand Total" column heading. Add it back '
            "(next to June) and run again."
        )

    return {
        "header_row": header_row,
        "forecast_type_column": forecast_col,
        "descriptive_columns": desc_cols,
        "month_columns": month_cols,
        "grand_total_column": total_col,
    }


def _s4_forecast_type(ws, structure):
    col = structure["forecast_type_column"]
    for row in range(structure["header_row"] + 1, ws.max_row + 1):
        value = ws.cell(row, col).value
        if value not in (None, ""):
            return value
    raise RuntimeError(f'Forecast Type value not found in "{ws.title}".')


def _s4_current_detail(ws, structure):
    first = structure["header_row"] + 1
    col = structure["forecast_type_column"]
    last = first - 1
    for row in range(first, ws.max_row + 1):
        if ws.cell(row, col).value not in (None, ""):
            last = row
    return first, last


def _s4_copy_style(source, target):
    target.font = copy(source.font)
    target.fill = copy(source.fill)
    target.border = copy(source.border)
    target.alignment = copy(source.alignment)
    target.number_format = source.number_format
    target.protection = copy(source.protection)


def _s4_write_real_dates(ws, structure, fiscal_year: str):
    match = re.search(r"(\d{2,4})", str(fiscal_year))
    if not match:
        raise ValueError(f"Invalid fiscal year: {fiscal_year}")
    fy = int(match.group(1))
    if fy < 100:
        fy += 2000
    start_year = fy - 1

    expected = []
    for month in FISCAL_MONTH_ORDER:
        year = start_year if month >= 7 else fy
        value = datetime(year, month, 1)
        cell = ws.cell(structure["header_row"], structure["month_columns"][month])
        cell.value = value  # REAL Excel date; never =EDATE(...)
        cell.number_format = "mmm-yy"
        expected.append(value)
    return expected


def _s4_total_border(ws, row: int, first_col: int, last_col: int):
    top = Side(style="medium")
    bottom = Side(style="double")
    for col in range(first_col, last_col + 1):
        cell = ws.cell(row, col)
        old = cell.border
        cell.border = Border(
            left=old.left,
            right=old.right,
            top=top,
            bottom=bottom,
            diagonal=old.diagonal,
            diagonal_direction=old.diagonal_direction,
            diagonalUp=old.diagonalUp,
            diagonalDown=old.diagonalDown,
            outline=old.outline,
            vertical=old.vertical,
            horizontal=old.horizontal,
        )


def _s4_finalize(ws, structure, fiscal_year: str, last_detail_row: int) -> int:
    _s4_write_real_dates(ws, structure, fiscal_year)

    first = structure["header_row"] + 1
    total_row = last_detail_row + 1
    month_cols = structure["month_columns"]
    gt_col = structure["grand_total_column"]

    # No literal "Grand Total" label.
    for col in {
        structure["forecast_type_column"],
        *structure["descriptive_columns"].values(),
    }:
        ws.cell(total_row, col).value = None

    # Detail Grand Total formulas.
    for row in range(first, last_detail_row + 1):
        refs = [f"{get_column_letter(month_cols[m])}{row}" for m in FISCAL_MONTH_ORDER]
        ws.cell(row, gt_col).value = "=SUM(" + ",".join(refs) + ")"

    # Bottom monthly totals.
    for month in FISCAL_MONTH_ORDER:
        col = month_cols[month]
        letter = get_column_letter(col)
        ws.cell(total_row, col).value = (
            f"=SUM({letter}{first}:{letter}{last_detail_row})"
        )

    # Bottom overall total.
    gt_letter = get_column_letter(gt_col)
    ws.cell(total_row, gt_col).value = (
        f"=SUM({gt_letter}{first}:{gt_letter}{last_detail_row})"
    )

    all_cols = [
        structure["forecast_type_column"],
        gt_col,
        *structure["descriptive_columns"].values(),
        *month_cols.values(),
    ]
    _s4_total_border(ws, total_row, min(all_cols), max(all_cols))
    return total_row


# Sheet in the Tableau audit workbook that lists, for every Tableau tab, the
# (possibly shortened) audit sheet its rows were saved to.
AUDIT_INDEX_SHEET = "_Tableau Tab Index"


def _audit_index(wb) -> dict[str, str] | None:
    """{normalized full Tableau tab name: audit sheet title}, or None for an
    older audit workbook written before the index existed."""
    if AUDIT_INDEX_SHEET not in wb.sheetnames:
        return None
    index = {}
    for row in list(wb[AUDIT_INDEX_SHEET].iter_rows(values_only=True))[1:]:
        if row and row[0] and len(row) > 1 and row[1]:
            index[_s4norm(row[0])] = str(row[1])
    return index


def read_tableau_audit_sheet(
    audit_workbook_path: str | Path,
    tableau_worksheet_name: str,
) -> list[dict]:

    wb = load_workbook(
        audit_workbook_path,
        read_only=True,
        data_only=False,
    )

    try:
        index = _audit_index(wb)
        wanted = _s4norm(tableau_worksheet_name)

        # ----------------------------------------------------
        # 0. The audit workbook's index names the exact sheet.
        #    When it exists it is the only answer: never fall
        #    back to guessing from shortened (31-char) titles,
        #    which pasted ENGINEERING bandwidth rows into the
        #    ALIV BUSINESS workbook.
        # ----------------------------------------------------
        if index is not None:
            title = index.get(wanted)
            if not title or title not in wb.sheetnames:
                raise RuntimeError(
                    f'Audit sheet "{tableau_worksheet_name}" not found in the '
                    f"Tableau extract. Extracted tabs: {sorted(index)}"
                )
            ws = wb[title]

        # ----------------------------------------------------
        # 1. Exact match (older audit workbooks)
        # ----------------------------------------------------
        elif tableau_worksheet_name in wb.sheetnames:
            ws = wb[tableau_worksheet_name]

        else:
            # ------------------------------------------------
            # 2. Normalized exact match
            # ------------------------------------------------
            matches = [s for s in wb.worksheets if _s4norm(s.title) == wanted]

            if len(matches) == 1:
                ws = matches[0]

            else:
                # --------------------------------------------
                # 3. Excel audit tabs are limited to 31 chars.
                #    Stage 3 therefore truncates long Tableau
                #    worksheet names when writing the audit.
                #
                #    Match the beginning of the original
                #    Tableau worksheet name to the stored
                #    audit-sheet title.
                # --------------------------------------------
                prefix_matches = []

                for sheet in wb.worksheets:
                    sheet_norm = _s4norm(sheet.title)

                    if wanted.startswith(sheet_norm) or sheet_norm.startswith(wanted):
                        prefix_matches.append(sheet)

                # A shortened title that was suffixed _2, _3... on save means
                # another tab shared it, so the prefix match alone can't tell
                # which tab is which. Stop rather than paste the wrong rows.
                collided = len(prefix_matches) == 1 and any(
                    re.fullmatch(
                        re.escape(prefix_matches[0].title[: 31 - len(m.group(0))]) + r"_\d+",
                        s.title,
                    )
                    for s in wb.worksheets
                    if (m := re.search(r"_\d+$", s.title))
                )
                if collided:
                    raise RuntimeError(
                        f'Audit sheet "{tableau_worksheet_name}" can\'t be told apart from '
                        f'another Tableau tab that starts the same way ("{prefix_matches[0].title}"). '
                        "Run Step 2 again so the extract is saved with its tab index."
                    )

                if len(prefix_matches) == 1:
                    ws = prefix_matches[0]

                else:
                    # ----------------------------------------
                    # 4. Handle duplicate truncated names.
                    #
                    #    Excel audit creation may suffix
                    #    collisions with _2, _3, etc.
                    #    Remove that suffix and compare again.
                    # ----------------------------------------
                    collision_matches = []

                    for sheet in wb.worksheets:
                        base_title = re.sub(
                            r"_\d+$",
                            "",
                            sheet.title,
                        )

                        base_norm = _s4norm(base_title)

                        if wanted.startswith(base_norm):
                            collision_matches.append(sheet)

                    if len(collision_matches) == 1:
                        ws = collision_matches[0]

                    elif len(collision_matches) > 1:
                        raise RuntimeError(
                            f'Audit sheet "{tableau_worksheet_name}" '
                            f"matches multiple truncated audit sheets: "
                            f"{[s.title for s in collision_matches]}"
                        )

                    else:
                        raise RuntimeError(
                            f'Audit sheet "{tableau_worksheet_name}" '
                            f"not found. Available: {wb.sheetnames}"
                        )

        values = list(ws.iter_rows(values_only=True))

        if not values:
            raise RuntimeError(f'Audit sheet "{ws.title}" is empty.')

        headers = list(values[0])
        rows = []

        for values_row in values[1:]:
            row = {
                header: value
                for header, value in zip(
                    headers,
                    values_row,
                )
                if header not in (None, "")
            }

            if any(value not in (None, "") for value in row.values()):
                rows.append(row)

        return rows

    finally:
        wb.close()


_MONTH_HEADER_FORMATS = ("%b-%y", "%B %Y", "%b %Y", "%b %y", "%Y-%m", "%m/%d/%Y")


def _tableau_month_columns(rows: list[dict], fiscal_year: str) -> dict[int, Any]:
    """{month: Tableau column} for the month columns the Tableau tab shows.

    Headers such as "Jul-26" are matched by month and year, so a column from
    another fiscal year is never pasted into this one.
    """
    match = re.search(r"(\d{2,4})", str(fiscal_year))
    if not match:
        raise ValueError(f"Invalid fiscal year: {fiscal_year}")
    end = int(match.group(1))
    end = end + 2000 if end < 100 else end

    found = {}
    for header in rows[0].keys():
        text = " ".join(str(header or "").split())
        year = month = None
        for fmt in _MONTH_HEADER_FORMATS:
            try:
                parsed = datetime.strptime(text, fmt)
            except ValueError:
                continue
            year, month = parsed.year, parsed.month
            break
        if month is None:
            month = _s4_month(text)
        if month is None:
            continue
        if year is not None and year != (end - 1 if month >= 7 else end):
            continue  # another fiscal year
        if month in found:
            raise RuntimeError(f"Duplicate Tableau month: {MONTH_ABBR[month]}")
        found[month] = header
    return found


def _row_key(ws, row: int, key_cols: list[int]) -> tuple:
    """Which account a line is, from the account columns Tableau fills."""
    return tuple(_s4norm(ws.cell(row, col).value) for col in key_cols)


def _account_key_columns(structure: dict, pasted_cols) -> list[int]:
    """Business code, company, sub segment and description - those Tableau fills."""
    cols = structure["descriptive_columns"]
    return [
        cols[field]
        for field in ("business_code", "company", "sub_segment", "description")
        if field in cols and cols[field] in set(pasted_cols)
    ]


def _detail_range(ws, structure: dict) -> tuple[int, int, int | None]:
    """(first line, last line, total row) of the sheet's data block.

    A line is a row with a Forecast Type or any account detail (some lines have
    a blank Forecast Type). The total row is the next row with a SUM formula in
    a month column; it may sit a row or two below the last line.
    """
    first = structure["header_row"] + 1
    marker_cols = {structure["forecast_type_column"], *structure["descriptive_columns"].values()}
    month_cols = list(structure["month_columns"].values())
    last = first - 1
    total_row = None
    for row in range(first, ws.max_row + 1):
        markers = [ws.cell(row, col).value for col in marker_cols]
        sums = any(
            isinstance(ws.cell(row, col).value, str) and ws.cell(row, col).value.upper().startswith("=SUM(")
            for col in month_cols
        )
        # A total row may carry a "Total" label (HR's template does): SUMs in
        # the months and no other text means it is the total, not a line.
        labelled_total = sums and all(
            value in (None, "") or _s4norm(value) in {"total", "grand total"} for value in markers
        ) and any(_s4norm(value) in {"total", "grand total"} for value in markers)
        if labelled_total:
            if total_row is None:
                total_row = row
            continue
        if any(value not in (None, "") for value in markers):
            last = row
            total_row = None
            continue
        if total_row is None and any(
            isinstance(ws.cell(row, col).value, str) and ws.cell(row, col).value.upper().startswith("=SUM(")
            for col in month_cols
        ):
            total_row = row
    if total_row is not None and total_row - last > 3:
        total_row = None  # too far below to be this block's total
    return first, last, total_row


def _number_format_for_amounts(ws, structure: dict, first: int, last: int) -> str:
    """The sheet's usual (non-date) number format for month amounts."""
    from collections import Counter
    from openpyxl.styles.numbers import is_date_format

    counts = Counter(
        ws.cell(row, col).number_format
        for row in range(first, last + 1)
        for col in structure["month_columns"].values()
        if not is_date_format(ws.cell(row, col).number_format)
        and ws.cell(row, col).number_format != "General"
    )
    return counts.most_common(1)[0][0] if counts else "#,##0"


def populate_forecast_sheet_from_tableau_rows(
    workbook_path: str | Path,
    excel_sheet_name: str,
    tableau_rows: list[dict],
    fiscal_year: str,
) -> dict:
    """Paste one consolidated Tableau tab into its forecast sheet.

    Like copy and paste: Tableau's lines replace the sheet's lines, row for
    row, in the columns Tableau has (month columns by month and year, other
    columns by header name). Nothing is calculated, and every formula stays a
    formula:

    * months Tableau doesn't show are left blank; the months it shows go to
      their matching month columns;
    * Revenue workbooks get the opposite sign of Tableau on the line values
      only; the total row stays a plain SUM of the lines;
    * columns Tableau doesn't show keep their formulas on existing rows, and
      added rows get the formulas of the row above, filled down;
    * typed-in columns Tableau doesn't have (e.g. Comments) stay with their
      account, wherever that account lands;
    * amounts formatted as dates get the sheet's usual number format;
    * the header row is left alone, and the total row's SUMs are re-pointed
      at the new lines.
    """
    from openpyxl.formula.translate import Translator
    from openpyxl.styles.numbers import is_date_format

    workbook_path = Path(workbook_path)
    wb = open_workbook_for_edit(workbook_path)

    try:
        if excel_sheet_name in wb.sheetnames:
            ws = wb[excel_sheet_name]
        else:
            wanted = re.sub(r"[^a-z0-9]+", "", excel_sheet_name.lower())
            matches = [
                s
                for s in wb.worksheets
                if re.sub(r"[^a-z0-9]+", "", s.title.lower()) == wanted
            ]
            if len(matches) != 1:
                raise PlainLanguageError(
                    f'"{workbook_path.name.removeprefix("~updating ")}" has no tab called '
                    f'"{excel_sheet_name}" (its tabs are {", ".join(wb.sheetnames)}). The tab may '
                    "have been renamed; the mapping must use the tab's exact name."
                )
            ws = matches[0]

        structure = _s4_structure(ws)
        header_row = structure["header_row"]
        month_cols = structure["month_columns"]
        gt_col = structure["grand_total_column"]
        ft_col = structure["forecast_type_column"]
        forecast_type = _s4_forecast_type(ws, structure)

        detail_rows = _s4_detail_rows(tableau_rows)
        if not detail_rows:
            raise PlainLanguageError(
                "The Tableau tab has no lines to paste (only headings or totals). "
                "Check its filters in Tableau."
            )
        tableau_months = _tableau_month_columns(detail_rows, fiscal_year)
        if not tableau_months:
            raise PlainLanguageError(
                f"The Tableau tab has no month columns for {fiscal_year} (headings like "
                '"Jul-26"). Check that it shows the right fiscal year.'
            )
        missing = [m for m in sorted(FISCAL_MONTH_ORDER, key=FISCAL_MONTH_ORDER.get) if m not in tableau_months]

        # Every other Tableau column goes to the Excel column with the same
        # header (or a known alias, e.g. "Bus Code Name" = "GL Business Code").
        excel_headers = {}
        for col in range(1, ws.max_column + 1):
            key = _s4norm(ws.cell(header_row, col).value)
            if key:
                excel_headers.setdefault(key, col)
        protected = {gt_col, ft_col, *month_cols.values()}
        paste_columns = {}
        for header in detail_rows[0].keys():
            if header in tableau_months.values():
                continue
            key = _s4norm(header)
            if key in {"grand total", "total"}:
                continue
            col = excel_headers.get(key)
            if col is None:
                for aliases in TABLEAU_ALIASES.values():
                    if key in aliases:
                        col = next((excel_headers[a] for a in aliases if a in excel_headers), None)
                        break
            if col is not None and col not in protected:
                paste_columns[header] = col

        first, old_last, old_total = _detail_range(ws, structure)
        old_count = max(0, old_last - first + 1)
        new_count = len(detail_rows)
        gap = (old_total - old_last) if old_total else 1

        # Merged cells inside the lines would be broken by adding or removing
        # rows; unmerge them (their text stays on the block's first line).
        unmerged = []
        for merged in list(ws.merged_cells.ranges):
            if merged.max_row >= first and merged.min_row <= old_last + gap:
                unmerged.append(str(merged))
                ws.unmerge_cells(str(merged))

        # Typed-in columns Tableau doesn't fill (Comments, notes): remember
        # them by account so they follow the account, not the row number.
        carry_cols = [
            col
            for key, col in excel_headers.items()
            if col not in protected
            and col not in paste_columns.values()
            and col not in structure["descriptive_columns"].values()
            and not any(is_formula(ws.cell(r, col).value) for r in range(first, old_last + 1))
        ]
        key_cols = _account_key_columns(structure, paste_columns.values())
        carried = {}
        shown = {}
        for row in range(first, old_last + 1 if key_cols else first):
            values = {col: ws.cell(row, col).value for col in carry_cols if ws.cell(row, col).value not in (None, "")}
            if values:
                key = _row_key(ws, row, key_cols)
                carried.setdefault(key, {}).update(values)
                shown.setdefault(key, " / ".join(
                    str(ws.cell(row, col).value) for col in key_cols if ws.cell(row, col).value not in (None, "")
                ))

        amount_format = _number_format_for_amounts(ws, structure, first, max(first, old_last))

        style_row = first if old_count else header_row
        styles = {col: ws.cell(style_row, col) for col in range(1, ws.max_column + 1)}
        row_height = ws.row_dimensions[style_row].height

        # Formulas of the last existing line, to fill down into added lines.
        template_row = old_last if old_count else None
        template = {}
        if template_row:
            for col in range(1, ws.max_column + 1):
                value = ws.cell(template_row, col).value
                if is_formula(value) and col not in paste_columns.values():
                    template[col] = value

        difference = new_count - old_count
        # Tables and the filter grow/shrink with the lines (openpyxl leaves
        # their ranges behind otherwise).
        if difference > 0:
            at = old_last + 1 if old_count else first
            ws.insert_rows(at, amount=difference)
            shift_table_ranges(ws, at, difference)
        elif difference < 0:
            ws.delete_rows(first + new_count, amount=abs(difference))
            shift_table_ranges(ws, first + new_count, difference)

        last = first + new_count - 1
        pasted_months = {month_cols[m] for m in tableau_months}
        revenue = "revenue" in workbook_path.name.lower()
        date_formats_fixed = 0
        placed = set()

        for offset, tableau_row in enumerate(detail_rows):
            row = first + offset
            added = old_count == 0 or row > old_last
            if added:
                for col, source in styles.items():
                    _s4_copy_style(source, ws.cell(row, col))
                if row_height is not None:
                    ws.row_dimensions[row].height = row_height
                for col, formula in template.items():
                    if col in pasted_months:
                        continue
                    origin = f"{get_column_letter(col)}{template_row}"
                    target = f"{get_column_letter(col)}{row}"
                    ws.cell(row, col).value = Translator(formula, origin=origin).translate_formula(target)

            ws.cell(row, ft_col).value = forecast_type
            for header, col in paste_columns.items():
                ws.cell(row, col).value = _s4number(tableau_row.get(header))
            for month in missing:
                ws.cell(row, month_cols[month]).value = None
            for month, header in tableau_months.items():
                value = _s4number(tableau_row.get(header))
                # Revenue workbooks hold the opposite sign of Tableau. Only the
                # line values flip; the total row is a SUM and is not touched.
                if revenue and isinstance(value, (int, float)) and not isinstance(value, bool):
                    value = -value
                cell = ws.cell(row, month_cols[month])
                cell.value = value
                if is_date_format(cell.number_format):
                    cell.number_format = amount_format
                    date_formats_fixed += 1

            # Without account columns from Tableau there is nothing to match
            # on, so typed-in columns are left exactly where they are.
            if key_cols:
                key = _row_key(ws, row, key_cols)
                values = carried.get(key, {})
                for col in carry_cols:
                    ws.cell(row, col).value = values.get(col)
                if values:
                    placed.add(key)

            # A line with no Grand Total formula at all gets the usual one.
            if ws.cell(row, gt_col).value in (None, ""):
                refs = [f"{get_column_letter(month_cols[m])}{row}" for m in FISCAL_MONTH_ORDER]
                ws.cell(row, gt_col).value = "=SUM(" + ",".join(refs) + ")"

        # Also fix date-formatted amounts in months Tableau left blank.
        for row in range(first, last + 1):
            for month in missing:
                cell = ws.cell(row, month_cols[month])
                if is_date_format(cell.number_format):
                    cell.number_format = amount_format

        # Bottom total row: same SUMs, re-pointed at the pasted lines.
        total_row = last + gap
        for col in (*month_cols.values(), gt_col):
            letter = get_column_letter(col)
            ws.cell(total_row, col).value = f"=SUM({letter}{first}:{letter}{last})"
        all_cols = [ft_col, gt_col, *paste_columns.values(), *month_cols.values()]
        _s4_total_border(ws, total_row, min(all_cols), max(all_cols))

        dropped = [
            {"account": shown.get(key, ""), "text": " | ".join(str(v) for v in values.values())}
            for key, values in carried.items()
            if key not in placed
        ]

        wb.save(workbook_path)

        return {
            "workbook": str(workbook_path),
            "worksheet": ws.title,
            "tableau_detail_rows": new_count,
            "excel_detail_rows": new_count,
            "old_excel_detail_rows": old_count,
            "months_pasted": [MONTH_ABBR[m] for m in FISCAL_MONTH_ORDER if m in tableau_months],
            "months_blank_in_tableau": [MONTH_ABBR[m] for m in missing],
            "forecast_type": forecast_type,
            "revenue_sign_rule": revenue,
            "total_row": total_row,
            "comments_kept": len(placed),
            "comments_dropped": dropped,
            "unmerged": unmerged,
            "date_formats_fixed": date_formats_fixed,
        }
    finally:
        close_workbook(wb)


def populate_forecast_sheet_from_audit(
    workbook_path: str | Path,
    excel_sheet_name: str,
    audit_workbook_path: str | Path,
    tableau_worksheet_name: str,
    fiscal_year: str,
) -> dict:
    rows = read_tableau_audit_sheet(audit_workbook_path, tableau_worksheet_name)
    return populate_forecast_sheet_from_tableau_rows(
        workbook_path, excel_sheet_name, rows, fiscal_year
    )
