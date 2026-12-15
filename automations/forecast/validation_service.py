from __future__ import annotations

from . import tableau_service as _tableau_xml  # noqa: F401  registers Tableau's "user:" XML prefix for saves
from shared.friendly_errors import PlainLanguageError, explain

from datetime import date, datetime

from pathlib import Path
import re

from openpyxl import load_workbook

from .period_filters import (
    describe_months,
    fiscal_end_year,
    missing_fiscal_months,
    previous_forecast_type,
    select_all_fiscal_months,
)

# ============================================================
# GENERAL HELPERS
# ============================================================


def _norm(value) -> str:
    return " ".join(str(value or "").strip().lower().split())


def _number(value):
    """
    Convert Excel/Tableau numeric values such as:

        480,969
        $480,969
        (480,969)
        -480969
        480969.25

    to float.
    """

    if value is None:
        return 0.0

    if isinstance(value, (int, float)):
        return float(value)

    text = str(value).strip()

    if not text:
        return 0.0

    negative_parentheses = text.startswith("(") and text.endswith(")")

    text = (
        text.replace(",", "").replace("$", "").replace("(", "").replace(")", "").strip()
    )

    if not text:
        return 0.0

    try:
        number = float(text)
    except ValueError as exc:
        raise ValueError(f"Could not convert value to number: {value!r}") from exc

    if negative_parentheses:
        number *= -1

    return number


# ============================================================
# RESOLVE MONTHLY FORECAST WORKBOOK NAME
# ============================================================


def resolve_forecast_workbook_name(
    baseline_name: str,
    target_month_abbr: str,
) -> str:
    """
    Convert the baseline mapping filename:

        FY27 OPEX Legal_Aug Forecast.xlsx

    to:

        FY27 OPEX Legal_Oct Forecast.xlsx
    """

    pattern = re.compile(
        r"_(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)" r"\s+Forecast\.xlsx$",
        re.IGNORECASE,
    )

    replacement = f"_{target_month_abbr} Forecast.xlsx"

    resolved = pattern.sub(
        replacement,
        str(baseline_name),
    )

    if resolved == baseline_name:
        raise ValueError(
            "Could not resolve monthly forecast filename from: " f"{baseline_name}"
        )

    return resolved


# ============================================================
# FIND EXCEL WORKSHEET
# ============================================================


def _find_excel_sheet(
    workbook,
    requested_name: str,
):
    """
    Resolve Excel sheet names using exact match first,
    then whitespace/case-normalized match.
    """

    if requested_name in workbook.sheetnames:
        return workbook[requested_name]

    requested_normalized = _norm(requested_name)

    for sheet_name in workbook.sheetnames:
        if _norm(sheet_name) == requested_normalized:
            return workbook[sheet_name]

    raise KeyError(
        f'Excel worksheet "{requested_name}" was not found. '
        f"Available sheets: {workbook.sheetnames}"
    )


# ============================================================
# EXCEL GRAND TOTAL
# ============================================================


def get_excel_forecast_grand_total(
    workbook_path: str | Path,
    worksheet_name: str,
) -> float:
    """The full-year Grand Total shown on the sheet: the total row's Grand Total cell.

    Uses the value Excel saved with the file when there is one. A workbook
    the app has just written has no saved values (openpyxl writes formulas
    only), so the cell's own formula is calculated from the sheet - the same
    number Excel shows when the file is opened.
    """
    from shared.friendly_errors import PlainLanguageError
    from shared.sheet_formulas import SheetCalculator, UnsupportedFormula

    from .excel_service import _detail_range, _s4_structure

    workbook_path = Path(workbook_path)
    if not workbook_path.exists():
        raise PlainLanguageError(
            f'The workbook "{workbook_path.name}" is not in the Forecast Output Folder. '
            "Run Step 1 and Step 2 first, or check the folder."
        )

    formulas = load_workbook(workbook_path, data_only=False)
    values = load_workbook(workbook_path, data_only=True)
    try:
        ws = _find_excel_sheet(formulas, worksheet_name)
        structure = _s4_structure(ws)
        _first, _last, total_row = _detail_range(ws, structure)
        if total_row is None:
            raise PlainLanguageError(
                f'The "{ws.title}" tab has no total row under its lines (a row with SUM '
                "formulas), so its Grand Total could not be read."
            )
        column = structure["grand_total_column"]

        saved = values[ws.title].cell(total_row, column).value
        if isinstance(saved, (int, float)) and not isinstance(saved, bool):
            return float(saved)

        try:
            return SheetCalculator(ws).value(total_row, column)
        except UnsupportedFormula as exc:
            raise PlainLanguageError(
                f'The Grand Total on the "{ws.title}" tab (cell '
                f"{ws.cell(total_row, column).coordinate}) uses a formula the app can't "
                f"calculate ({exc}). Open the workbook in Excel, save it, and validate again."
            ) from exc
    finally:
        formulas.close()
        values.close()


# ============================================================
# INDIVIDUAL TABLEAU GRAND TOTAL
# ============================================================


def _label_columns(row: dict) -> list:
    """The row's label columns (everything before the month and total figures)."""
    return [key for key in row if key != "Grand Total" and not _looks_like_month(key)]


def _looks_like_month(header) -> bool:
    return bool(re.fullmatch(r"[A-Za-z]{3}[- ]\d{2,4}", str(header or "").strip()))


def _number_like_column(rows: list[dict], key) -> bool:
    """A column whose filled cells are all figures (a measure, not a label)."""
    values = [str(row.get(key)).strip().rstrip("%") for row in rows if str(row.get(key) or "").strip()]
    try:
        for value in values:
            _number(value)
    except ValueError:
        return False
    return bool(values)


def _is_total_label(value) -> bool:
    return _norm(value) in {"total", "grand total"}


def get_individual_tableau_grand_total(
    tableau_rows: list[dict],
    company: str | None = None,
    exclude: dict | None = None,
    include: dict | None = None,
    value_column: str = "Grand Total",
) -> float:
    """
    The individual tab's total for this sheet, read from the copied table.

    ``value_column`` is the figure column: "Grand Total" on a monthly tab,
    or e.g. "Annual Forecast" on an account summary tab (Measure Names
    across the columns); it is only supported with ``include``.

    In order:
      * ``exclude`` (e.g. {"GL Sub Account Description": [...]}): the sum of
        the tab's detail lines without those values - for a sheet that is
        part of a tab (Mobile SAC_Finance), defined like its consolidated tab;
      * ``company`` on a group tab (a Company column with one subtotal row per
        company, e.g. "CBL / Total / Total"): that company's subtotal row;
      * the row labelled "Grand Total" (in any label column);
      * a tab with a single top-level group (e.g. only CONSUMER) has no Grand
        Total row - its one top-level subtotal row is the total.
    """

    if not tableau_rows:
        raise RuntimeError("Individual Tableau crosstab returned no rows.")

    labels = _label_columns(tableau_rows[0])

    if value_column != "Grand Total":
        if not include:
            raise RuntimeError("A value column other than Grand Total needs an include selection.")
        found = [key for key in tableau_rows[0] if _norm(key) == _norm(value_column)]
        if not found:
            raise PlainLanguageError(
                f'The individual Tableau tab has no "{value_column}" column. '
                "Check that the tab still shows it."
            )
        value_column = found[0]
        # The other measures (Var %, Annual Budget ...) are figures, not labels.
        labels = [key for key in labels if not _number_like_column(tableau_rows, key)]

    if include:
        # The sheet is the tab's lines that match its consolidated tab's
        # selection (e.g. Company + GL Account Mapping), minus ``exclude``.
        def wanted(values):
            return {"" if value in (None, "%null%") else _norm(value) for value in values}

        chosen = {column: wanted(values) for column, values in include.items()}
        dropped = {column: wanted(values) for column, values in (exclude or {}).items()}
        missing = [column for column in [*chosen, *dropped] if column not in tableau_rows[0]]
        if missing:
            raise RuntimeError(f"Individual Tableau crosstab has no column {missing[0]} to filter on.")
        total = 0.0
        matched = 0
        for row in tableau_rows:
            if any(_is_total_label(row.get(column)) for column in labels):
                continue
            if any(_norm(row.get(column)) not in values for column, values in chosen.items()):
                continue
            if any(_norm(row.get(column)) in values for column, values in dropped.items()):
                continue
            total += _number(row.get(value_column)) or 0.0
            matched += 1
        if not matched:
            raise PlainLanguageError(
                "No lines in the individual Tableau tab match this sheet's selection ("
                + "; ".join(f"{column}: {', '.join(sorted(v or '(blank)' for v in values))[:120]}"
                            for column, values in chosen.items())
                + "). Check the tab, or the forecast type and period it is set to."
            )
        return total

    if exclude:
        excluded = {column: {_norm(v) for v in values} for column, values in exclude.items()}
        missing = [column for column in excluded if column not in tableau_rows[0]]
        if missing:
            raise RuntimeError(f"Individual Tableau crosstab has no column {missing[0]} to filter on.")
        total = 0.0
        for row in tableau_rows:
            if any(_is_total_label(row.get(column)) for column in labels):
                continue
            if any(_norm(row.get(column)) in values for column, values in excluded.items()):
                continue
            total += _number(row.get("Grand Total")) or 0.0
        return total

    if company and "Company" in tableau_rows[0]:
        others = [column for column in labels if column != "Company"]
        subtotals = [
            row for row in tableau_rows
            if _norm(row.get("Company")) == _norm(company)
            and others and all(_is_total_label(row.get(column)) for column in others)
        ]
        companies = {_norm(row.get("Company")) for row in tableau_rows} - {"grand total", ""}
        if len(subtotals) == 1 and len(companies) > 1:
            return _number(subtotals[0].get("Grand Total"))

    grand_total_row = None
    for row in tableau_rows:
        if any(_norm(row.get(column)) == "grand total" for column in labels):
            grand_total_row = row

    if grand_total_row is None and labels:
        top_level = [
            row for row in tableau_rows
            if not _is_total_label(row.get(labels[0]))
            and len(labels) > 1
            and all(_is_total_label(row.get(column)) for column in labels[1:])
        ]
        if len(top_level) == 1:
            grand_total_row = top_level[0]

    if grand_total_row is None and "Grand Total" in tableau_rows[0] and not any(
        _is_total_label(row.get(column)) for row in tableau_rows for column in labels
    ):
        # Grand Totals for rows are off and there are no subtotals (CBL
        # Content Fees_Media), so every line is a detail line: their sum is
        # the tab's total.
        return sum(_number(row.get("Grand Total")) or 0.0 for row in tableau_rows)

    if grand_total_row is None:
        raise RuntimeError(
            "Individual Tableau crosstab does not contain "
            'a row where Company = "Grand Total" (no Grand Total row in any column).'
        )

    if "Grand Total" not in grand_total_row:
        raise RuntimeError(
            "Individual Tableau Grand Total row does not "
            'contain a "Grand Total" column.'
        )

    return _number(grand_total_row.get("Grand Total"))


# ============================================================
# BUSINESS SIGN CONVENTION
# ============================================================


def apply_validation_sign_rule(
    tableau_total: float,
    forecast_workbook_name: str,
) -> float:
    """
    Stage 4 stores Revenue forecast values as the opposite sign
    of the Tableau source.

    Apply the same convention before validation so Revenue is
    compared like-for-like.
    """

    if "revenue" in str(forecast_workbook_name).lower():
        return tableau_total * -1

    return tableau_total


# ============================================================
# COMPARE TOTALS
# ============================================================


def compare_forecast_totals(
    excel_total: float,
    tableau_total: float,
    tolerance: float = 1000.00,
) -> dict:
    """
    Compare Excel and Tableau using a monetary tolerance.
    """

    excel_total = float(excel_total)
    tableau_total = float(tableau_total)

    variance = excel_total - tableau_total

    status = "PASS" if abs(variance) <= tolerance else "FAIL"

    return {
        "excel_grand_total": excel_total,
        "tableau_grand_total": tableau_total,
        "variance": variance,
        "status": status,
    }


# ============================================================
# VALIDATE ONE ROUTE
# ============================================================


def validate_route_from_tableau_rows(
    route: dict,
    forecast_folder: str | Path,
    target_month_abbr: str,
    tableau_rows: list[dict],
    tolerance: float = 1000.00,
    fiscal_end: int | None = None,
) -> dict:
    """
    Validate one completed forecast route against already
    extracted individual Tableau rows.

    ``fiscal_end`` (2027 for FY27): when given, months of July-June that
    have no column in the copy are named in the note.

    Routes requiring additional filtering are deliberately
    blocked from PASS/FAIL validation.
    """

    validation_status = route.get("validation_status")

    if validation_status != "confirmed":
        return {
            "forecast_workbook": (
                resolve_forecast_workbook_name(
                    route["workbook"],
                    target_month_abbr,
                )
            ),
            "worksheet": route["excel_sheet"],
            "individual_tableau_workbook": (route.get("individual_tableau_workbook")),
            "individual_tableau_worksheet": (route.get("individual_tableau_worksheet")),
            "excel_grand_total": None,
            "tableau_grand_total": None,
            "variance": None,
            "status": "NOT VALIDATED",
            "note": (
                "Not checked: the individual Tableau tab covers more than this sheet. "
                "It needs a "
                + (route.get("validation_filter_note") or "department")
                + " filter before its total can be compared."
            ),
        }

    forecast_folder = Path(forecast_folder)

    forecast_filename = resolve_forecast_workbook_name(
        route["workbook"],
        target_month_abbr,
    )

    forecast_workbook = forecast_folder / forecast_filename

    excel_total = get_excel_forecast_grand_total(
        workbook_path=forecast_workbook,
        worksheet_name=route["excel_sheet"],
    )

    # The individual tab also holds lines the consolidated workbook puts on
    # other sheets (ALIV Business.twb's Monthly Forecast includes the B2B
    # marketing lines, filled into Marketing - B2B): compare the tab with this
    # sheet plus those sheets.
    companion_notes = []
    for companion_workbook, companion_sheet in route.get("excel_companion_sheets") or ():
        companion_filename = resolve_forecast_workbook_name(companion_workbook, target_month_abbr)
        companion_total = get_excel_forecast_grand_total(
            workbook_path=forecast_folder / companion_filename,
            worksheet_name=companion_sheet,
        )
        excel_total += companion_total
        companion_notes.append(
            f"{Path(companion_filename).stem.rsplit('_', 1)[0]} / {companion_sheet} ({companion_total:,.0f})"
        )

    # Every month is selected in the tab before it opens, so a month missing
    # from the copy had no figures in Tableau: noted, not an error.
    missing = missing_fiscal_months(tableau_rows[0].keys(), fiscal_end) if fiscal_end and tableau_rows else []

    raw_tableau_total = get_individual_tableau_grand_total(
        tableau_rows,
        company=route.get("company_filter"),
        exclude=route.get("individual_exclude"),
        include=route.get("individual_include"),
        value_column=route.get("individual_value_column") or "Grand Total",
    )

    adjusted_tableau_total = apply_validation_sign_rule(
        tableau_total=raw_tableau_total,
        forecast_workbook_name=(forecast_filename),
    )

    comparison = compare_forecast_totals(
        excel_total=excel_total,
        tableau_total=adjusted_tableau_total,
        tolerance=tolerance,
    )

    return {
        "forecast_workbook": (forecast_filename),
        "worksheet": route["excel_sheet"],
        "individual_tableau_workbook": (route["individual_tableau_workbook"]),
        "individual_tableau_worksheet": (route["individual_tableau_worksheet"]),
        "excel_grand_total": (comparison["excel_grand_total"]),
        "tableau_grand_total": (comparison["tableau_grand_total"]),
        "variance": comparison["variance"],
        "status": comparison["status"],
        "note": " ".join(
            part
            for part in (
                (
                    "Excel total includes " + "; ".join(companion_notes)
                    + ", which the Tableau tab also covers."
                ) if companion_notes else "",
                f"Tableau had no figures for {describe_months(missing)}." if missing else "",
            )
            if part
        ),
    }


# ============================================================
# STAGE 5B - INDIVIDUAL TABLEAU VALIDATION
# ============================================================
#
# V1 intentionally preserves the proven old validation behavior:
#
#   * each individual TWB is set and saved in place (no copies)
#   * Forecast Start = selected month's first day
#   * Forecast Type = FYxx Forecast_MMYYYY when the tab uses it
#   * otherwise Forecast Measure = "Forecast"
#   * Company = route company
#   * preserve all other saved Tableau selections/filters
#
# The public runner name is retained so the existing Stage 5B
# test file does not need to change.
# ============================================================


_TAB_NOT_OPENED = re.compile(r"could not be selected|was not found among controls", re.I)


def _same_tab_name(left, right) -> bool:
    """Tab names match ignoring case and extra spaces (renamed tabs had trailing spaces)."""
    return " ".join(str(left or "").split()).casefold() == " ".join(str(right or "").split()).casefold()


def _validation_parameter_key(value) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").casefold())


def _prepare_individual_forecast_copy(
    source: str | Path,
    destination: str | Path,
    tab: str,
    company: str,
    forecast_start: date,
    forecast_type: str | None = None,
    filter_company: bool = False,
    select_all_months: bool = True,
) -> dict:
    """
    Set one individual Tableau workbook to the period, saving the file itself.

    This follows the proven old _prepare_individual_forecast_copy rules:
    update the period controls (Forecast Start and Forecast Type / Forecast
    Measure) and, only for a group tab shared by ALIV and CBL
    (``filter_company``), the Company filter. Every other saved filter stays,
    except the GL Posting Date filter: a forecast tab must show every month
    of the fiscal year, so a partial month selection is set back to all
    months (``select_all_months``).
    """
    import xml.etree.ElementTree as ET

    source = Path(source)
    destination = Path(destination)

    if not source.is_file() or source.suffix.lower() != ".twb":
        raise FileNotFoundError(f"Individual Tableau TWB not found: {source}")

    tree = ET.parse(source)
    root = tree.getroot()

    # --------------------------------------------------------
    # Find the exact mapped worksheet.
    # --------------------------------------------------------
    target_sheets = [
        sheet
        for sheet in root.findall("./worksheets/worksheet")
        if sheet.get("name") == tab
    ] or [
        sheet
        for sheet in root.findall("./worksheets/worksheet")
        if _same_tab_name(sheet.get("name"), tab)
    ]

    if len(target_sheets) != 1:
        raise ValueError(f"Individual Tableau worksheet not found: {tab}")

    target_sheet = target_sheets[0]
    tab = target_sheet.get("name")  # the tab's name as saved in the workbook

    # --------------------------------------------------------
    # MONTHS - every month of the fiscal year must be selected.
    # --------------------------------------------------------
    months_changed = (
        select_all_fiscal_months(target_sheet, fiscal_end_year(forecast_start))
        if select_all_months
        else []
    )

    # --------------------------------------------------------
    # FORECAST START
    # --------------------------------------------------------
    parameters = [
        column
        for column in root.iter("column")
        if any(
            _validation_parameter_key(column.get(field)) == "forecaststart"
            for field in ("caption", "name")
        )
    ]

    declarations = [
        column for column in parameters if "param-domain-type" in column.attrib
    ]
    if declarations:
        parameters = declarations

    # Resolve duplicate Forecast Start captions through the target
    # worksheet's dependencies, exactly as the old working code did.
    target_names = {
        column.get("name")
        for column in target_sheet.iter("column")
        if _validation_parameter_key(column.get("caption")) == "forecaststart"
    }

    if target_names:
        parameters = [
            column for column in parameters if column.get("name") in target_names
        ]

    identities = {column.get("name") or column.get("caption") for column in parameters}

    if not parameters or len(identities) != 1:
        available = sorted(
            {
                column.get("caption") or column.get("name") or "<unnamed>"
                for column in root.iter("column")
                if "param-domain-type" in column.attrib
            }
        )
        raise ValueError(
            "Cannot identify Forecast Start parameter. Available parameters: "
            + (", ".join(available) or "none found")
            + ". Share the individual TWB file if this name differs."
        )

    forecast_start_value = f"#{forecast_start:%Y-%m-%d}#"

    for parameter in parameters:
        parameter.set("value", forecast_start_value)

        calculation = parameter.find("calculation")
        if calculation is not None:
            calculation.set("formula", forecast_start_value)

        members = parameter.find("members")
        if members is not None and not any(
            member.get("value") == forecast_start_value for member in members
        ):
            ET.SubElement(
                members,
                "member",
                value=forecast_start_value,
            )

    filters = target_sheet.findall(".//filter")

    # --------------------------------------------------------
    # COMPANY - only for a "group" tab that serves both companies
    # (the mapping uses it for ALIV and for CBL). A tab built for one
    # company keeps its saved filters exactly as they are.
    # --------------------------------------------------------
    company = str(company or "").strip().upper()
    if filter_company:
        if company not in {"ALIV", "CBL"}:
            raise ValueError(
                f'Confirmed route requires ALIV/CBL company_filter: "{company}".'
            )
        company_filters = [
            item for item in filters if item.get("column", "").endswith("[none:Company:nk]")
        ]
        if len(company_filters) != 1:
            raise ValueError(
                f'Expected one Company filter on individual forecast tab "{tab}".'
            )
        company_filter = company_filters[0]
        if company_filter.get("class") != "categorical":
            raise ValueError(
                f'Unsupported Company filter type on individual forecast tab "{tab}".'
            )
        for child in list(company_filter):
            company_filter.remove(child)
        ET.SubElement(
            company_filter,
            "groupfilter",
            function="member",
            level="[none:Company:nk]",
            member=f'"{company}"',
        )

    # --------------------------------------------------------
    # FORECAST TYPE / FORECAST MEASURE
    # --------------------------------------------------------
    forecast_filters = [
        item
        for item in filters
        if item.get("column", "").endswith("[none:Forecast Type:nk]")
    ]

    if len(forecast_filters) > 1:
        raise ValueError(
            f'Multiple Forecast Type filters on individual forecast tab "{tab}".'
        )

    # Forecast Type is the page's Tableau Forecast Type; by default the
    # month before Forecast Start (October 2026 -> FY27 Forecast_092026).
    if forecast_type:
        forecast_type_value = str(forecast_type).strip()
    else:
        forecast_type_value = previous_forecast_type(forecast_start)

    if forecast_filters:
        selected = forecast_filters[0].findall(".//groupfilter[@function='member']")

        forecast_members = [
            member
            for member in selected
            if re.fullmatch(
                r"FY\d{2} Forecast_\d{6}",
                member.get("member", "").strip('"'),
                re.I,
            )
        ]

        if len(forecast_members) != 1:
            raise ValueError(
                f"Expected one monthly Forecast Type selection "
                f'in saved tab "{tab}".'
            )

        forecast_members[0].set(
            "member",
            f'"{forecast_type_value}"',
        )

        period_mode = "Forecast Type"

    else:
        # Old working fallback for worksheets that use a Forecast
        # Measure parameter instead of a Forecast Type filter.
        measure_names = {
            column.get("name")
            for column in target_sheet.iter("column")
            if _validation_parameter_key(column.get("caption")) == "forecastmeasure"
        }

        if len(measure_names) != 1:
            raise ValueError(
                f"No Forecast Type filter or unique Forecast Measure "
                f'parameter on forecast tab "{tab}".'
            )

        measure_name = next(iter(measure_names))

        calculations = [
            calculation.get("formula", "")
            for calculation in target_sheet.iter("calculation")
        ]

        if not any(
            measure_name in formula and "[Forecast]" in formula
            for formula in calculations
        ):
            raise ValueError(
                f"Forecast Measure is not linked to the worksheet "
                f'forecast calculation on "{tab}".'
            )

        # This block used to sit outside the else, so every tab with a
        # Forecast Type filter failed ("measure_name" not defined) and was
        # reported ACTION REQUIRED without Tableau ever opening.
        for column in root.iter("column"):
            if (
                column.get("name") == measure_name
                and "param-domain-type" in column.attrib
            ):
                column.set("value", '"Forecast"')
                calculation = column.find("calculation")
                if calculation is not None:
                    calculation.set("formula", '"Forecast"')

        period_mode = "Forecast Measure"

        # These workbooks keep Forecast Type as a filter for every tab on
        # the data source (Tableau "All Using This Data Source", saved under
        # <shared-views>), so the chosen Forecast Type is set there.
        tab_sources = {
            item.get("name") for item in target_sheet.findall("./table/view/datasources/datasource")
        }
        for view in root.findall("./shared-views/shared-view"):
            if view.get("name") not in tab_sources:
                continue
            for item in view.findall("filter"):
                if not item.get("column", "").endswith("[none:Forecast Type:nk]"):
                    continue
                monthly = [
                    member for member in item.findall(".//groupfilter[@function='member']")
                    if re.fullmatch(r"FY\d{2} Forecast_\d{6}", member.get("member", "").strip('"'), re.I)
                ]
                if len(monthly) == 1:
                    monthly[0].set("member", f'"{forecast_type_value}"')
                    period_mode = "Forecast Measure + Forecast Type"

    # --------------------------------------------------------
    # SAVE TEMP COPY
    # --------------------------------------------------------
    tree.write(
        destination,
        encoding="utf-8",
        xml_declaration=True,
    )

    # --------------------------------------------------------
    # VERIFY THE PERIOD/COMPANY ACTUALLY SAVED
    # --------------------------------------------------------
    verify_tree = ET.parse(destination)
    verify_root = verify_tree.getroot()

    saved_start_values = {
        column.get("value")
        for column in verify_root.iter("column")
        if any(
            _validation_parameter_key(column.get(field)) == "forecaststart"
            for field in ("caption", "name")
        )
        and "param-domain-type" in column.attrib
    }

    if forecast_start_value not in saved_start_values:
        raise RuntimeError(
            "Forecast Start could not be verified in the Tableau workbook: "
            f"{destination}"
        )

    verify_sheets = [
        sheet
        for sheet in verify_root.findall("./worksheets/worksheet")
        if sheet.get("name") == tab
    ]

    if len(verify_sheets) != 1:
        raise RuntimeError(
            f'Could not verify worksheet "{tab}" after saving the Tableau workbook.'
        )

    verify_sheet = verify_sheets[0]
    verify_filters = verify_sheet.findall(".//filter")

    if filter_company:
        saved_company_members = [
            member.get("member", "").strip('"')
            for item in verify_filters
            if item.get("column", "").endswith("[none:Company:nk]")
            for member in item.findall(".//groupfilter[@function='member']")
        ]
        if saved_company_members != [company]:
            raise RuntimeError(
                f'Company "{company}" could not be verified in the Tableau workbook.'
            )

    if period_mode == "Forecast Type":
        verify_forecast_filters = [
            item
            for item in verify_filters
            if item.get("column", "").endswith("[none:Forecast Type:nk]")
        ]

        saved_forecast_members = []

        for item in verify_forecast_filters:
            saved_forecast_members.extend(
                member.get("member", "").strip('"')
                for member in item.findall(".//groupfilter[@function='member']")
            )

        if forecast_type_value not in saved_forecast_members:
            raise RuntimeError(
                "Forecast Type could not be verified in the Tableau workbook.\n"
                f"Expected: {forecast_type_value}\n"
                f"Workbook: {destination}"
            )

    return {
        "source": source,
        "temporary": destination,
        "worksheet": tab,
        "company": company,
        "forecast_start": forecast_start,
        "forecast_start_value": forecast_start_value,
        "forecast_type": forecast_type_value,
        "period_mode": period_mode,
        "months_changed": months_changed,
    }


def close_individual_tableau_workbook(
    tableau_workbook_path: str | Path,
) -> dict:
    """Close the validation workbook without saving Tableau's screen state.

    The period settings were already saved in the file before it was opened.
    """
    import time
    from .tableau_service import _get_tableau_window, _Desktop

    path = Path(tableau_workbook_path)

    result = {
        "closed": False,
        "warning": None,
    }

    try:
        window = _get_tableau_window(
            max_attempts=1,
            retry_wait_seconds=0.2,
            tableau_workbook_path=path,
        )
    except Exception:
        # If the exact temp workbook is already gone, cleanup is complete.
        result["closed"] = True
        return result

    try:
        window.close()
        time.sleep(1.0)

        desktop = _Desktop(backend="uia")

        for candidate in desktop.windows():
            title = ""

            try:
                title = candidate.window_text().strip().lower()
            except Exception:
                pass

            if "tableau" not in title and "save" not in title:
                continue

            for button_name in (
                "Don't Save",
                "Don’t Save",
                "Discard",
                "No",
            ):
                try:
                    button = candidate.child_window(
                        title=button_name,
                        control_type="Button",
                    )

                    if button.exists(timeout=0.2):
                        button.click_input()
                        break
                except Exception:
                    continue

        time.sleep(1.0)
        result["closed"] = True

    except Exception as exc:
        result["warning"] = str(exc)

    return result


def run_grouped_individual_validation(
    routes: list[dict],
    forecast_folder: str | Path,
    target_month_abbr: str,
    forecast_month: int,
    forecast_year: int,
    only_workbooks: list[str] | None = None,
    tolerance: float = 1000.00,
    open_wait_seconds: float = 8.0,
    forecast_start: date | None = None,
    forecast_type: str | None = None,
    raw_output_folder: str | Path | None = None,
    tableau_source: str = "Tableau Desktop",
    credentials: dict | None = None,
    reader_factory=None,
) -> dict:
    """
    Stage 5B controlled runner.

    ``tableau_source`` "Tableau Server": each workbook is set to the period
    and saved as before, then published (only when it changed) and its tab
    downloaded from the server - Tableau Desktop is not opened.

    ``raw_output_folder``: where a copy of each individual Tableau crosstab is
    kept (Forecast Validation\\Tableau Raw Copies\\Step 3), so a variance can be
    checked against exactly what Tableau showed.

    ``forecast_start`` / ``forecast_type`` come from the selected period
    (October 2026 -> 10/1/2026 and FY27 Forecast_102026).

    The function name is retained for compatibility with the existing
    Stage 5B test. Internally V1 intentionally validates route-by-route
    route by route, setting and saving each individual TWB in place.
    """
    import time
    from uuid import uuid4

    from .tableau_service import (
        open_tableau_workbook,
        get_tableau_crosstab_rows,
    )

    allowed = None

    if only_workbooks:
        allowed = {_norm(name) for name in only_workbooks}

    selected_routes = []
    not_validated = []

    for route in routes:
        if route.get("validation_status") != "confirmed":
            # Listed in the report so nothing goes unchecked without a reason.
            item = validate_route_from_tableau_rows(
                route=route, forecast_folder=forecast_folder,
                target_month_abbr=target_month_abbr, tableau_rows=[], tolerance=tolerance,
            )
            item["category"] = route.get("category", "")
            not_validated.append(item)
            continue

        folder = route.get("individual_tableau_folder")
        workbook = route.get("individual_tableau_workbook")
        tab = route.get("individual_tableau_worksheet")

        if not folder or not workbook or not tab:
            continue

        if allowed is not None and _norm(workbook) not in allowed:
            continue

        selected_routes.append(route)

    results = []
    workbook_results = []


    if forecast_start is None:
        forecast_start = date(forecast_year, forecast_month, 1)

    from_server = tableau_source == "Tableau Server"
    server = {"reader": None}
    if from_server and selected_routes:
        # Sign in once, before any workbook is changed; a refused sign-in
        # stops the run (trying it per workbook could lock the account).
        from .server_tabs import open_reader

        first = Path(selected_routes[0]["individual_tableau_folder"]) / selected_routes[0]["individual_tableau_workbook"]
        server["reader"] = (reader_factory or open_reader)(
            first, credentials, raw_output_folder=raw_output_folder
        )

    def server_reader(_source):
        return server["reader"]

    for route in selected_routes:
        source = (
            Path(route["individual_tableau_folder"])
            / route["individual_tableau_workbook"]
        )

        # Work directly in the individual workbook (no copies): its Forecast
        # Start and Forecast Type are set and saved in the file itself, then it
        # is opened, copied and closed. Company is never changed - a group tab
        # is read by its company subtotal row instead.
        temporary = source

        workbook_record = {
            "source": str(source),
            "workbook": str(source),
            "routes": 1,
            "worksheet": route["individual_tableau_worksheet"],
            "company": route.get("company_filter"),
            "opened": False,
            "closed": False,
            "status": "PENDING",
            "error": "",
        }

        def check_once(wait_seconds, route=route, source=source, record=workbook_record):
            """Set the period, open the workbook, copy the tab, compare; always close."""
            opened = False
            try:
                preparation = _prepare_individual_forecast_copy(
                    source=source,
                    destination=source,
                    tab=route["individual_tableau_worksheet"],
                    company=route.get("company_filter"),
                    forecast_start=forecast_start,
                    forecast_type=forecast_type,
                    # A tab saved filtered to one company (Below the Line)
                    # is switched to this route's company.
                    filter_company=bool(route.get("individual_filter_company")),
                )
                record["forecast_start"] = preparation["forecast_start_value"]
                record["forecast_type"] = preparation["forecast_type"]
                record["period_mode"] = preparation["period_mode"]

                if from_server:
                    from .publish_service import set_opening_value

                    set_opening_value(source, forecast_start)
                    reader = server_reader(source)
                    record["published"] = reader.make_current(source)
                    tableau_rows = reader.read_tab(
                        source, preparation["worksheet"], len(results) + 1
                    )
                else:
                    open_tableau_workbook(tableau_workbook_path=source)
                    opened = True
                    record["opened"] = True
                    if wait_seconds:
                        time.sleep(wait_seconds)

                    tableau_rows = get_tableau_crosstab_rows(
                        worksheet_name=preparation["worksheet"],
                        tableau_workbook_path=source,
                        **({"raw_output_folder": raw_output_folder,
                            "sequence_number": len(results) + 1} if raw_output_folder else {}),
                    )
                result = validate_route_from_tableau_rows(
                    route=route,
                    forecast_folder=forecast_folder,
                    target_month_abbr=target_month_abbr,
                    tableau_rows=tableau_rows,
                    tolerance=tolerance,
                    fiscal_end=fiscal_end_year(forecast_start),
                )
                result["forecast_start"] = preparation["forecast_start_value"]
                result["forecast_type"] = preparation["forecast_type"]
                result["period_mode"] = preparation["period_mode"]
                if preparation["months_changed"]:
                    note = ("Months were missing from the Tableau tab and were selected before checking: "
                            + "; ".join(preparation["months_changed"]))
                    result["note"] = (result.get("note") + " | " if result.get("note") else "") + note
                return result
            finally:
                if opened:
                    close_result = close_individual_tableau_workbook(source)
                else:
                    close_result = {"closed": True, "warning": None}
                record["closed"] = bool(close_result.get("closed"))
                warning = close_result.get("warning")
                if warning:
                    record["error"] = (record["error"] + " | " if record["error"] else "") + f"Close warning: {warning}"

        try:
            try:
                result = check_once(open_wait_seconds)
            except Exception as first_error:
                # The first workbook of a run often opens while Tableau is
                # still starting, so its tab can't be clicked yet. Try that
                # workbook once more, giving Tableau longer to settle.
                if not _TAB_NOT_OPENED.search(str(first_error)):
                    raise
                time.sleep(3)
                result = check_once((open_wait_seconds or 0) * 2 + 5)

            results.append(result)
            workbook_record["status"] = "PASS" if result["status"] == "PASS" else "VALIDATED"

        except Exception as exc:
            error = explain(exc)
            workbook_record["status"] = "ACTION REQUIRED"
            workbook_record["error"] = error
            results.append(
                {
                    "forecast_workbook": resolve_forecast_workbook_name(route["workbook"], target_month_abbr),
                    "worksheet": route["excel_sheet"],
                    "individual_tableau_workbook": route.get("individual_tableau_workbook"),
                    "individual_tableau_worksheet": route.get("individual_tableau_worksheet"),
                    "excel_grand_total": None,
                    "tableau_grand_total": None,
                    "variance": None,
                    "status": "ACTION REQUIRED",
                    "note": error,
                }
            )

        workbook_results.append(workbook_record)

    if server["reader"] is not None:
        server["reader"].close()

    # One result per selected route, in order: tag each with its category.
    for route, item in zip(selected_routes, results):
        item["category"] = route.get("category", "")

    results.extend(not_validated)

    passed = sum(item.get("status") == "PASS" for item in results)

    failed = sum(item.get("status") == "FAIL" for item in results)

    action_required = sum(item.get("status") == "ACTION REQUIRED" for item in results)

    return {
        "results": results,
        "workbooks": workbook_results,
        "passed": passed,
        "failed": failed,
        "action_required": action_required,
        "status": (
            "PASS"
            if results and failed == 0 and action_required == 0
            else "REVIEW REQUIRED"
        ),
    }
