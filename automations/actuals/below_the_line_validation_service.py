"""Below the Line actuals validation: financial statements vs one Tableau tab.

There is no consolidated / individual pair for Below the Line. Both companies
come from one workbook (Cable Bahamas Group_Below the Line.twb, tab
"Group Year to Date _ Depreciation Amortization Interest Tax Summary"), which
lists Actual YTD by Company and GL FS Type. Each statement line is compared
with the sum of its GL FS Types, for the closed month and for YTD.

The Tableau copy gets the same period settings as the Revenue run
(prepare_revenue_copy): Forecast Start / Forecast Type from the app, and the
Actual YTD measure limited to the closed month (MONTH) or July..closed month
(YTD).
"""
from __future__ import annotations
from automations.actuals import tableau_source

import getpass
import shutil
import time
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from uuid import uuid4

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

AREA = "Below the Line"
WORKBOOK_NAME = "Cable Bahamas Group_Below the Line.twb"
TABLEAU_TAB = "Group Year to Date _ Depreciation Amortization Interest Tax Summary"
TOLERANCE_000 = 1.0

# One entry per report line. ``statement`` lists the statement rows that are
# added up; ``types`` lists the Tableau GL FS Types that are added up.
BELOW_THE_LINE_MAPPINGS = {
    "ALIV": [
        {
            # The statement types License Amortization in by hand and takes it
            # out of Depreciation; Tableau only has DEPRECIATION and
            # AMORTISATION, so the two lines can only be checked together.
            "line": "Depreciation and License Amortization",
            "statement": ["Depreciation", "License Amortization"],
            "types": ["DEPRECIATION", "AMORTISATION"],
        },
        {
            "line": "Lease Asset Depreciation",
            "statement": ["Lease Asset Depreciation"],
            "types": ["LEASE ASSET DEPRECIATION"],
        },
        {
            # GL 7000 (interest income), 7100 (interest), 7200 (dividends).
            "line": "Interest and fees expense",
            "statement": ["Interest and fees expense"],
            "types": ["INTEREST EXPENSE", "INTEREST INCOME", "DIVIDEND EXPENSE"],
        },
        {
            "line": "Loss/Gain on Asset Disposal",
            "statement": ["Loss/Gain on Asset Disposal"],
            "types": ["LOSS / GAIN ON ASSET DISPOSAL"],
        },
    ],
    # CBL ``statement`` names are row labels on the statement's Data tab
    # (column C), not the Statement of Earnings: that tab's month column adds
    # ROU depreciation into Amortization while its YTD column adds it into
    # Depreciation, so it can't be checked consistently.
    "CBL": [
        {
            # ROU depreciation sits with Depreciation, as in Tableau
            # (LEASE ASSET DEPRECIATION).
            "line": "Depreciation",
            "statement": ["Depreciation expense", "Depreciation expense - ROU"],
            "types": ["DEPRECIATION", "LEASE ASSET DEPRECIATION"],
        },
        {
            "line": "Amortization",
            "statement": ["Amortization expense"],
            "types": ["AMORTISATION"],
        },
        {
            "line": "(Gain) Loss on disposal of asset",
            "statement": ["(Gain) Loss on disposal of asset"],
            "types": ["LOSS / GAIN ON ASSET DISPOSAL"],
        },
        {
            "line": "Interest (income) - Other and Aliv",
            "statement": [
                "Interest (income)- Other",
                "Interest (income) - Aliv",
            ],
            # Statement "Interest (income) expense- Other" + "Interest (income) - Aliv"
            # is built from these GL sub codes. Tableau files 730001 (Govt, taxes,
            # interest and penalties) under OTHER INCOME/LOSS, not INTEREST INCOME,
            # so this line adds the sub codes instead of the GL FS Type.
            "types": ["INTEREST INCOME"],
            "codes": [
                "629017",
                "700002",
                "700003",
                "700004",
                "700005",
                "700006",
                "730001",
            ],
        },
        {
            "line": "Interest expense (IFRS 16)",
            "statement": ["Interest expense"],
            "types": ["INTEREST EXPENSE"],
        },
    ],
}

TOTAL_LINE = "Below the Line"


def canonical(value) -> str:
    import re

    text = str(value or "").upper().replace("&", " AND ")
    text = re.sub(r"[\s\-–]+", " ", text)
    return " ".join(text.split())


def _number(value):
    if value is None or value == "":
        return None
    if isinstance(value, (int, float, Decimal)):
        return float(value)
    text = str(value).strip().replace(",", "").replace("$", "")
    if not text:
        return None
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]
    return float(text)


def round_000(value):
    if value is None:
        return None
    return float(Decimal(str(value)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


# ============================================================
# FINANCIAL STATEMENTS ($000)
# ============================================================


def read_aliv_statement(path, closed_period) -> dict:
    """{"MONTH": {line: value}, "YTD": {...}} from the ALIV P & L_ sheet."""
    from automations.actuals.adaptive_aliv_statement_reader import norm, read_aliv_period

    found = read_aliv_period(path, closed_period)
    result = {"MONTH": {}, "YTD": {}}
    for entry in BELOW_THE_LINE_MAPPINGS["ALIV"]:
        for name in entry["statement"]:
            value = found.get(norm(name))
            if value is None:
                continue
            result["MONTH"][name], result["YTD"][name] = value
    return result


CBL_DATA_TAB = "Data"
CBL_SECTION_START = "OTHER (INCOME) AND EXPENSES"
CBL_SECTION_END = "NET EARNINGS (LOSS) FOR THE PERIOD"
CBL_FIRST_MONTH_COL = 4  # D = Jul
CBL_LAST_MONTH_COL = 15  # O = Jun


def read_cbl_statement(path, closed_period) -> dict:
    """{"MONTH": {line: value}, "YTD": {...}} from the CBL statement's Data tab.

    Row labels are in column C; months run Jul-Jun across D:O with their dates
    in row 3. MONTH is the closed month's column; YTD adds Jul through the
    closed month. Only rows between "Other (Income) and expenses" and
    "Net earnings (loss) for the period" are read, so a label such as
    "Interest expense" can't be picked up from another section."""
    report = load_workbook(Path(path), read_only=True, data_only=True)
    try:
        if CBL_DATA_TAB not in report.sheetnames:
            raise ValueError(f'CBL statement has no "{CBL_DATA_TAB}" tab.')
        rows = list(report[CBL_DATA_TAB].iter_rows(values_only=True))

        def cell(row, col):  # 1-based column
            return row[col - 1] if len(row) >= col else None

        # The statement's own closed month: the "Current Month" column (S on
        # the real file) has that heading in row 3 and the month's date in
        # row 5. Every month column D:O exists all year, so without this a
        # November statement would quietly answer for September.
        header = rows[2] if len(rows) > 2 else ()
        dates = rows[4] if len(rows) > 4 else ()
        statement_month = next(
            (
                cell(dates, col)
                for col in range(CBL_LAST_MONTH_COL + 1, len(header) + 1)
                if canonical(cell(header, col)) == "CURRENT MONTH"
            ),
            None,
        )
        if not isinstance(statement_month, (date, datetime)) or (
            statement_month.year,
            statement_month.month,
        ) != (closed_period.year, closed_period.month):
            raise ValueError(
                "CBL statement period does not match the selected closed month "
                f"(Data tab Current Month is {statement_month!r}, expected {closed_period:%B %Y})."
            )

        month_col = None
        for col in range(CBL_FIRST_MONTH_COL, CBL_LAST_MONTH_COL + 1):
            value = cell(header, col)
            if isinstance(value, (date, datetime)) and (value.year, value.month) == (
                closed_period.year,
                closed_period.month,
            ):
                month_col = col
                break
        if month_col is None:
            raise ValueError(
                "CBL statement Data tab period does not match the selected closed month "
                f"({closed_period:%B %Y} not found in row 3, columns D:O)."
            )

        wanted = {
            canonical(name): name
            for entry in BELOW_THE_LINE_MAPPINGS["CBL"]
            for name in entry["statement"]
        }
        result = {"MONTH": {}, "YTD": {}}
        seen = set()
        in_section = False
        for row in rows:
            heading = canonical(cell(row, 2))
            if heading == CBL_SECTION_START:
                in_section = True
                continue
            if heading == CBL_SECTION_END:
                break
            if not in_section:
                continue
            key = canonical(cell(row, 3))
            if key not in wanted:
                continue
            if key in seen:
                raise ValueError(f"CBL statement line appears twice: {wanted[key]}")
            seen.add(key)
            name = wanted[key]
            month = _number(cell(row, month_col))
            ytd = sum(
                _number(cell(row, col)) or 0.0
                for col in range(CBL_FIRST_MONTH_COL, month_col + 1)
            )
            result["MONTH"][name] = 0.0 if month is None else month
            result["YTD"][name] = ytd
        if not in_section:
            raise ValueError(
                'CBL statement Data tab has no "Other (Income) and expenses" section in column B.'
            )
        return result
    finally:
        report.close()


# ============================================================
# TABLEAU CAPTURE ($)
# ============================================================


SUB_CODE = "GL Sub Segment code"
CODE_PREFIX = "CODE:"


def tableau_type_totals(rows) -> dict:
    """{company: {GL FS Type: Actual}} from a parsed capture (Total rows skipped).

    When the capture also lists GL Sub Segment codes, each code's total is kept
    as well, under "CODE:<code>"."""
    totals: dict = {}
    for row in rows:
        company = canonical(row.get("Company"))
        fs_type = canonical(row.get("GL FS Type"))
        if company not in ("ALIV", "CBL") or not fs_type or fs_type == "TOTAL":
            continue
        code = canonical(row.get(SUB_CODE))
        if code == "TOTAL":
            continue
        value = _number(row.get("_actual"))
        if value is None:
            continue
        bucket = totals.setdefault(company, {})
        bucket[fs_type] = bucket.get(fs_type, 0.0) + value
        if code:
            key = CODE_PREFIX + code
            bucket[key] = bucket.get(key, 0.0) + value
    return totals


def add_sub_code_rows(twb_path, worksheet_name) -> None:
    """Add GL Sub Segment code as the last field on a tab's rows.

    Only the temporary copy is changed. Totals stay the same; the capture then
    also shows which sub codes make up each row. Used by Below the Line and SAC."""
    import re
    import xml.etree.ElementTree as ET

    ET.register_namespace("user", "http://www.tableausoftware.com/xml/user")
    path = Path(twb_path)
    tree = ET.parse(path)
    root = tree.getroot()
    sheet = next(
        (w for w in root.iter("worksheet") if w.get("name") == worksheet_name), None
    )
    if sheet is None:
        raise ValueError(f"Tableau tab not found: {worksheet_name}")
    rows = sheet.find(".//rows")
    text = (rows.text or "") if rows is not None else ""
    if "[none:GL Sub Segment code:nk]" in text:
        return
    fields = list(re.finditer(r"\[([^\[\]]+)\]\.\[[^\[\]]+\]", text))
    if not fields:
        raise ValueError(f"Tableau tab {worksheet_name} has no row fields.")
    last = fields[-1]
    ds_name = last.group(1)
    code = f"[{ds_name}].[none:GL Sub Segment code:nk]"
    rows.text = text[: last.start()] + f"({last.group(0)} / {code})" + text[last.end() :]
    for deps in sheet.iter("datasource-dependencies"):
        if deps.get("datasource") != ds_name:
            continue
        names = {e.get("name") for e in deps}
        if "[GL Sub Segment code]" not in names:
            column = ET.Element(
                "column",
                {
                    "aggregation": "Count",
                    "datatype": "string",
                    "default-type": "nominal",
                    "layered": "true",
                    "name": "[GL Sub Segment code]",
                    "pivot": "key",
                    "role": "dimension",
                    "type": "nominal",
                    "user-datatype": "string",
                    "visual-totals": "Default",
                },
            )
            columns = [i for i, e in enumerate(deps) if e.tag == "column"]
            deps.insert((columns[-1] + 1) if columns else 0, column)
        if "[none:GL Sub Segment code:nk]" not in names:
            instance = ET.Element(
                "column-instance",
                {
                    "column": "[GL Sub Segment code]",
                    "derivation": "None",
                    "name": "[none:GL Sub Segment code:nk]",
                    "pivot": "key",
                    "type": "nominal",
                },
            )
            instances = [i for i, e in enumerate(deps) if e.tag == "column-instance"]
            deps.insert((instances[-1] + 1) if instances else len(deps), instance)
        break
    else:
        raise ValueError(f"Tableau tab {worksheet_name} has no data source for GL Sub Segment code.")
    tree.write(path, encoding="utf-8", xml_declaration=True)


def compare_company(company, statement, tableau) -> list[dict]:
    """Rows for one company and one basis. Amounts in $000.

    ``statement``: {statement line: $000}; ``tableau``: {GL FS Type: $} or None
    when the company was not captured. A GL FS Type that Tableau does not list
    (nothing posted) counts as 0."""
    lines = []
    for entry in BELOW_THE_LINE_MAPPINGS[company]:
        missing = [name for name in entry["statement"] if name not in statement]
        fs = None if missing else sum(statement[name] for name in entry["statement"])
        if tableau is None:
            value = None
        else:
            codes = entry.get("codes")
            if codes and any(k.startswith(CODE_PREFIX) for k in tableau):
                value = sum(tableau.get(CODE_PREFIX + c, 0.0) for c in codes) / 1000
            else:
                value = sum(tableau.get(canonical(t), 0.0) for t in entry["types"]) / 1000
        lines.append(
            {
                "line": entry["line"],
                "fs": None if fs is None else round_000(fs),
                "tableau": None if value is None else round_000(value),
                "types": entry["types"],
                "codes": entry.get("codes"),
                "statement": entry["statement"],
                "missing_statement": missing,
            }
        )
    for item in lines:
        item.update(_status(item["fs"], item["tableau"]))
        if item["missing_statement"]:
            item["note"] = "Statement line not found: " + ", ".join(item["missing_statement"])
    fs_values = [i["fs"] for i in lines]
    tableau_values = [i["tableau"] for i in lines]
    total = {
        "line": TOTAL_LINE,
        "fs": None if None in fs_values else sum(fs_values),
        "tableau": None if None in tableau_values else sum(tableau_values),
        "total": True,
        "allowance": 0.5 * len(lines),
    }
    total.update(_status(total["fs"], total["tableau"], total["allowance"]))
    return lines + [total]


def _status(fs, tableau, allowance=0.0):
    if fs is None or tableau is None:
        return {
            "variance": None,
            "status": "PENDING",
            "note": "Tableau value missing" if tableau is None else "Statement value missing",
        }
    variance = round(tableau - fs, 1)
    if abs(variance) <= TOLERANCE_000 + allowance:
        return {"variance": variance, "status": "PASS", "note": ""}
    direction = "above" if variance > 0 else "below"
    return {
        "variance": variance,
        "status": "REVIEW REQUIRED",
        "note": f"Tableau is ${abs(variance):,.0f}K {direction} the Financial Statement",
    }


# ============================================================
# REPORT
# ============================================================

NAVY = "243F5C"
MONTHLY_COLOR = "5B2C6F"
YTD_COLOR = "145A70"
BAND_FILL = "F7F9FB"
BORDER = Side(style="thin", color="D0D7DE")
AMOUNT_FORMAT = "#,##0;[Red](#,##0);–"
STATUS_COLORS = {
    "PASS": "1E7B34",
    "REVIEW REQUIRED": "B00020",
    "PENDING": "9A6700",
}


def overall_status(compared) -> str:
    statuses = [
        item["status"]
        for basis in compared.values()
        for lines in basis.values()
        for item in lines
    ]
    if any(s == "REVIEW REQUIRED" for s in statuses):
        return "REVIEW REQUIRED"
    if any(s == "PENDING" for s in statuses):
        return "PENDING"
    return "PASS"


SUMMARY_SHEET = "Executive Summary"


def write_executive_summary(workbook, *, title, run_line, scope_line, checks, exceptions):
    """First sheet of a report: overall status, checks counted, exceptions listed.

    ``checks``: [{"group", "check", "statuses": [...]}];
    ``exceptions``: [{"sheet", "line", "check", "status", "note"}]."""
    font = "Aptos"
    ws = workbook.create_sheet(SUMMARY_SHEET, 0)
    ws.sheet_view.showGridLines = False
    all_statuses = [s for c in checks for s in c["statuses"]]
    if any(s == "REVIEW REQUIRED" for s in all_statuses):
        overall = "REVIEW REQUIRED"
    elif any(s != "PASS" for s in all_statuses) or not all_statuses:
        overall = "PENDING"
    else:
        overall = "PASS"
    ws["A1"] = title
    ws["A1"].font = Font(name=font, size=16, bold=True, color="FFFFFF")
    for col in range(1, 7):
        ws.cell(1, col).fill = PatternFill("solid", fgColor=NAVY)
    ws["A2"] = run_line
    ws["A2"].font = Font(name=font, size=10, color="404040")
    ws["A3"] = scope_line
    ws["A3"].font = Font(name=font, size=9, italic=True, color="595959")
    ws["A5"] = f"OVERALL VALIDATION STATUS: {overall}"
    ws["A5"].font = Font(name=font, size=13, bold=True, color=STATUS_COLORS.get(overall, "404040"))
    if overall != "PASS":
        ws["A5"].fill = PatternFill("solid", fgColor="FFF2CC")
    row = 7
    ws.cell(row, 1, "VALIDATION CHECKS")
    headers = ["Area", "Check", "Passed", "Review Required", "Pending"]
    for col, text in enumerate(headers, 1):
        ws.cell(row + 1, col, text)
    for r in (row, row + 1):
        for col in range(1, 7):
            ws.cell(r, col).fill = PatternFill("solid", fgColor=YTD_COLOR)
            ws.cell(r, col).font = Font(name=font, size=10, bold=True, color="FFFFFF")
    row += 2
    for check in checks:
        statuses = check["statuses"]
        values = [
            check["group"],
            check["check"],
            statuses.count("PASS"),
            statuses.count("REVIEW REQUIRED"),
            sum(s not in ("PASS", "REVIEW REQUIRED") for s in statuses),
        ]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row, col, value)
            cell.font = Font(name=font, size=10)
            cell.border = Border(bottom=BORDER)
        row += 1
    row += 1
    ws.cell(row, 1, "EXCEPTIONS REQUIRING REVIEW")
    for col, text in enumerate(["Sheet", "Statement Line", "Check", "Status", "Note"], 1):
        ws.cell(row + 1, col, text)
    for r in (row, row + 1):
        for col in range(1, 7):
            ws.cell(r, col).fill = PatternFill("solid", fgColor=MONTHLY_COLOR)
            ws.cell(r, col).font = Font(name=font, size=10, bold=True, color="FFFFFF")
    row += 2
    items = exceptions or [
        {"sheet": "", "line": "", "check": "", "status": "", "note": "No exceptions: every check passed."
         if overall == "PASS" else "No variances outside tolerance; some checks are still pending."}
    ]
    for item in items:
        values = [item["sheet"], item["line"], item["check"], item["status"], item["note"]]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row, col, value)
            cell.font = Font(
                name=font,
                size=10,
                bold=col == 4,
                color=STATUS_COLORS.get(value, "000000") if col == 4 else "000000",
            )
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = Border(bottom=BORDER)
        row += 1
    for letter, width in zip("ABCDEF", (26, 34, 22, 18, 60, 4)):
        ws.column_dimensions[letter].width = width
    return overall


def write_report(path, compared, closed_period, forecast_type, forecast_start, run_at=None):
    """Write the Below the Line report (one sheet per company, $000)."""
    run_at = run_at or datetime.now()
    workbook = Workbook()
    workbook.remove(workbook.active)
    font = "Aptos"
    for company in ("ALIV", "CBL"):
        ws = workbook.create_sheet(f"{company} Below the Line")
        ws.sheet_view.showGridLines = False
        ws["A1"] = f"{company} BELOW THE LINE — ACTUALS VALIDATION"
        ws["A1"].font = Font(name=font, size=16, bold=True, color="FFFFFF")
        for col in range(1, 12):
            ws.cell(1, col).fill = PatternFill("solid", fgColor=NAVY)
        start = forecast_start
        if isinstance(start, (date, datetime)):
            start = f"{start:%Y-%m-%d}"
        ws["A2"] = (
            f"Closed period: {closed_period:%B %Y}  |  Forecast: {forecast_type} from {start}"
            f"  |  Run: {run_at:%Y-%m-%d %H:%M}  |  By: {getpass.getuser()}"
        )
        ws["A2"].font = Font(name=font, size=10, color="404040")
        ws["A3"] = (
            "All amounts in $000. Tableau = Cable Bahamas Group_Below the Line.twb, "
            f"tab \"{TABLEAU_TAB}\" (one source; there is no consolidated workbook). "
            "Variance = Tableau − Financial Statement. Variance and Status are live "
            "Excel formulas. PASS when the variance is within the tolerance in K4 "
            "(the total also allows 0.5 per line for rounding)."
        )
        ws["A3"].font = Font(name=font, size=9, italic=True, color="595959")
        ws["J4"] = "Tolerance (± $000)"
        ws["K4"] = TOLERANCE_000
        ws["J4"].font = Font(name=font, size=10, bold=True)
        ws["J4"].alignment = Alignment(horizontal="right")
        ws["K4"].font = Font(name=font, size=10, bold=True)
        # Band headers
        ws.merge_cells("B5:F5")
        ws.merge_cells("G5:K5")
        ws["B5"] = f"MONTHLY — {closed_period:%B %Y}"
        ws["G5"] = f"YEAR TO DATE — {closed_period:%B %Y}"
        for cell, color in (("B5", MONTHLY_COLOR), ("G5", YTD_COLOR)):
            ws[cell].font = Font(name=font, size=11, bold=True, color="FFFFFF")
            ws[cell].alignment = Alignment(horizontal="center")
        for col in range(2, 12):
            ws.cell(5, col).fill = PatternFill(
                "solid", fgColor=MONTHLY_COLOR if col <= 6 else YTD_COLOR
            )
        headers = [
            "Financial Statement Line",
            "Financial Statement",
            "Tableau",
            "Variance\nTableau − FS",
            "Status",
            "Notes",
            "Financial Statement",
            "Tableau",
            "Variance\nTableau − FS",
            "Status",
            "Notes",
        ]
        for col, text in enumerate(headers, 1):
            cell = ws.cell(6, col, text)
            cell.font = Font(name=font, size=10, bold=True, color="FFFFFF")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.fill = PatternFill(
                "solid",
                fgColor=NAVY if col == 1 else (MONTHLY_COLOR if col <= 6 else YTD_COLOR),
            )
        ws.row_dimensions[6].height = 36
        month_lines = compared["MONTH"][company]
        ytd_lines = compared["YTD"][company]
        first = 7
        for offset, (month, ytd) in enumerate(zip(month_lines, ytd_lines)):
            row = first + offset
            is_total = month.get("total")
            ws.cell(row, 1, month["line"])
            for fs_col, tab_col, var_col, status_col, note_col, item in (
                (2, 3, 4, 5, 6, month),
                (7, 8, 9, 10, 11, ytd),
            ):
                fs_letter = get_column_letter(fs_col)
                tab_letter = get_column_letter(tab_col)
                var_letter = get_column_letter(var_col)
                if is_total:
                    count = len(month_lines) - 1
                    for col, letter in ((fs_col, fs_letter), (tab_col, tab_letter)):
                        values = [l[("fs" if col == fs_col else "tableau")] for l in (month_lines if item is month else ytd_lines)[:-1]]
                        if None in values:
                            ws.cell(row, col, None)
                        else:
                            ws.cell(row, col, f"=SUM({letter}{first}:{letter}{row - 1})")
                    tolerance = f"($K$4+{0.5 * count})"
                else:
                    ws.cell(row, fs_col, item["fs"])
                    ws.cell(row, tab_col, item["tableau"])
                    tolerance = "$K$4"
                ws.cell(
                    row,
                    var_col,
                    f'=IF(OR({fs_letter}{row}="",{tab_letter}{row}=""),"",{tab_letter}{row}-{fs_letter}{row})',
                )
                ws.cell(
                    row,
                    status_col,
                    f'=IF({var_letter}{row}="","PENDING",IF(ABS({var_letter}{row})<={tolerance},"PASS","REVIEW REQUIRED"))',
                )
                ws.cell(row, note_col, item.get("note") or "")
                for col in (fs_col, tab_col, var_col):
                    ws.cell(row, col).number_format = AMOUNT_FORMAT
                status = ws.cell(row, status_col)
                status.font = Font(
                    name=font, size=10, bold=True, color=STATUS_COLORS.get(item["status"], "404040")
                )
                status.alignment = Alignment(horizontal="center")
            for col in range(1, 12):
                cell = ws.cell(row, col)
                if col not in (5, 10):
                    cell.font = Font(name=font, size=10, bold=bool(is_total))
                cell.border = Border(bottom=BORDER, top=Side(style="medium", color="7F8C8D") if is_total else None)
                if col in (6, 11):
                    cell.alignment = Alignment(wrap_text=True, vertical="center")
                if offset % 2 and not is_total:
                    cell.fill = PatternFill("solid", fgColor=BAND_FILL)
            ws.row_dimensions[row].height = 30
        widths = {"A": 38, "B": 14, "C": 14, "D": 14, "E": 18, "F": 34, "G": 14, "H": 14, "I": 14, "J": 18, "K": 34}
        for letter, width in widths.items():
            ws.column_dimensions[letter].width = width
        ws.freeze_panes = "B7"
    path = Path(path)
    checks, exceptions = [], []
    for company in ("ALIV", "CBL"):
        for basis, label in (("MONTH", "Monthly"), ("YTD", "Year to Date")):
            lines = [i for i in compared[basis][company] if not i.get("total")]
            checks.append({"group": company, "check": label, "statuses": [i["status"] for i in lines]})
            for item in lines:
                if item["status"] != "PASS":
                    exceptions.append({
                        "sheet": f"{company} Below the Line",
                        "line": item["line"],
                        "check": label,
                        "status": item["status"],
                        "note": item.get("note") or "",
                    })
    write_executive_summary(
        workbook,
        title="BELOW THE LINE — EXECUTIVE SUMMARY",
        run_line=(
            f"Closed period: {closed_period:%B %Y}  |  Forecast: {forecast_type} from {start}"
            f"  |  Run: {run_at:%Y-%m-%d %H:%M}  |  By: {getpass.getuser()}"
        ),
        scope_line=(
            "Financial statements vs Cable Bahamas Group_Below the Line.twb "
            f"(\"{TABLEAU_TAB}\"). Amounts in $000; tolerance ±{TOLERANCE_000:g}."
        ),
        checks=checks,
        exceptions=exceptions,
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


# ============================================================
# LIVE RUN
# ============================================================


def _capture_note(exc) -> str:
    """Report note for a failed capture: Tableau's own message when it says what went wrong."""
    from shared.friendly_errors import explain

    text = str(exc)
    if isinstance(exc, RuntimeError) and "Tableau" in text:
        return f"Tableau could not copy the tab ({text.rstrip('.')}). Run the validation again." if "Crosstab" in text else text
    return explain(exc)


def capture_with_reopen(*, capture, opener, closer, tab, workbook, wait_seconds, label):
    """Copy the tab's crosstab; on failure retry, then close, reopen and try once more.

    Tableau sometimes shows the Copy menu before Crosstab is ready (seen on
    ALIV Corporate SAC, Monthly). The workbook stays open afterwards; the
    caller closes it."""
    try:
        return capture(worksheet_name=tab, tableau_workbook_path=str(workbook))
    except RuntimeError as first_error:
        print(f"{label}: capture failed ({first_error}); retrying.", flush=True)
    tableau_source.desktop_wait(max(wait_seconds, 5) if wait_seconds else 0)
    try:
        return capture(worksheet_name=tab, tableau_workbook_path=str(workbook))
    except RuntimeError as second_error:
        print(f"{label}: capture failed again ({second_error}); reopening the workbook.", flush=True)
    try:
        closer(tableau_workbook_path=str(workbook))
    except Exception as close_exc:
        print(f"{label}: close warning: {close_exc}", flush=True)
    tableau_source.desktop_wait(max(wait_seconds, 5) if wait_seconds else 0)
    opener(tableau_workbook_path=str(workbook))
    if wait_seconds:
        tableau_source.desktop_wait(wait_seconds * 2)
    return capture(worksheet_name=tab, tableau_workbook_path=str(workbook))


def run_live_below_the_line_validation(
    *,
    tableau_workbook_path,
    aliv_fs_path,
    cbl_fs_path,
    output_paths,
    closed_period,
    tableau_settings=None,
    capture=None,
    opener=None,
    closer=None,
    wait_seconds=8,
):
    from automations.actuals.crosstab_audit import append_crosstab
    from automations.actuals.revenue_validation_service import (
        parse_capture,
        prepare_revenue_copy,
        resolve_worksheet,
        revenue_forecast_settings,
    )
    from shared.friendly_errors import explain
    from shared.tableau_temp_copies import temp_twb_path

    if capture is None:
        from automations.actuals.tableau_desktop_export_service import (
            get_tableau_crosstab_text,
        )

        capture = get_tableau_crosstab_text
    if opener is None:
        from automations.forecast.tableau_service import open_tableau_workbook

        opener = open_tableau_workbook
    if closer is None:
        from automations.actuals.tableau_desktop_close_service import (
            close_tableau_forecast_workbook,
        )

        closer = close_tableau_forecast_workbook

    source = Path(tableau_workbook_path or "")
    if not source.is_file() or source.suffix.lower() != ".twb":
        raise ValueError("Select the Below the Line TWB (Cable Bahamas Group_Below the Line.twb).")
    tab = resolve_worksheet(source, TABLEAU_TAB)
    statements = {
        "ALIV": read_aliv_statement(aliv_fs_path, closed_period),
        "CBL": read_cbl_statement(cbl_fs_path, closed_period),
    }
    tag = closed_period.strftime("%Y-%m")
    folder = Path(output_paths.get("below_the_line") or Path(output_paths["month_folder"]) / AREA)
    folder.mkdir(parents=True, exist_ok=True)
    raw = Path(output_paths["tableau_raw_copies"]) / f"Below_the_Line_Actuals_{uuid4().hex[:8]}"
    raw.mkdir(parents=True, exist_ok=True)
    audit = raw / "Below_the_Line_Actuals_Crosstabs.xlsx"
    captured = {}
    notes = []
    filters_used = []
    for sequence, basis in enumerate(("MONTH", "YTD"), 1):
        temporary = temp_twb_path(source, f"BTL_{basis}")
        opened = False
        try:
            shutil.copy2(source, temporary)
            filters = prepare_revenue_copy(
                temporary, temporary, [tab], closed_period, basis, tableau_settings
            )
            add_sub_code_rows(temporary, tab)
            filters_used.append({"Basis": basis, "Workbook": source.name, **filters})
            print(f"Below the Line {basis}: {filters}", flush=True)
            opener(tableau_workbook_path=str(temporary))
            opened = True
            if wait_seconds:
                tableau_source.desktop_wait(wait_seconds)
            text = capture_with_reopen(
                capture=capture,
                opener=opener,
                closer=closer,
                tab=tab,
                workbook=temporary,
                wait_seconds=wait_seconds,
                label=f"Below the Line {basis}",
            )
            (raw / f"{sequence:03d}_Below_the_Line_{basis}.txt").write_text(text, encoding="utf-8")
            rows = parse_capture(text, basis, closed_period)
            append_crosstab(
                audit,
                [{k: v for k, v in r.items() if not k.startswith("_")} for r in rows],
                source=source,
                tab=tab,
                company="ALIV+CBL",
                area=AREA,
                basis=basis,
                sequence=sequence,
                filters=filters,
            )
            captured[basis] = tableau_type_totals(rows)
            for company in ("ALIV", "CBL"):
                print(f"Below the Line {basis} {company}: {captured[basis].get(company)}", flush=True)
        except Exception as exc:
            notes.append(f"{basis}: {_capture_note(exc)}")
            print(f"Below the Line {basis}: capture failed: {exc}", flush=True)
        finally:
            if opened:
                try:
                    closer(tableau_workbook_path=str(temporary))
                except Exception as close_exc:
                    print(f"Below the Line: close warning: {close_exc}", flush=True)
            try:
                temporary.unlink()
            except OSError:
                pass
    compared = {
        basis: {
            company: compare_company(
                company,
                statements[company][basis],
                captured.get(basis, {}).get(company) if basis in captured else None,
            )
            for company in ("ALIV", "CBL")
        }
        for basis in ("MONTH", "YTD")
    }
    for note in notes:
        basis = note.split(":", 1)[0]
        for company in ("ALIV", "CBL"):
            for item in compared[basis][company]:
                if item["tableau"] is None:
                    item["note"] = note
    forecast_start, forecast_type = revenue_forecast_settings(closed_period, tableau_settings)
    report = folder / f"Below_the_Line_Actuals_Validation_{tag}.xlsx"
    write_report(report, compared, closed_period, forecast_type, forecast_start)
    status = overall_status(compared)
    log = Path(output_paths["logs"]) / f"Below_the_Line_Validation_{tag}_{datetime.now():%Y%m%d_%H%M%S}.log"
    log.parent.mkdir(parents=True, exist_ok=True)
    log.write_text(
        "\n".join(
            [f"Below the Line actuals: {tag}", f"Overall: {status}", f"Report: {report}", f"Crosstabs: {audit}"]
            + notes
        ),
        encoding="utf-8",
    )
    print(f"Below the Line: report saved: {report}", flush=True)
    return {
        "area": AREA,
        "overall_status": status,
        "validation_workbook": str(report),
        "final_report": str(report),
        "raw_tableau_workbook": str(audit),
        "log_file": str(log),
        "forecast_start": forecast_start,
        "forecast_type": forecast_type,
        "filters_used": filters_used,
        "capture_notes": notes,
        "companies": compared,
    }
