"""Step 1 makes each new month's workbook an empty template.

Layout matches the real forecast tabs: an Excel Table whose heading row has
Forecast Type, account columns, Jul-Jun dates, Grand Total and Comments, then
the lines, then a total row of SUM formulas.
"""

from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table

from automations.forecast.excel_service import (
    create_forecast_refresh,
    populate_forecast_sheet_from_tableau_rows,
)

ACCOUNT_HEADERS = ["Forecast Type", "Bus Code Name", "Company", "GL FS Category",
                   "GL Account Mapping", "GL Sub", "GL Sub Account Description"]
MONTHS = [datetime(2026, m, 1) for m in range(7, 13)] + [datetime(2027, m, 1) for m in range(1, 7)]
FIRST_MONTH_COL = len(ACCOUNT_HEADERS) + 1          # H
GT_COL = FIRST_MONTH_COL + 12                        # T
COMMENTS_COL = GT_COL + 1                            # U
H, S, T = (get_column_letter(c) for c in (FIRST_MONTH_COL, GT_COL - 1, GT_COL))


def _tab(wb, title, lines, table_name):
    ws = wb.create_sheet(title)
    # Excel Table headings are text ("Jul-26"), as in the real workbooks.
    ws.append(ACCOUNT_HEADERS + [d.strftime("%b-%y") for d in MONTHS] + ["Grand Total", "Comments"])
    for n in range(lines):
        row = n + 2
        ws.append(
            ["FY27 Forecast_102026", "BUS", "Co", "OPEX", "Map", f"60{n:02d}", f"Account {n}"]
            + [100 * (n + 1)] * 12
            + [f"=SUM({H}{row}:{S}{row})", f"note {n}"]
        )
    total = lines + 2
    ws.append([None] * 7 + [f"=SUM({get_column_letter(c)}2:{get_column_letter(c)}{total - 1})"
                            for c in range(FIRST_MONTH_COL, GT_COL + 1)])
    ws.add_table(Table(displayName=table_name, ref=f"A1:{get_column_letter(COMMENTS_COL)}{total}"))
    return ws


def _workbook(path, tabs=(("ALIV", 4), ("BUS2", 2))):
    wb = Workbook()
    wb.remove(wb.active)
    for i, (title, lines) in enumerate(tabs):
        _tab(wb, title, lines, f"T{i}")
    notes = wb.create_sheet("Notes")
    notes["A1"] = "Read me"
    notes["A2"] = "Keep this text"
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def _make(tmp_path, name="FY27 OPEX Legal"):
    source, out = tmp_path / "Oct", tmp_path / "Nov"
    _workbook(source / f"{name}_Oct Forecast.xlsx")
    result = create_forecast_refresh(source, out, "FY27", 11, 2026)
    assert result["files_created"] == 1 and not result["failures"], result
    return result, out / f"{name}_Nov Forecast.xlsx"


def test_every_tab_is_an_empty_template(tmp_path):
    result, path = _make(tmp_path)
    wb = load_workbook(path)
    for title in ("ALIV", "BUS2"):
        ws = wb[title]
        # Headings untouched.
        assert [ws.cell(1, c).value for c in range(1, 8)] == ACCOUNT_HEADERS
        assert ws.cell(1, GT_COL).value == "Grand Total"
        # One blank line: Forecast Type and the row's Grand Total formula only.
        assert ws["A2"].value == "FY27 Forecast_112026"
        assert all(ws.cell(2, c).value is None for c in range(2, GT_COL))
        assert ws.cell(2, COMMENTS_COL).value is None
        assert ws.cell(2, GT_COL).value == f"=SUM({H}2:{S}2)"
        # Total row right under it, column totals pointed at the blank line.
        assert ws["H3"].value == "=SUM(H2:H2)"
        assert ws.cell(3, GT_COL).value == f"=SUM({T}2:{T}2)"
        assert ws.max_row == 3
        # Table shrunk to heading + blank line + total row.
        (table,) = ws.tables.values()
        assert table.ref == f"A1:{get_column_letter(COMMENTS_COL)}3"
    # A tab without a Forecast Type heading is left exactly as it was.
    assert wb["Notes"]["A2"].value == "Keep this text"
    assert result["worksheets_updated"] == 2
    assert result["warnings"] == []
    audit = result["formula_audits"][0]
    assert audit["formulas_preserved"] and audit["source_formula_count"] == 2 * (1 + 13)


def test_step4_fills_the_blank_template_and_the_table_grows(tmp_path):
    _, path = _make(tmp_path, "FY27 Revenue")
    rows = [
        {"Bus Code Name": "B", "GL Sub": f"40{n}", "GL Sub Account Description": f"Rev {n}",
         **{d.strftime("%b-%y"): 10 * (n + 1) for d in MONTHS}}
        for n in range(5)
    ]
    result = populate_forecast_sheet_from_tableau_rows(path, "ALIV", rows, "FY27")
    assert result["revenue_sign_rule"] is True
    ws = load_workbook(path)["ALIV"]
    assert ws["A6"].value == "FY27 Forecast_112026"
    assert ws["H2"].value == -10  # revenue sign flip still done by the app
    assert ws.cell(6, GT_COL).value == f"=SUM({H}6:{S}6)"  # row totals filled down
    assert ws["H7"].value == "=SUM(H2:H6)"  # column totals cover every line
    (table,) = ws.tables.values()
    assert table.ref == f"A1:{get_column_letter(COMMENTS_COL)}7"


def test_a_typed_over_grand_total_gets_its_formula_back(tmp_path):
    source, out = tmp_path / "Oct", tmp_path / "Nov"
    path = _workbook(source / "FY27 OPEX HR_Oct Forecast.xlsx", tabs=(("HR", 3),))
    wb = load_workbook(path)
    wb["HR"].cell(2, GT_COL).value = 1200  # pasted as a value
    wb.save(path)
    create_forecast_refresh(source, out, "FY27", 11, 2026)
    ws = load_workbook(out / "FY27 OPEX HR_Nov Forecast.xlsx")["HR"]
    assert ws.cell(2, GT_COL).value == f"=SUM({H}2:{S}2)"
