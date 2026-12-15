"""Below the Line: statements vs the one Tableau summary tab (both companies)."""
from datetime import date, datetime
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from automations.actuals import below_the_line_validation_service as btl

OCT = date(2026, 10, 1)

# October 2026 statements ($000).
ALIV_STATEMENT = {
    "Depreciation": (1093.01737, 4231.94581),
    "Lease Asset Depreciation": (253.59536, 1024.3534),
    "License Amortization": (354.21567, 1416.0),
    "Interest and fees expense": (2017.78404, 8078.52919),
    "Loss/Gain on Asset Disposal": (0, 0),
}
# CBL statement rows as labelled on the statement's Data tab (column C).
CBL_STATEMENT = {
    "Depreciation expense": (3523.57612, 13973.77448),
    "Depreciation expense - ROU": (0, 0),
    "Amortization expense": (72.408, 289.632),
    "(Gain) Loss on disposal of asset": (-8.78874, -53.38874),
    "Interest (income)- Other": (-26.81386, -428.66226),
    "Interest (income) - Aliv": (-404.24196, -1685.71696),
    "Interest expense": (201.61156, 843.33197),
}


def _capture(month: bool) -> str:
    """The summary tab as Tableau copies it (Company shown once per block)."""
    def row(*cells):
        return "\t".join(str(c) for c in cells)

    if month:
        aliv = [
            ("AMORTISATION", "855,534"),
            ("DEPRECIATION", "591,699"),
            ("DIVIDEND EXPENSE", "857,757"),
            ("INTEREST EXPENSE", "1,160,102"),
            ("INTEREST INCOME", "-74"),
            ("LEASE ASSET DEPRECIATION", "253,595"),
            ("LOSS / GAIN ON ASSET DISPOSAL", "0"),
        ]
        cbl = [
            ("AMORTISATION", "72,408"),
            ("DEPRECIATION", "3,523,576"),
            ("DIVIDEND EXPENSE", "1,077,977"),
            ("INTEREST EXPENSE", "201,612"),
            ("INTEREST INCOME", "-431,056"),
            ("LOSS / GAIN ON ASSET DISPOSAL", "-8,789"),
        ]
    else:
        aliv = [
            ("AMORTISATION", "3,327,897"),
            ("DEPRECIATION", "2,320,049"),
            ("DIVIDEND EXPENSE", "3,368,102"),
            ("INTEREST EXPENSE", "4,710,930"),
            ("INTEREST INCOME", "-503"),
            ("LEASE ASSET DEPRECIATION", "1,024,353"),
        ]
        cbl = [
            ("AMORTISATION", "289,632"),
            ("DEPRECIATION", "13,973,774"),
            ("INTEREST EXPENSE", "843,332"),
            ("INTEREST INCOME", "-2,114,379"),
            ("LOSS / GAIN ON ASSET DISPOSAL", "-53,389"),
        ]
    lines = [row("Company", "GL FS Type", "Actual YTD", "Budget YTD", "Var YTD $")]
    for company, items in (("ALIV", aliv), ("CBL", cbl)):
        for i, (fs_type, value) in enumerate(items):
            lines.append(row(company if i == 0 else "", fs_type, value, "1", "0"))
        lines.append(row("", "Total", "999,999,999", "1", "0"))
    lines.append(row("Grand Total", "", "999,999,999", "1", "0"))
    return "\n".join(lines)


def _aliv_fs(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "P & L_"
    ws["D1"] = datetime(2026, 10, 1)
    ws["B4"] = "October"
    ws["B5"] = "in ($) 000s"
    for col, text in zip("CDEFGHIJK", ["Actual ", "Budget", "Prior Year", "Variance", "Actual ", "Budget", "Variance", "Prior Year", "Variance"]):
        ws[f"{col}5"] = text
    ws["C3"] = "Actual vs. Budget"
    ws["H3"] = "Actual vs. Budget YTD"
    for i, (label, (month, ytd)) in enumerate(ALIV_STATEMENT.items(), 46):
        ws[f"B{i}"] = label
        ws[f"C{i}"] = month
        ws[f"D{i}"] = 0
        ws[f"G{i}"] = ytd
        ws[f"H{i}"] = 0
    wb.save(path)
    return path


def _cbl_fs(path, statement=None, month=10, soe_amortization=None):
    """A CBL statement shaped like the real one: Data tab, labels in C, months
    Jul..Jun in D:O (dates in row 3). The closed month's value goes in its own
    column and the rest of the YTD in July, so YTD = sum Jul..closed month."""
    statement = statement or CBL_STATEMENT
    wb = Workbook()
    soe = wb.active
    soe.title = "Statement of Earnings"
    # A misleading Statement of Earnings value the reader must ignore.
    soe["B51"] = "Amortization"
    soe["D51"] = soe_amortization
    ws = wb.create_sheet("Data")
    for i, col in enumerate("DEFGHIJKLMNO"):
        m = 7 + i
        ws[f"{col}3"] = datetime(2026 + (m > 12), (m - 1) % 12 + 1, 1)
    month_col = "DEFGHIJKLMNO"[(month - 7) % 12]
    ws["S3"] = "Current Month "
    ws["S5"] = datetime(2026 + (month < 7), month, 1)
    # Same label outside the section: must not be read.
    ws["C60"] = "Interest expense"
    ws["D60"] = 999999
    ws["B94"] = "Other (Income) and expenses"
    for i, (label, (value, ytd)) in enumerate(statement.items(), 95):
        ws[f"C{i}"] = label
        ws[f"{month_col}{i}"] = value
        if month_col != "D":
            ws[f"D{i}"] = ytd - value
    ws["B107"] = "Net earnings (loss) for the period"
    ws["C110"] = "Interest expense"
    ws["D110"] = 999999
    wb.save(path)
    return path


def test_cbl_statement_lines_are_read_from_data_tab(tmp_path):
    values = btl.read_cbl_statement(_cbl_fs(tmp_path / "cbl.xlsx"), OCT)
    assert values["MONTH"]["Interest (income) - Aliv"] == pytest.approx(-404.24196)
    assert values["YTD"]["Depreciation expense"] == pytest.approx(13973.77448)
    # The section bounds keep the out-of-section "Interest expense" rows out.
    assert values["MONTH"]["Interest expense"] == pytest.approx(201.61156)


def test_cbl_november_rou_goes_to_depreciation_not_amortization(tmp_path):
    # November 2026: the Statement of Earnings showed Amortization 157
    # (72 amortization + 85 ROU). The Data tab rows put ROU with Depreciation.
    nov = {
        **CBL_STATEMENT,
        "Depreciation expense": (3330.90105, 16690.09434),
        "Depreciation expense - ROU": (84.92566, 699.50685),
        "Amortization expense": (72.408, 362.04),
    }
    path = _cbl_fs(tmp_path / "cbl.xlsx", nov, month=11, soe_amortization=157.33366)
    values = btl.read_cbl_statement(path, date(2026, 11, 1))
    tableau = {"DEPRECIATION": 3_330_901, "LEASE ASSET DEPRECIATION": 83_700, "AMORTISATION": 72_408}
    by_line = {i["line"]: i for i in btl.compare_company("CBL", values["MONTH"], tableau)}
    assert by_line["Depreciation"]["fs"] == 3416
    assert by_line["Depreciation"]["status"] == "PASS"
    assert by_line["Amortization"]["fs"] == 72
    assert by_line["Amortization"]["status"] == "PASS"
    assert values["YTD"]["Depreciation expense - ROU"] == pytest.approx(699.50685)


def test_cbl_statement_for_another_month_is_refused(tmp_path):
    with pytest.raises(ValueError, match="does not match"):
        btl.read_cbl_statement(_cbl_fs(tmp_path / "cbl.xlsx"), date(2026, 9, 1))


def test_type_totals_skip_total_rows_and_fill_company():
    from automations.actuals.revenue_validation_service import parse_capture

    rows = parse_capture(_capture(True), "MONTH", OCT)
    totals = btl.tableau_type_totals(rows)
    assert totals["ALIV"]["DEPRECIATION"] == 591699
    assert totals["CBL"]["INTEREST INCOME"] == -431056
    assert "TOTAL" not in totals["ALIV"]


def test_october_lines_pass():
    from automations.actuals.revenue_validation_service import parse_capture

    totals = btl.tableau_type_totals(parse_capture(_capture(True), "MONTH", OCT))
    aliv = btl.compare_company("ALIV", {k: v[0] for k, v in ALIV_STATEMENT.items()}, totals["ALIV"])
    by_line = {i["line"]: i for i in aliv}
    # 1,093 + 354 = 1,447 vs DEPRECIATION 591,699 + AMORTISATION 855,534.
    assert by_line["Depreciation and License Amortization"]["fs"] == 1447
    assert by_line["Depreciation and License Amortization"]["tableau"] == 1447
    # INTEREST EXPENSE + INTEREST INCOME + DIVIDEND EXPENSE = 2,017,785.
    assert by_line["Interest and fees expense"]["tableau"] == 2018
    assert all(i["status"] == "PASS" for i in aliv)
    cbl = btl.compare_company("CBL", {k: v[0] for k, v in CBL_STATEMENT.items()}, totals["CBL"])
    by_line = {i["line"]: i for i in cbl}
    # Interest income Other -26.8 + Aliv -404.2 = -431.
    assert by_line["Interest (income) - Other and Aliv"]["fs"] == -431
    assert all(i["status"] == "PASS" for i in cbl)


def test_type_not_listed_counts_as_zero_and_difference_is_flagged():
    lines = btl.compare_company(
        "CBL",
        {k: v[0] for k, v in CBL_STATEMENT.items()},
        {"DEPRECIATION": 3_400_000, "AMORTISATION": 72_408, "INTEREST EXPENSE": 201_612, "INTEREST INCOME": -431_056},
    )
    by_line = {i["line"]: i for i in lines}
    assert by_line["(Gain) Loss on disposal of asset"]["tableau"] == 0
    assert by_line["(Gain) Loss on disposal of asset"]["status"] == "REVIEW REQUIRED"
    assert by_line["Depreciation"]["variance"] == -124
    assert "below" in by_line["Depreciation"]["note"]


def test_missing_capture_leaves_lines_pending():
    lines = btl.compare_company("ALIV", {k: v[0] for k, v in ALIV_STATEMENT.items()}, None)
    assert {i["status"] for i in lines} == {"PENDING"}


def test_live_run_writes_report(tmp_path, monkeypatch):
    twb = tmp_path / "Cable Bahamas Group_Below the Line.twb"
    twb.write_text("<workbook/>", encoding="utf-8")
    monkeypatch.setattr(
        "automations.actuals.revenue_validation_service.resolve_worksheet",
        lambda path, wanted: wanted,
    )
    seen = []

    def fake_prepare(source, destination, tabs, closed_period, basis, tableau_settings=None):
        seen.append(basis)
        return {"Basis": basis}

    monkeypatch.setattr(
        "automations.actuals.revenue_validation_service.prepare_revenue_copy", fake_prepare
    )
    monkeypatch.setattr(btl, "add_sub_code_rows", lambda path, tab: None)
    monkeypatch.setattr(btl, "read_aliv_statement", lambda path, period: {
        "MONTH": {k: v[0] for k, v in ALIV_STATEMENT.items()},
        "YTD": {k: v[1] for k, v in ALIV_STATEMENT.items()},
    })
    monkeypatch.setattr(
        "shared.tableau_temp_copies.tableau_temp_folder", lambda: tmp_path
    )
    paths = {
        "below_the_line": tmp_path / "out",
        "tableau_raw_copies": tmp_path / "raw",
        "logs": tmp_path / "logs",
    }
    result = btl.run_live_below_the_line_validation(
        tableau_workbook_path=twb,
        aliv_fs_path=tmp_path / "aliv.xlsx",
        cbl_fs_path=_cbl_fs(tmp_path / "cbl.xlsx"),
        output_paths=paths,
        closed_period=OCT,
        tableau_settings={"forecast_start": "2026-11-01", "forecast_type": "FY27 Forecast_102026"},
        capture=lambda worksheet_name, tableau_workbook_path: _capture(seen[-1] == "MONTH"),
        opener=lambda tableau_workbook_path: None,
        closer=lambda tableau_workbook_path: None,
        wait_seconds=0,
    )
    assert seen == ["MONTH", "YTD"]
    assert result["overall_status"] == "PASS", result["companies"]
    report = load_workbook(result["final_report"])
    assert report.sheetnames == ["Executive Summary", "ALIV Below the Line", "CBL Below the Line"]
    assert report["Executive Summary"]["A5"].value == "OVERALL VALIDATION STATUS: PASS"
    sheet = report["CBL Below the Line"]
    assert sheet["A7"].value == "Depreciation"
    assert sheet["B7"].value == 3524 and sheet["C7"].value == 3524
    assert sheet["G7"].value == 13974
    assert sheet["A12"].value == "Below the Line"
    assert str(sheet["B12"].value).startswith("=SUM(")
    assert not list(Path(tmp_path).glob("*_BTL_*.twb"))  # temp copies removed


def test_output_folders_include_below_the_line(tmp_path):
    from automations.actuals.validation_output_folders import create_validation_output_folders

    paths = create_validation_output_folders(tmp_path, OCT)
    assert paths["below_the_line"].name == "Below the Line"


def _sub_code_capture() -> str:
    """CBL October with GL Sub Segment code under GL FS Type (as the app now captures)."""
    lines = [
        "Company\tGL FS Type\tGL Sub Segment code\tActual YTD",
        "CBL\tINTEREST INCOME\t700003\t-126,891",
        "\t\t700005\t-1,442",
        "\t\t700006\t-402,800",
        "\tOTHER INCOME/LOSS\t725002\t-23,144",
        "\t\t730001\t100,077",
        "\tTotal\t\t-453,200",
        "Grand Total\t\t\t-453,200",
    ]
    return "\n".join(lines)


def test_cbl_interest_adds_sub_codes_including_730001():
    from automations.actuals.revenue_validation_service import parse_capture

    totals = btl.tableau_type_totals(parse_capture(_sub_code_capture(), "MONTH", OCT))
    assert totals["CBL"]["INTEREST INCOME"] == -531133
    assert totals["CBL"]["CODE:730001"] == 100077
    lines = btl.compare_company("CBL", {k: v[0] for k, v in CBL_STATEMENT.items()}, totals["CBL"])
    interest = {i["line"]: i for i in lines}["Interest (income) - Other and Aliv"]
    # 700003 -126,891 + 700005 -1,442 + 700006 -402,800 + 730001 100,077 = -431,056.
    assert interest["tableau"] == -431
    assert interest["status"] == "PASS"


def test_sub_code_added_to_summary_rows(tmp_path):
    ds = "sqlproxy.abc"
    twb = tmp_path / "btl.twb"
    twb.write_text(
        "<?xml version='1.0' encoding='utf-8' ?>"
        "<workbook xmlns:user='http://www.tableausoftware.com/xml/user'><worksheets>"
        f"<worksheet name='{btl.TABLEAU_TAB}'><table><view>"
        f"<datasource-dependencies datasource='{ds}'>"
        "<column name='[Company]' datatype='string' role='dimension' type='nominal'/>"
        "<column-instance column='[Company]' derivation='None' name='[none:Company:nk]' pivot='key' type='nominal'/>"
        "</datasource-dependencies></view>"
        f"<rows>([{ds}].[none:Company:nk] / [{ds}].[none:GL FS Type:nk])</rows>"
        "</table></worksheet></worksheets></workbook>",
        encoding="utf-8",
    )
    btl.add_sub_code_rows(twb, btl.TABLEAU_TAB)
    btl.add_sub_code_rows(twb, btl.TABLEAU_TAB)  # second call changes nothing
    text = twb.read_text(encoding="utf-8")
    assert f"([{ds}].[none:GL FS Type:nk] / [{ds}].[none:GL Sub Segment code:nk])" in text
    assert text.count("name=\"[none:GL Sub Segment code:nk]\"") == 1
    assert text.count("name=\"[GL Sub Segment code]\"") == 1


def test_capture_reopens_the_workbook_after_two_failures():
    calls = []

    def capture(worksheet_name, tableau_workbook_path):
        calls.append("capture")
        if calls.count("capture") < 3:
            raise RuntimeError('Tableau "Crosstab" menu could not be found.')
        return "captured"

    text = btl.capture_with_reopen(
        capture=capture,
        opener=lambda tableau_workbook_path: calls.append("open"),
        closer=lambda tableau_workbook_path: calls.append("close"),
        tab="Tab",
        workbook="x.twb",
        wait_seconds=0,
        label="test",
    )
    assert text == "captured"
    assert calls == ["capture", "capture", "close", "open", "capture"]
