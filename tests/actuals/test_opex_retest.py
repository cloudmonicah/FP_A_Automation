"""Retest of failed OPEX lines and individual-source row filters."""
import xml.etree.ElementTree as ET
from datetime import date

from openpyxl import Workbook

from automations.actuals import opex_validation_service as opex
from automations.actuals.individual_actuals_validation_service import (
    _set_categorical_filter,
)
from automations.actuals.report_builder import (
    finalize_report,
    read_report,
    update_individual_values,
)

AUG = date(2026, 8, 1)
U = "{http://www.tableausoftware.com/xml/user}"

# name, monthly (fs, cons, ind), ytd (fs, cons, ind)
LINES = [
    ("Legal", (100.0, 100.0, 100.0), (800.0, 800.0, 800.0)),
    ("Facilities", (50.0, 50.0, 47.0), (400.0, 400.0, 400.0)),
    ("Operating Expenses", (150.0, 150.0, 147.0), (1200.0, 1200.0, 1200.0)),
]


def _report(path, with_individual=True):
    wb = Workbook()
    wb.active.title = "Executive Summary"
    for company in ("ALIV", "CBL"):
        ws = wb.create_sheet(f"{company} OPEX")
        ws["C2"] = "August 2026"
        ws["C3"] = "09/01/2026"
        ws["A6"] = "Financial Statement Line"
        for row, (name, monthly, ytd) in enumerate(LINES, 7):
            ws.cell(row, 1, name)
            ws.cell(row, 2, monthly[0])
            ws.cell(row, 3, monthly[1])
            ws.cell(row, 8, ytd[0])
            ws.cell(row, 9, ytd[1])
            if with_individual:
                ws.cell(row, 12, monthly[2])
                ws.cell(row, 16, ytd[2])
    wb.save(path)
    finalize_report(path, forecast_type="FY27 Forecast_092026", forecast_start="09/01/2026")
    return path


def _individual(path, company, line):
    _, sheets = read_report(path)
    sheet = next(s for s in sheets if s.company == company)
    found = next(l for l in sheet.lines if l.name == line)
    return found.monthly.individual, found.ytd.individual


def test_failed_lines_skip_totals_and_passing_lines(tmp_path):
    path = _report(tmp_path / "r.xlsx")
    assert opex.failed_opex_lines(path) == {"ALIV": ["Facilities"], "CBL": ["Facilities"]}


def test_retest_recaptures_only_failed_lines_and_keeps_the_rest(tmp_path, monkeypatch):
    paths = {"opex": tmp_path}
    report = _report(opex.opex_report_path(paths, AUG))

    def fake_consolidated(**kwargs):
        # A fresh consolidated run writes a report without individual values.
        _report(opex.opex_report_path(paths, AUG), with_individual=False)
        return {"validation_workbook": str(opex.opex_report_path(paths, AUG))}

    calls = []

    def fake_individual(*, report_path, only_lines, **kwargs):
        calls.append(only_lines)
        for company, lines in only_lines.items():
            update_individual_values(
                report_path, company, {line: (50.0, 400.0, "") for line in lines}
            )
        return {"status": "PASS", "statuses": []}

    monkeypatch.setattr(opex, "run_live_opex_validation", fake_consolidated)
    result = opex.rerun_failed_opex_rows(
        aliv_fs_path="a.xlsx",
        cbl_fs_path="c.xlsx",
        output_paths=paths,
        closed_period=AUG,
        tableau_workbook_path="group.twb",
        individual_runner=fake_individual,
    )

    assert calls == [{"ALIV": ["Facilities"], "CBL": ["Facilities"]}]
    # The passing line kept its earlier individual capture.
    assert _individual(report, "CBL", "Legal") == (100.0, 800.0)
    assert _individual(report, "CBL", "Facilities") == (50.0, 400.0)
    assert opex.failed_opex_lines(report) == {"ALIV": [], "CBL": []}
    assert result["previous_report"].endswith(".xlsx")


def _sheet(extra_filter=""):
    root = ET.fromstring(
        "<worksheet xmlns:user='http://www.tableausoftware.com/xml/user'><table><view>"
        "<datasources/><datasource-dependencies datasource='ds'>"
        "<column name='[GL FS Category]'/>"
        "<column-instance column='[GL FS Category]' name='[none:GL FS Category:nk]'/>"
        f"</datasource-dependencies>{extra_filter}<slices/></view></table></worksheet>"
    )
    view = root.find(".//view")
    return root, view, view.find("datasource-dependencies")


def _members(target):
    return [g.get("member") for g in target.iter("groupfilter") if g.get("function") == "member"]


def test_include_filter_is_added_before_slices():
    sheet, view, dep = _sheet()
    _set_categorical_filter(sheet, view, dep, "ds", "GL FS Category", ["MARKETING"])
    tags = [child.tag for child in view]
    assert tags.index("filter") < tags.index("slices")
    target = view.find("filter")
    assert target.get("column") == "[ds].[none:GL FS Category:nk]"
    assert _members(target) == ['"MARKETING"']
    assert target.find("groupfilter").get(f"{U}ui-enumeration") == "inclusive"


def test_exclude_filter_replaces_existing_filter():
    existing = (
        "<filter class='categorical' column='[ds].[none:GL FS Category:nk]'>"
        "<groupfilter function='member' level='[none:GL FS Category:nk]' member='\"OLD\"'/>"
        "</filter>"
    )
    sheet, view, dep = _sheet(existing)
    _set_categorical_filter(
        sheet, view, dep, "ds", "GL FS Category", ["MARKETING"], exclude=True
    )
    filters = view.findall("filter")
    assert len(filters) == 1
    top = filters[0].find("groupfilter")
    assert top.get("function") == "except"
    assert top.get(f"{U}ui-enumeration") == "exclusive"
    assert _members(filters[0]) == ['"MARKETING"']


def test_filter_on_a_field_the_worksheet_lacks_is_refused():
    sheet, view, dep = _sheet()
    try:
        _set_categorical_filter(sheet, view, dep, "ds", "GL Business Code", ["MD"])
    except ValueError as exc:
        assert "GL Business Code" in str(exc)
    else:
        raise AssertionError("expected ValueError")


def test_field_missing_from_the_worksheet_is_taken_from_the_data_source():
    sheet, view, dep = _sheet()
    root = ET.fromstring(
        "<workbook><datasources><datasource name='ds'>"
        "<column datatype='string' name='[GL Department Code]' role='dimension' type='nominal'/>"
        "</datasource></datasources></workbook>"
    )
    _set_categorical_filter(
        sheet, view, dep, "ds", "GL Department Code", ["28"], root=root
    )
    names = [c.get("name") for c in dep.findall("column")]
    assert "[GL Department Code]" in names
    assert any(
        i.get("name") == "[none:GL Department Code:nk]"
        for i in dep.findall("column-instance")
    )
    # Columns stay ahead of column instances.
    tags = [child.tag for child in dep]
    assert tags.index("column-instance") > max(
        i for i, t in enumerate(tags) if t == "column"
    )
    assert _members(view.find("filter")) == ['"28"']


def test_retest_named_lines_only(tmp_path, monkeypatch):
    import automations.actuals.opex_validation_service as svc
    captured = {}

    def fake_runner(**kwargs):
        captured.update(kwargs)
        return {"status": "PASS", "statuses": []}

    report = tmp_path / "OPEX_Actuals_Validation_2026-10.xlsx"
    report.write_bytes(b"")
    monkeypatch.setattr(svc, "failed_opex_lines", lambda p: {"ALIV": ["Legal"], "CBL": ["Legal"]})
    monkeypatch.setattr(svc, "opex_report_path", lambda o, c: report)
    import automations.actuals.report_builder as rb
    import automations.actuals.actuals_report_layout as layout
    monkeypatch.setattr(rb, "read_report", lambda p: (None, []))
    monkeypatch.setattr(layout, "report_status", lambda p: "PASS")
    monkeypatch.setattr(svc, "run_live_opex_validation",
                        lambda **k: {"validation_workbook": str(report)})
    result = svc.rerun_failed_opex_rows(
        aliv_fs_path="a", cbl_fs_path="c", output_paths={}, closed_period=None,
        tableau_workbook_path="t", individual_runner=fake_runner,
        lines={"CBL": ["Marketing", "Media"]},
    )
    assert captured["only_lines"] == {"ALIV": [], "CBL": ["Marketing", "Media"]}
    assert result["retested_lines"] == {"ALIV": [], "CBL": ["Marketing", "Media"]}
