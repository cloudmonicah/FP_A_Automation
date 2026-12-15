"""Steps 2 and 3 reading tabs from Tableau Server instead of Tableau Desktop."""

import io
import json
from datetime import date, datetime
from types import SimpleNamespace

from openpyxl import Workbook

from automations.forecast import publish_service as ps
from automations.forecast import server_tabs as st
from automations.forecast import validation_service as vs

LINKED_TWB = """<?xml version='1.0' encoding='utf-8' ?>
<workbook>
  <repository-location id='FinanceOPEX' path='/workbooks' revision='1.0' site='' />
  <datasources><datasource name='Parameters'>
    <column caption='Forecast Start' name='[Parameter 1]' param-domain-type='range' value='#2026-08-01#'
            default-value-field='[Parameters].[Parameter 1 1 1]' />
    <column caption='Forecast Start 1' name='[Parameter 1 1 1]' param-domain-type='range' value='#2026-08-01#'>
      <calculation class='tableau' formula='#2026-08-01#' />
    </column>
  </datasource></datasources>
</workbook>
"""


def _crosstab_bytes():
    book = Workbook()
    sheet = book.active
    sheet.append(["Company", "Account", datetime(2026, 7, 1), "Aug 2026", "Grand Total"])
    sheet.append(["CBL", "Salaries", 100.5, 0, 100.5])
    sheet.append([None, "Rent", -0.0000000000000568, 0, 0])
    sheet.append([None, "Travel", 7312.5, -31296.5, -23984])
    sheet.append([None, "Total", 7413, -31296.5, -23883.5])
    sheet.merge_cells("A2:A4")
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def test_crosstab_download_reads_like_the_desktop_copy():
    rows = st.rows_from_crosstab(_crosstab_bytes())
    assert list(rows[0]) == ["Company", "Account", "Jul-26", "Aug-26", "Grand Total"]
    # Merged company label repeated; all-zero Rent line dropped; whole dollars.
    assert [r["Account"] for r in rows] == ["Salaries", "Travel", "Total"]
    assert rows[0]["Company"] == rows[1]["Company"] == "CBL"
    assert rows[1]["Jul-26"] == "7313" and rows[1]["Aug-26"] == "-31297"
    assert rows[2]["Company"] == "CBL"  # total line keeps the label to its left


class FakePublisher:
    def __init__(self):
        self.updated = "2026-12-11 10:00:00"
        self.publishes = []
        self.excel = _crosstab_bytes()
        self.closed = False
        self._tsc = SimpleNamespace(ExcelRequestOptions=lambda maxage: None)
        workbook = SimpleNamespace(id="wb1", name="Finance OPEX", views=[])
        outer = self

        class Workbooks:
            def populate_views(self, wb):
                wb.views = [SimpleNamespace(name="Finance  Monthly", excel=None)]

        class Views:
            def populate_excel(self, view, options):
                view.excel = [outer.excel]

        self.server = SimpleNamespace(workbooks=Workbooks(), views=Views())
        self.workbook = workbook

    def find(self, content_url):
        assert content_url == "FinanceOPEX"
        self.workbook.updated_at = self.updated
        return self.workbook

    def publish(self, path, content_url=None, *, existing=None, show_tabs=None):
        self.updated = f"2026-12-11 10:0{len(self.publishes) + 1}:00"
        self.publishes.append(path)
        result = {"content_url": "FinanceOPEX", "updated_at": self.updated}
        ps.remember_published(path, result)
        return result

    def close(self):
        self.closed = True


def test_a_file_is_published_only_when_it_changed(tmp_path, monkeypatch):
    monkeypatch.setattr(ps, "_published_state_path", lambda: tmp_path / "state.json")
    twb = tmp_path / "Finance OPEX.twb"
    twb.write_text(LINKED_TWB, encoding="utf-8")
    publisher = FakePublisher()
    reader = st.ServerTabReader(publisher, raw_output_folder=tmp_path / "raw")

    assert reader.make_current(twb) is True        # never published by the app
    assert reader.make_current(twb) is False       # same file, server unchanged
    twb.write_text(LINKED_TWB.replace("2026-08-01", "2026-12-01"), encoding="utf-8")
    assert reader.make_current(twb) is True        # the period changed
    publisher.updated = "2026-12-11 11:00:00"      # someone published from Desktop
    reader._workbooks.clear()
    assert reader.make_current(twb) is True
    assert len(publisher.publishes) == 3
    assert json.loads((tmp_path / "state.json").read_text())["FinanceOPEX"]["updated_at"] == publisher.updated

    rows = reader.read_tab(twb, "finance monthly", 1)  # case and spaces ignored
    assert rows[0]["Jul-26"] == "101"
    assert list((tmp_path / "raw").glob("*.xlsx"))


def test_a_hidden_tab_is_explained(tmp_path):
    twb = tmp_path / "Finance OPEX.twb"
    twb.write_text(LINKED_TWB, encoding="utf-8")
    reader = st.ServerTabReader(FakePublisher())
    try:
        reader.read_tab(twb, "Board Expenses", 1)
    except Exception as exc:
        assert "Hidden tabs are not published" in str(exc) and "Finance  Monthly" in str(exc)
    else:
        raise AssertionError("expected an error")


def test_step2_extract_keeps_going_after_a_bad_tab(tmp_path):
    twb = tmp_path / "Finance OPEX.twb"
    twb.write_text(LINKED_TWB, encoding="utf-8")
    results, errors = st.extract_worksheets_from_server(
        st.ServerTabReader(FakePublisher()), twb, ["Missing", "Finance Monthly", "finance monthly"]
    )
    assert list(results) == ["Finance Monthly"] and list(errors) == ["Missing"]


def test_opening_value_is_set_so_the_server_shows_the_month(tmp_path):
    twb = tmp_path / "Consumer Revenue.twb"
    twb.write_text(LINKED_TWB, encoding="utf-8")
    assert ps.set_opening_value(twb, date(2026, 12, 1)) is True
    text = twb.read_text(encoding="utf-8")
    assert "formula=\"#2026-12-01#\"" in text
    # Step 4's period setter does the same.
    twb.write_text(LINKED_TWB, encoding="utf-8")
    ps.set_workbook_period(twb, date(2026, 12, 1), "FY27 Forecast_112026")
    assert twb.read_text(encoding="utf-8").count("#2026-12-01#") >= 3


def test_step3_reads_from_the_server_without_opening_tableau(tmp_path, monkeypatch):
    from automations.forecast import tableau_service as ts

    twb = tmp_path / "Finance OPEX.twb"
    twb.write_text(LINKED_TWB, encoding="utf-8")
    monkeypatch.setattr(ts, "open_tableau_workbook",
                        lambda **k: (_ for _ in ()).throw(AssertionError("Desktop opened")))
    monkeypatch.setattr(vs, "_prepare_individual_forecast_copy", lambda **k: {
        "worksheet": "Finance Monthly", "forecast_start_value": "#2026-12-01#",
        "forecast_type": "FY27 Forecast_112026", "period_mode": "parameter", "months_changed": []})
    monkeypatch.setattr(vs, "validate_route_from_tableau_rows",
                        lambda **k: {"status": "PASS", "rows": len(k["tableau_rows"])})

    made = []

    class Reader:
        def __init__(self):
            self.closed = False

        def make_current(self, path):
            return True

        def read_tab(self, path, tab, number):
            return [{"Grand Total": "1"}]

        def close(self):
            self.closed = True

    def factory(path, credentials, raw_output_folder=None):
        made.append(credentials)
        made.append(Reader())
        return made[-1]

    route = {"category": "OPEX", "individual_tableau_folder": str(tmp_path), "validation_status": "confirmed",
             "workbook": "FY27 Finance_Dec Forecast.xlsx", "excel_sheet": "S",
             "individual_tableau_workbook": "Finance OPEX.twb", "individual_tableau_worksheet": "Finance Monthly"}
    result = vs.run_grouped_individual_validation(
        [route, dict(route)], tmp_path, "Dec", 12, 2026, forecast_start=date(2026, 12, 1),
        forecast_type="FY27 Forecast_112026", tableau_source="Tableau Server",
        credentials={"username": "u", "password": "p"}, reader_factory=factory,
    )
    assert result["passed"] == 2
    assert len(made) == 2                       # signed in once for both workbooks
    assert made[1].closed
    assert result["workbooks"][0]["published"] is True
