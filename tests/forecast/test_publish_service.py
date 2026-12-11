"""Step 4: set the period in the saved .twb and publish it over the server copy."""
from datetime import date
from pathlib import Path

import pytest

from automations.forecast import publish_service as pub

TWB = """<?xml version='1.0' encoding='utf-8' ?>
<workbook xmlns:user='http://www.tableausoftware.com/xml/user' version='18.1'>
  <repository-location id='Legal' path='/workbooks' revision='6.4' />
  <datasources>
    <datasource name='Parameters'>
      <column caption='Forecast Start' datatype='date' name='[Parameter 1 1]' param-domain-type='any' value='#2026-10-01#'>
        <calculation class='tableau' formula='#2026-10-01#' />
      </column>
    </datasource>
    <datasource name='sqlproxy.1'>
      <connection channel='http' class='sqlproxy' dbname='CBLGroup_FinancialTransactions_Legal' port='80' server='10.160.39.21' />
    </datasource>
  </datasources>
  <worksheets>
    <worksheet name='Monthly Forecast'>
      <table><view>
        <filter class='categorical' column='[sqlproxy.1].[none:Forecast Type:nk]'>
          <groupfilter function='union' user:ui-domain='database'>
            <groupfilter function='member' level='[none:Forecast Type:nk]' member='&quot;FY27 Forecast_092026&quot;' />
            <groupfilter function='member' level='[none:Forecast Type:nk]' member='&quot;Non Forecast&quot;' />
          </groupfilter>
        </filter>
      </view></table>
    </worksheet>
    <worksheet name='Monthly Budget'>
      <table><view>
        <filter class='categorical' column='[sqlproxy.1].[none:Forecast Type:nk]'>
          <groupfilter function='member' level='[none:Forecast Type:nk]' member='&quot;FY27 Forecast_082026&quot;' />
        </filter>
      </view></table>
    </worksheet>
  </worksheets>
</workbook>
"""


def _twb(folder: Path, name="Legal.twb") -> Path:
    path = folder / name
    path.write_text(TWB, encoding="utf-8")
    return path


def test_period_is_set_on_every_forecast_tab(tmp_path):
    path = _twb(tmp_path)
    result = pub.set_workbook_period(path, date(2026, 11, 1), "FY27 Forecast_102026")
    text = path.read_text(encoding="utf-8")
    assert result["forecast_type_filters"] == 2
    assert "#2026-11-01#" in text and "#2026-10-01#" not in text
    assert "FY27 Forecast_092026" not in text and "FY27 Forecast_082026" not in text
    assert text.count("FY27 Forecast_102026") == 2
    assert "Non Forecast" in text
    assert "user:ui-domain" in text  # Tableau's namespace prefix is kept
    assert not list(tmp_path.glob("*.tmp"))


def test_server_details_come_from_the_file(tmp_path):
    assert pub.server_details(_twb(tmp_path)) == {
        "content_url": "Legal",
        "site": "",
        "server": "http://10.160.39.21",
    }


def _step3(*items):
    return {"results": [dict(category="OPEX", **item) for item in items]}


def test_only_workbooks_whose_checked_sheets_passed_are_published(monkeypatch, tmp_path):
    monkeypatch.setattr(
        "automations.forecast.mapping.routes_for",
        lambda categories: [
            {"individual_tableau_folder": str(tmp_path), "individual_tableau_workbook": "Legal.twb"},
            {"individual_tableau_folder": str(tmp_path), "individual_tableau_workbook": "Legal.twb"},
            {"individual_tableau_folder": str(tmp_path), "individual_tableau_workbook": "Finance.twb"},
            {"individual_tableau_folder": str(tmp_path), "individual_tableau_workbook": "Media.twb"},
        ],
    )
    plan = pub.publishable_workbooks(
        "OPEX",
        _step3(
            {"individual_tableau_workbook": "Legal.twb", "status": "PASS"},
            {"individual_tableau_workbook": "Legal.twb", "status": "NOT VALIDATED"},
            {"individual_tableau_workbook": "Finance.twb", "status": "PASS"},
            {"individual_tableau_workbook": "Finance.twb", "status": "FAIL"},
        ),
    )
    assert [p.name for p in plan["publish"]] == ["Legal.twb"]
    assert dict(plan["skipped"]) == {
        "Finance.twb": "Step 3: 1 sheet(s) did not pass",
        "Media.twb": "Step 3 did not check this workbook",
    }


class FakePublisher:
    instances = []

    def __init__(self, server, username, password, site):
        self.args = (server, username, password, site)
        self.published = []
        self.closed = False
        FakePublisher.instances.append(self)

    def publish(self, path, content_url):
        assert "FY27 Forecast_102026" in Path(path).read_text(encoding="utf-8")
        self.published.append(content_url)
        return {"project": "Finance Department", "name": "Legal", "webpage_url": "http://x"}

    def close(self):
        self.closed = True


def test_publish_category(monkeypatch, tmp_path):
    _twb(tmp_path)
    monkeypatch.setattr(
        "automations.forecast.mapping.routes_for",
        lambda categories: [{"individual_tableau_folder": str(tmp_path), "individual_tableau_workbook": "Legal.twb"}],
    )
    FakePublisher.instances.clear()
    result = pub.publish_category(
        category="OPEX",
        step3_result=_step3({"individual_tableau_workbook": "Legal.twb", "status": "PASS"}),
        forecast_start=date(2026, 11, 1),
        forecast_type="FY27 Forecast_102026",
        username="me",
        password="secret",
        log_folder=tmp_path / "logs",
        publisher_factory=FakePublisher,
    )
    fake = FakePublisher.instances[0]
    assert fake.args == ("http://10.160.39.21", "me", "secret", "")
    assert fake.published == ["Legal"] and fake.closed
    assert result["published"] == 1 and result["failed"] == 0
    assert result["results"][0]["note"] == "Published to Finance Department as Legal"
    assert "secret" not in Path(result["log_file"]).read_text(encoding="utf-8")


def test_failed_sign_in_changes_no_workbook(monkeypatch, tmp_path):
    path = _twb(tmp_path)
    monkeypatch.setattr(
        "automations.forecast.mapping.routes_for",
        lambda categories: [{"individual_tableau_folder": str(tmp_path), "individual_tableau_workbook": "Legal.twb"}],
    )

    def refuse(*args):
        raise RuntimeError("401001: Signin Error")

    result = pub.publish_category(
        category="OPEX",
        step3_result=_step3({"individual_tableau_workbook": "Legal.twb", "status": "PASS"}),
        forecast_start=date(2026, 11, 1),
        forecast_type="FY27 Forecast_102026",
        username="me",
        password="wrong",
        publisher_factory=refuse,
    )
    assert result["failed"] == 1 and result["published"] == 0
    assert "sign-in failed" in result["results"][0]["note"]
    assert path.read_text(encoding="utf-8") == TWB
