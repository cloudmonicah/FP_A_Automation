"""Every Tableau tab must show all months of the fiscal year (December 2026).

Media Revenue and ALIV Consumer Revenue were saved with only July-October
ticked in their GL Posting Date filter, so their totals were a third of the
year and the validation failed.
"""
from datetime import date
import xml.etree.ElementTree as ET

import pytest

from automations.forecast import individual_selections, mapping, validation_service
from automations.forecast.period_filters import (
    missing_fiscal_months,
    previous_forecast_type,
    select_all_fiscal_months,
)

U = "http://www.tableausoftware.com/xml/user"


def _sheet(filter_xml: str) -> ET.Element:
    return ET.fromstring(
        f'<worksheet xmlns:user="{U}" name="Monthly Forecast"><table><view>{filter_xml}</view></table></worksheet>'
    )


def _members(sheet):
    return [g.get("member") for g in sheet.iter("groupfilter") if g.get("function") == "member"]


def test_month_year_filter_gets_all_twelve_fiscal_months():
    sheet = _sheet(
        '<filter class="categorical" column="[x].[my:GL Posting Date:ok]"><groupfilter function="union">'
        + "".join(f'<groupfilter function="member" level="[my:GL Posting Date:ok]" member="2026{m:02d}" />' for m in (7, 8, 9, 10))
        + "</groupfilter></filter>"
    )
    assert select_all_fiscal_months(sheet, 2027)
    assert _members(sheet) == ["202607", "202608", "202609", "202610", "202611", "202612",
                               "202701", "202702", "202703", "202704", "202705", "202706"]


def test_truncated_month_filter_gets_the_fiscal_dates():
    sheet = _sheet(
        '<filter class="categorical" column="[x].[tmn:GL Posting Date:ok]"><groupfilter function="union">'
        '<groupfilter function="member" level="[tmn:GL Posting Date:ok]" member="#2026-07-01 00:00:00#" />'
        "</groupfilter></filter>"
    )
    assert select_all_fiscal_months(sheet, 2027)
    members = _members(sheet)
    assert len(members) == 12 and members[0] == "#2026-07-01 00:00:00#" and members[-1] == "#2027-06-01 00:00:00#"


def test_a_filter_already_on_all_is_left_alone():
    xml = (
        '<filter class="categorical" column="[x].[tmn:GL Posting Date:ok]">'
        f'<groupfilter xmlns:user="{U}" function="level-members" level="[tmn:GL Posting Date:ok]" user:ui-enumeration="all" />'
        "</filter>"
    )
    sheet = _sheet(xml)
    before = ET.tostring(sheet)
    assert select_all_fiscal_months(sheet, 2027) == []
    assert ET.tostring(sheet) == before


def test_month_number_filter_excluding_a_month_is_set_to_all():
    sheet = _sheet(
        '<filter class="categorical" column="[x].[mn:GL Posting Date:ok]"><groupfilter function="except">'
        '<groupfilter function="level-members" level="[mn:GL Posting Date:ok]" />'
        '<groupfilter function="member" level="[mn:GL Posting Date:ok]" member="11" /></groupfilter></filter>'
    )
    assert select_all_fiscal_months(sheet, 2027)
    (only,) = list(sheet.iter("groupfilter"))
    assert only.get("function") == "level-members" and only.get(f"{{{U}}}ui-enumeration") == "all"


@pytest.mark.parametrize("headers, missing", [
    (["Jul-26", "Aug-26", "Sep-26", "Oct-26", "Grand Total"],
     ["Nov-26", "Dec-26", "Jan-27", "Feb-27", "Mar-27", "Apr-27", "May-27", "Jun-27"]),
    (["July 2026", "August 2026", "September 2026", "October 2026", "November 2026", "December 2026",
      "January 2027", "February 2027", "March 2027", "April 2027", "May 2027", "June 2027"], []),
    (["Company", "Annual Forecast", "Annual Budget"], []),  # no month columns: nothing to check
])
def test_missing_fiscal_months(headers, missing):
    assert missing_fiscal_months(["Company", *headers], 2027) == missing


@pytest.mark.parametrize("start, expected", [
    (date(2026, 10, 1), "FY27 Forecast_092026"),
    (date(2027, 1, 1), "FY27 Forecast_122026"),
    (date(2027, 7, 1), "FY27 Forecast_062027"),  # June is the fiscal year before July's
    (date(2026, 8, 1), "FY27 Forecast_072026"),
])
def test_tableau_forecast_type_is_the_month_before(start, expected):
    assert previous_forecast_type(start) == expected


def _media_rows(months):
    return [
        {"Company": "CBL", "GL Sub Account Description": "CABLE MEDIA PROGRAMMING", **{m: "100" for m in months}, "Grand Total": str(100 * len(months))},
        {"Company": "Grand Total", "GL Sub Account Description": "", **{m: "100" for m in months}, "Grand Total": str(100 * len(months))},
    ]


def test_a_month_with_no_figures_is_noted_not_an_error(monkeypatch):
    # Months are selected in the .twb first, so a month missing from the copy
    # had no figures in Tableau (e.g. Board Expenses ALIV in Jul-Aug).
    monkeypatch.setattr(validation_service, "get_excel_forecast_grand_total", lambda **_: -1000)
    route = {"workbook": "FY27 MEDIA REVENUE_Aug Forecast.xlsx", "excel_sheet": "Media Revenue",
             "individual_tableau_workbook": "Media.twb", "individual_tableau_worksheet": "Monthly Forecast",
             "validation_status": "confirmed"}
    rows = _media_rows(["Sep-26", "Oct-26", "Nov-26", "Dec-26", "Jan-27", "Feb-27",
                        "Mar-27", "Apr-27", "May-27", "Jun-27"])
    result = validation_service.validate_route_from_tableau_rows(route, "x", "Oct", rows, fiscal_end=2027)
    assert result["status"] == "PASS"
    assert result["note"] == "Tableau had no figures for Jul-26, Aug-26."


def test_facilities_total_comes_from_the_engineering_account_summary():
    rows = [
        {"Company": "ALIV", "GL FS Category": "FACILITIES", "GL Account Mapping": "PAYROLL",
         "Var YTD %": "-16.23%", "Annual Forecast": "133,684", "Annual Budget": "159,205"},
        {"Company": "ALIV", "GL FS Category": "FACILITIES", "GL Account Mapping": "PREMISES & FACILITIES",
         "Var YTD %": "", "Annual Forecast": "163,591", "Annual Budget": "168,720"},
        {"Company": "ALIV", "GL FS Category": "FACILITIES", "GL Account Mapping": "Total",
         "Var YTD %": "", "Annual Forecast": "297,275", "Annual Budget": "327,925"},
        {"Company": "ALIV", "GL FS Category": "TECHNICAL OPERATIONS", "GL Account Mapping": "NETWORK EXPENSES",
         "Var YTD %": "", "Annual Forecast": "12,124,546", "Annual Budget": "1"},
        {"Company": "ALIV", "GL FS Category": "Total", "GL Account Mapping": "",
         "Var YTD %": "", "Annual Forecast": "12,421,821", "Annual Budget": "1"},
    ]
    total = validation_service.get_individual_tableau_grand_total(
        rows, company="ALIV", include={"GL FS Category": ["FACILITIES"]}, value_column="Annual Forecast"
    )
    assert total == 297275


def _route(stem, sheet):
    routes = [r for r in mapping.routes_for() if r["workbook"].rsplit("_", 1)[0] == stem and r["excel_sheet"] == sheet]
    assert len(routes) == 1, (stem, sheet)
    return routes[0]


@pytest.mark.parametrize("sheet, company", [("Facilities - ALIV", "ALIV"), ("Facilities- CBL", "CBL")])
def test_facilities_routes_use_engineering(sheet, company):
    route = _route("FY27 OPEX Engineering & Technology", sheet)
    assert route["individual_tableau_workbook"] == "Engineering.twb"
    assert route["individual_tableau_worksheet"] == (
        f"{company} Engineering - Account Summary by Subdepartment _ Actual v Budget v Forecast")
    assert route["individual_value_column"] == "Annual Forecast"


def test_below_the_line_switches_the_company_filter():
    assert _route("FY27 ALIV BELOW THE LINE", "Finance - ALIV")["individual_filter_company"] is True
    assert _route("FY27 CBL BELOW THE LINE", "Finance - CBL")["individual_filter_company"] is True


def test_old_commissions_service_fees_file_is_no_longer_mapped():
    stems = {r["workbook"].rsplit("_", 1)[0] for r in mapping.routes_for()}
    assert "FY27 ALIV DIRECT COSTS COMMISSIONS SERVICE FEES" not in stems
    assert "FY27 ALIV DIRECT COSTS (FINANCE) COMMISSIONS SERVICE FEES" in stems
    assert ("FY27 ALIV DIRECT COSTS COMMISSIONS SERVICE FEES", "ALIV") not in individual_selections.SELECTIONS
