def _incl_rows():
    month, ytd = "September 2026 Actual YTD", "Grand Total Actual YTD"
    return [
        {"Company": "ALIV", "GL FS Category": "MARKETING", month: "159,000", ytd: "629,000"},
        {"Company": "ALIV Total", "GL FS Category": "", month: "159,000", ytd: "629,000"},
        {"Company": "CBL", "GL FS Category": "MARKETING", month: "300,000", ytd: "822,000"},
        {"Company": "", "GL FS Category": "CORPORATE SALES", month: "350,000", ytd: "1,079,000"},
        {"Company": "CBL Total", "GL FS Category": "", month: "650,000", ytd: "1,901,000"},
    ]


def test_media_is_incl_media_total_minus_excl_media_total():
    from datetime import date
    from automations.actuals.opex_validation_service import add_media_line

    period = date(2026, 9, 30)
    excl = {"ALIV": {"ALIV TOTAL": 159000.0},
            "CBL": {"MARKETING": 166000.0, "CORPORATE SALES": 320000.0, "CBL TOTAL": 486000.0}}
    add_media_line(excl, _incl_rows(), period, "MONTH")
    assert excl["CBL"]["MEDIA"] == 164000
    assert excl["CBL"]["CBL TOTAL"] == 650000
    assert excl["CBL"]["MARKETING"] == 166000


def test_group_tab_matches_with_or_without_fiscal_year_prefix():
    import xml.etree.ElementTree as ET
    from automations.actuals.actuals_report_layout import find_group_tab

    root = ET.fromstring(
        "<workbook><worksheets>"
        "<worksheet name='FY27 OPEX Summary YTD by Dept GL (Excl Media)'/>"
        "<worksheet name='FY27 OPEX Summary YTD by Dept GL (Incl Media)'/>"
        "</worksheets></workbook>"
    )
    found = find_group_tab(root, "OPEX Summary YTD by Dept GL (Excl Media)")
    assert found.get("name") == "FY27 OPEX Summary YTD by Dept GL (Excl Media)"
    assert find_group_tab(root, "FY26 OPEX Summary YTD by Dept GL (Incl Media)").get("name").endswith("(Incl Media)")
    assert find_group_tab(root, "Group Direct Costs Details") is None
