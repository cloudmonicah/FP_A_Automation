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
    add_media_line(excl, _incl_rows(), period, "MONTH", mappings=[])
    assert excl["CBL"]["MEDIA"] == 164000
    assert excl["CBL"]["CBL TOTAL"] == 650000
    assert excl["CBL"]["MARKETING"] == 166000


def test_marketing_department_rows_on_media_business_move_to_marketing():
    from datetime import date
    from automations.actuals.opex_validation_service import add_media_line

    period = date(2026, 9, 30)
    excl = {"ALIV": {"ALIV TOTAL": 159000.0},
            "CBL": {"MARKETING": 166000.0, "CORPORATE SALES": 320000.0, "CBL TOTAL": 486000.0}}
    mappings = [{"company": "CBL", "tableau_category": "MARKETING",
                 "media_business_filter": {"GL Department Code": ["28"]}}]
    month, ytd = "September 2026 Actual YTD", "Grand Total Actual YTD"
    # "Media Only" tab filtered to dept 28: 40,000 of the Media business.
    department_rows = [
        {"Company": "CBL", "GL FS Category": "MARKETING", month: "40,000", ytd: "90,000"},
        {"Company": "CBL Total", "GL FS Category": "", month: "40,000", ytd: "90,000"},
    ]
    add_media_line(excl, _incl_rows(), period, "MONTH", mappings=mappings,
                   department_rows=department_rows)
    # GL FS Category MARKETING on the Media business (134,000) is NOT used.
    assert excl["CBL"]["MARKETING"] == 166000 + 40000
    assert excl["CBL"]["MEDIA"] == 164000 - 40000
    assert excl["CBL"]["CBL TOTAL"] == 650000


def test_no_department_rows_moves_nothing():
    from datetime import date
    from automations.actuals.opex_validation_service import add_media_line

    excl = {"ALIV": {"ALIV TOTAL": 159000.0},
            "CBL": {"MARKETING": 166000.0, "CORPORATE SALES": 320000.0, "CBL TOTAL": 486000.0}}
    mappings = [{"company": "CBL", "tableau_category": "MARKETING",
                 "media_business_filter": {"GL Department Code": ["28"]}}]
    add_media_line(excl, _incl_rows(), date(2026, 9, 30), "MONTH",
                   mappings=mappings, department_rows=[])
    assert excl["CBL"]["MARKETING"] == 166000
    assert excl["CBL"]["MEDIA"] == 164000


def test_cbl_marketing_mapping_follows_the_department():
    from automations.actuals.mapping import OPEX_MAPPINGS

    marketing = next(m for m in OPEX_MAPPINGS
                     if m["company"] == "CBL" and m["fs_line"] == "Marketing")
    media = next(m for m in OPEX_MAPPINGS
                 if m["company"] == "CBL" and m["fs_line"] == "Media")
    department = {"GL Department Code": ["28"]}
    assert marketing["media_business_filter"] == department
    assert marketing["individual_sources"][1]["include"] == department
    assert media["individual_sources"][0]["exclude"] == department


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
