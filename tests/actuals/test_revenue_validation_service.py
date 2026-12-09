from automations.actuals.revenue_validation_service import source_values


def test_cbl_group_routes_use_exported_dimensions():
    rows = [
        {
            "GL Bus Code Name": "ALIV BUSINESS",
            "GL FS Category": "CORPORATE GOVERNMENT",
            "_actual": "852954",
        },
        {
            "GL Bus Code Name": "HFC FIXED NETWORK CONSUMER",
            "GL FS Category": "OTHER SUBSCRIBER",
            "_actual": "3959",
        },
        {
            "GL Bus Code Name": "INTERCOMPANY",
            "GL FS Category": "OTHER SUBSCRIBER",
            "_actual": "1097582",
        },
        {
            "GL Bus Code Name": "MEDIA",
            "GL FS Category": "CORPORATE POST PAID RECURRING",
            "_actual": "112164",
        },
        {
            "GL Bus Code Name": "Grand Total",
            "GL FS Category": "Total",
            "_actual": "12107614",
        },
    ]

    assert source_values("CBL Group", rows) == {
        "CBL": {
            "Government": 852954.0,
            "Other": 3959.0,
            # MSA-ALIV comes from the MSA workbook + 420007/420008 instead.
            "Media": 112164.0,
            "Gross Revenue": 12107614.0,
        }
    }


def test_tab_names_with_extra_spaces_still_match(tmp_path):
    from automations.actuals.revenue_validation_service import resolve_worksheet

    twb = tmp_path / "Cable Bahamas Group_MEDIA REVENUE.twb"
    twb.write_text(
        "<workbook><worksheets>"
        "<worksheet name=' Monthly YTD Actual v Budget by Sub account'/>"
        "<worksheet name='Year to Date Summary'/>"
        "</worksheets></workbook>",
        encoding="utf-8",
    )
    assert resolve_worksheet(twb, "Monthly YTD Actual v Budget by Sub account") == (
        " Monthly YTD Actual v Budget by Sub account"
    )


OCT = __import__("datetime").date(2026, 10, 31)


def _tsv(*rows):
    return "\n".join("\t".join(r) for r in rows)


def test_aliv_corporate_is_total_minus_other_revenue():
    """October figures from ALIV COMMERCIAL REVENUE DETAILS - Monthly Actuals."""
    from automations.actuals.revenue_validation_service import parse_capture, source_values

    text = _tsv(
        ["Company", "GL Account Mapping", "GL Sub Segment code", "GL Sub Account Description", "Oct-26", "Grand Total"],
        ["ALIV", "CORPORATE MONTHLY SUBSCRIPTION", "450001", "POSTPAID MONTHLY SUBSCRIPTION", "1,067,600", "1,067,600"],
        ["", "OTHER REVENUE", "461001", "OTHER REVENUE", "3,302", "3,302"],
        ["", "Total", "", "", "1,694,782", "1,694,782"],
        ["Grand Total", "", "", "", "1,694,782", "1,694,782"],
    )
    values = source_values("ALIV Corporate", parse_capture(text, "MONTH", OCT))
    assert values == {"ALIV": {"Corporate": 1691480.0, "_other_corporate": 3302.0}}


def test_cbl_corporate_with_bus_code_column():
    """Each business code has its own Total row; the company total is used and
    every CORPORATE ONE OFF row is added up."""
    from automations.actuals.revenue_validation_service import source_values

    rows = [
        {"Company": "CBL", "GL Bus Code Name": "ALIV BUSINESS", "GL Account Mapping": "CORPORATE ONE OFF", "_actual": "200000"},
        {"Company": "CBL", "GL Bus Code Name": "ALIV BUSINESS", "GL Account Mapping": "Total", "_actual": "3000000"},
        {"Company": "CBL", "GL Bus Code Name": "ALIV FIBRE", "GL Account Mapping": "CORPORATE ONE OFF", "_actual": "35316"},
        {"Company": "CBL", "GL Bus Code Name": "ALIV FIBRE", "GL Account Mapping": "Total", "_actual": "800000"},
        {"Company": "CBL", "GL Bus Code Name": "Total", "GL Account Mapping": "", "_actual": "3800000"},
        {"Company": "ALIV", "GL Bus Code Name": "Total", "GL Account Mapping": "", "_actual": "1"},
    ]
    assert source_values("CBL Corporate", rows) == {
        "CBL": {"Corporate - Recurring": 3800000 - 235316.0, "Corporate - One off": 235316.0}
    }


def test_msa_aliv_combines_two_captures():
    """MSA-ALIV = 1,050,554 (MSA workbook) + 6,950 (420007) + 250 (420008) -> 1,058."""
    from automations.actuals.revenue_validation_service import (
        combine_revenue_parts,
        parse_capture,
        source_values,
    )

    consumer = [
        {"Company": "ALIV", "GL FS Type": "PAY IN ADVANCE", "GL FS IS Breakdown": "Total", "_actual": "5926993"},
        {"Company": "ALIV", "GL FS Type": "POSTPAID", "GL FS IS Breakdown": "Total", "_actual": "678440"},
        {"Company": "ALIV", "GL FS Type": "VISITOR ROAMING", "GL FS IS Breakdown": "Total", "_actual": "539291"},
        {"Company": "ALIV", "GL FS Type": "INTERCONNECT REVENUE", "GL FS IS Breakdown": "Total", "_actual": "74938"},
    ]
    intercompany = parse_capture(_tsv(
        ["Company", "GL Bus Code Name", "GL FS Category", "GL Account Mapping", "GL Sub Segment code", "GL Sub Account Description", "Oct-26", "Grand Total"],
        ["CBL", "INTERCOMPANY", "OTHER SUBSCRIBER", "CCL & FIBRE REVENUE", "420007", "ENTERPRISE FIBER", "6,950", "6,950"],
        ["", "", "", "INTERNET SERVICE REVENUE", "420008", "LOCAL LOOP", "250", "250"],
        ["", "", "", "VOICE SERVICE REVENUE", "402005", "INBOUND", "38,769", "38,769"],
        ["", "", "", "Total", "", "", "45,969", "45,969"],
        ["Grand Total", "", "", "", "", "", "45,969", "45,969"],
    ), "MONTH", OCT)
    msa = parse_capture(_tsv(
        ["Company", "GL Bus Code Name", "GL FS Category", "GL Account Mapping", "GL Sub Segment code", "GL Sub Account Description", "Oct-26", "Grand Total"],
        ["CBL", "INTERCOMPANY", "OTHER SUBSCRIBER", "MSA REVENUE", "420001", "INTERCOMPANY REVENUE", "1,001,729", "1,001,729"],
        ["", "", "", "", "420005", "GROUP RECHARGE BAND 7", "48,825", "48,825"],
        ["", "", "", "Total", "", "", "1,050,554", "1,050,554"],
        ["Grand Total", "", "", "", "", "", "1,050,554", "1,050,554"],
    ), "MONTH", OCT)

    parts = {"ALIV": {}, "CBL": {}}
    parts["ALIV"].update(source_values("ALIV Consumer", consumer)["ALIV"])
    parts["ALIV"]["_other_corporate"] = 3302.0
    parts["CBL"].update(source_values("CBL Intercompany", intercompany)["CBL"])
    parts["CBL"].update(source_values("CBL MSA", msa)["CBL"])
    combined = combine_revenue_parts(parts)
    assert combined["ALIV"] == {}
    assert combined["CBL"] == {"MSA-ALIV": 1057754.0}


def test_combined_line_left_out_when_a_piece_is_missing():
    from automations.actuals.revenue_validation_service import combine_revenue_parts

    assert combine_revenue_parts({"ALIV": {}, "CBL": {"_msa_total": 1.0}}) == {"ALIV": {}, "CBL": {}}


def test_aliv_individual_other_comes_from_the_finance_view_tab():
    """October: OTHER REVENUE Total 16,561 (statement 17); YTD 61,468 (statement 61)."""
    from automations.actuals.revenue_validation_service import (
        INDIVIDUAL_ONLY_LABELS,
        SOURCES,
        parse_capture,
        source_values,
    )

    assert ("finance", "ALIV Finance View", "ALIV Monthly Revenue Forecast") in SOURCES
    assert "ALIV Finance View" in INDIVIDUAL_ONLY_LABELS
    rows = parse_capture(_tsv(
        ["GL FS Revenue by Type", "GL FS IS Breakdown", "GL Sub Account Description", "Oct-26", "Grand Total"],
        ["CONSUMER", "WEEKLY PREPAY PLANS", "PREPAID WEEKLY SUBSCRIPTION", "2,869,209", "2,869,209"],
        ["CONSUMER", "Total", "Total", "6,605,433", "6,605,433"],
        ["OTHER REVENUE", "OTHER REVENUE", "OTHER REVENUE", "16,561", "16,561"],
        ["OTHER REVENUE", "Total", "Total", "16,561", "16,561"],
        ["Grand Total", "Total", "Total", "8,927,705", "8,927,705"],
    ), "MONTH", OCT)
    assert source_values("ALIV Finance View", rows) == {"ALIV": {"Other": 16561.0}}


def test_aliv_finance_view_other_is_zero_when_the_row_is_hidden():
    from automations.actuals.revenue_validation_service import source_values

    rows = [{"GL FS Revenue by Type": "CONSUMER", "GL FS IS Breakdown": "Total", "_actual": "5"}]
    assert source_values("ALIV Finance View", rows) == {"ALIV": {"Other": 0.0}}


def test_cbl_residential_leaves_out_smart_home():
    """October: Total 6,348,308 - Smart Home 4,927 = 6,343,381 (statement 6,343)."""
    rows = [
        {"Company": "CBL", "GL Bus Code Name": "HFC FIXED NETWORK CONSUMER",
         "GL Account Mapping": "SMART HOME PRODUCTS REVENUE", "_actual": "4927"},
        {"Company": "CBL", "GL Bus Code Name": "HFC FIXED NETWORK CONSUMER",
         "GL Account Mapping": "Total", "_actual": "1918277"},
        {"Company": "CBL", "GL Bus Code Name": "Total", "GL Account Mapping": "Total",
         "_actual": "6348308"},
        {"Company": "Grand Total", "GL Bus Code Name": "Total", "GL Account Mapping": "Total",
         "_actual": "6348308"},
    ]
    assert source_values("CBL Consumer", rows) == {
        "CBL": {"Residential": 6343381.0, "_smart_home": 4927.0}
    }


def test_cbl_individual_other_is_smart_home_from_the_residential_tab():
    from automations.actuals.revenue_validation_service import combine_revenue_parts

    combined = combine_revenue_parts({"ALIV": {}, "CBL": {"_smart_home": 4927.0}})
    assert combined["CBL"] == {"Other": 4927.0}


def test_finance_view_is_no_longer_captured():
    from automations.actuals.revenue_validation_service import SOURCES

    assert all(label != "CBL Finance View" for _, label, _ in SOURCES)


def test_revenue_filters_use_the_forecast_settings_from_the_app(tmp_path):
    from datetime import date
    import xml.etree.ElementTree as ET
    from automations.actuals.revenue_validation_service import prepare_revenue_copy

    twb = tmp_path / "rev.twb"
    twb.write_text(
        "<workbook><datasources><datasource name='Parameters'>"
        "<column caption='Forecast Start' name='[P1]' param-domain-type='any' value='#2026-01-01#'>"
        "<calculation formula='#2026-01-01#'/></column></datasource></datasources>"
        "<worksheets><worksheet name='Tab'><table><view>"
        "<filter column='[ds].[my:GL Posting Date:ok]'/>"
        "<filter column='[ds].[none:Forecast Type:nk]'>"
        "<groupfilter function='member' member='\"FY27 Forecast_012026\"'/></filter>"
        "</view></table></worksheet></worksheets></workbook>",
        encoding="utf-8",
    )
    used = prepare_revenue_copy(
        twb, twb, ["Tab"], date(2026, 10, 31), "MONTH",
        tableau_settings={"forecast_type": "FY27 Forecast_092026",
                          "forecast_start": date(2026, 9, 1)},
    )
    root = ET.parse(twb).getroot()
    assert root.find(".//column[@caption='Forecast Start']").get("value") == "#2026-09-01#"
    member = root.find(".//filter[@column='[ds].[none:Forecast Type:nk]']/groupfilter")
    assert member.get("member") == '"FY27 Forecast_092026"'
    # The actuals window still ends after the closed month.
    months = [g.get("member") for g in root.iter("groupfilter") if g.get("level") == "[my:GL Posting Date:ok]"]
    assert months == ["202610"]
    assert used["Forecast Type"] == "FY27 Forecast_092026"
    assert used["Forecast Start"] == "09/01/2026"


def test_recurring_and_msa_aliv_move_the_intercompany_sub_accounts():
    """October: Recurring 3,538,073 - 7,200 = 3,530,873 (statement 3,531);
    MSA-ALIV 1,050,554 + 7,200 = 1,057,754 (statement 1,058), consolidated too."""
    from automations.actuals.revenue_validation_service import apply_combined_lines

    values = {"ALIV": {}, "CBL": {"Corporate - Recurring": 3538073.0}}
    individual = {"ALIV": {}, "CBL": {"Corporate - Recurring": 3538073.0}}
    parts = {"ALIV": {}, "CBL": {"_msa_total": 1050554.0, "_msa_intercompany": 7200.0}}
    notes = {"ALIV": [], "CBL": []}
    apply_combined_lines(values, individual, parts, notes)
    for bucket in (values, individual):
        assert bucket["CBL"]["Corporate - Recurring"] == 3530873.0
        assert bucket["CBL"]["MSA-ALIV"] == 1057754.0
    assert notes["CBL"] == []


def test_recurring_is_left_blank_without_the_intercompany_capture():
    from automations.actuals.revenue_validation_service import apply_combined_lines

    values = {"ALIV": {}, "CBL": {"Corporate - Recurring": 3538073.0}}
    individual = {"ALIV": {}, "CBL": {"Corporate - Recurring": 3538073.0}}
    notes = {"ALIV": [], "CBL": []}
    apply_combined_lines(values, individual, {"ALIV": {}, "CBL": {}}, notes)
    assert "Corporate - Recurring" not in values["CBL"]
    assert "Corporate - Recurring" not in individual["CBL"]
    assert "MSA-ALIV" not in values["CBL"]
    assert "420007" in notes["CBL"][0]
