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
            "MSA-ALIV": 1097582.0,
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


def test_aliv_other_and_msa_aliv_combine_two_captures():
    """ALIV Other = 3,302 (Corporate) + 13,260 (Consumer) = 16,562 -> 17.
    MSA-ALIV = 1,050,554 (MSA workbook) + 6,950 (420007) + 250 (420008) -> 1,058."""
    from automations.actuals.revenue_validation_service import (
        combine_revenue_parts,
        parse_capture,
        source_values,
    )

    consumer = [
        {"Company": "ALIV", "GL FS Type": "PAY IN ADVANCE", "GL FS IS Breakdown": "Total", "_actual": "5926993"},
        {"Company": "ALIV", "GL FS Type": "OTHER REVENUE", "GL FS IS Breakdown": "Total", "_actual": "13260"},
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
    assert combined["ALIV"] == {"Other": 16562.0}
    assert combined["CBL"] == {"MSA-ALIV": 1057754.0}


def test_combined_line_left_out_when_a_piece_is_missing():
    from automations.actuals.revenue_validation_service import combine_revenue_parts

    assert combine_revenue_parts({"ALIV": {"_other_consumer": 1.0}, "CBL": {}}) == {"ALIV": {}, "CBL": {}}
