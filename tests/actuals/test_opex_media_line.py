def _media_rows():
    month, ytd = "September 2026 Actual YTD", "Grand Total Actual YTD"
    return [
        {"Company": "CBL", "GL FS Category": "MARKETING", month: "120,000", ytd: "350,000"},
        {"Company": "", "GL FS Category": "CORPORATE SALES", month: "46,000", ytd: "159,000"},
        {"Company": "CBL Total", "GL FS Category": "", month: "166,000", ytd: "509,000"},
    ]


def test_media_line_comes_from_the_media_only_tab():
    from datetime import date
    from automations.actuals.opex_validation_service import add_media_line, media_totals

    period = date(2026, 9, 30)
    assert media_totals(_media_rows(), period, "MONTH") == 166000
    assert media_totals(_media_rows(), period, "YTD") == 509000
    assert media_totals([], period) == 0.0

    values = {"ALIV": {"ALIV TOTAL": 1.0}, "CBL": {"MARKETING": 166000.0, "CBL TOTAL": 5875000.0}}
    add_media_line(values, _media_rows(), period, "MONTH")
    assert values["CBL"]["MEDIA"] == 166000
    assert values["CBL"]["CBL TOTAL"] == 6041000
