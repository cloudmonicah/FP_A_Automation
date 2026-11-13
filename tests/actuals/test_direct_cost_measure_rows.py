def test_measure_rows_view_reads_actual_month_and_ytd():
    from datetime import date
    from automations.actuals.direct_cost_individual_merge import _extract_measure_rows

    rows = [
        ("", "July 2026", "August 2026", "September 2026", "October 2026", "Grand Total"),
        ("Actual", "1,200,000", "1,284,000", "1,693,400", "", "4,177,400"),
        ("Budget", "1,100,000", "1,100,000", "1,100,000", "1,100,000", "4,400,000"),
    ]
    monthly, ytd, note = _extract_measure_rows(rows, date(2026, 9, 30))
    assert (monthly, ytd) == (1693, 4177)


def test_other_layouts_are_left_alone():
    from datetime import date
    from automations.actuals.direct_cost_individual_merge import _extract_measure_rows

    rows = [("Company", "GL Account Mapping", "Grand Total"), ("CBL", "DTH", "100")]
    assert _extract_measure_rows(rows, date(2026, 9, 30)) is None
