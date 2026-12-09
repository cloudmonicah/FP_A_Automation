"""Board Expenses hides months with nothing posted (October 2026: no July/August)."""
from datetime import date
from decimal import Decimal

import pytest

from automations.actuals.individual_opex_crosstab_parser import extract_monthly_ytd

RAW = (
    "Company\tGL Sub Segment code\tGL Sub Account Description\tSeptember 2026\tOctober 2026\tGrand Total\n"
    "ALIV\t626013\tGEN ADMIN - BOARD MEETING COSTS\t7,493\t750\t8,243\n"
    "Grand Total\tTotal\tTotal\t7,493\t750\t8,243\n"
)


def _raw(tmp_path):
    path = tmp_path / "board.txt"
    path.write_text(RAW, encoding="utf-8")
    return path


def test_hidden_months_count_as_zero_when_allowed(tmp_path):
    result = extract_monthly_ytd(_raw(tmp_path), "ALIV", date(2026, 10, 1), missing_months_zero=True)
    assert result["MONTH"] == Decimal(750)
    assert result["YTD"] == Decimal(8243)


def test_hidden_closed_month_is_zero(tmp_path):
    result = extract_monthly_ytd(_raw(tmp_path), "ALIV", date(2026, 11, 1), missing_months_zero=True)
    assert result["MONTH"] == Decimal(0)
    assert result["YTD"] == Decimal(8243)


def test_hidden_months_still_fail_for_other_tabs(tmp_path):
    with pytest.raises(ValueError, match="Missing Actual YTD reporting months"):
        extract_monthly_ytd(_raw(tmp_path), "ALIV", date(2026, 10, 1))


def test_board_expenses_source_allows_hidden_months():
    from automations.actuals.mapping import OPEX_MAPPINGS

    for company in ("ALIV", "CBL"):
        route = next(m for m in OPEX_MAPPINGS if m["company"] == company and m["fs_line"] in ("General and Administration", "General & Administration"))
        board = [s for s in route["individual_sources"] if "Board Expenses" in str(s["workbook"])]
        assert board and board[0]["missing_months_zero"] is True
