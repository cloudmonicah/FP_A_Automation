from datetime import date

from openpyxl import Workbook

from automations.actuals.direct_cost_individual_merge import _extract


def _crosstab():
    wb = Workbook()
    ws = wb.active
    ws.append([None, None, "August 2026", "Grand Total"])
    ws.append(["Company", "GL Account Mapping", "Actual", "Actual"])
    ws.append(["ALIV", "INTERCONNECT COST", 1200, 2500])
    ws.append(["ALIV", "INTERCONNECT COST", 300, 500])
    ws.append(["CBL", "INTERCONNECT COST", 999, 999])
    ws.append(["ALIV", "Grand Total", 9999, 9999])
    return ws


def test_extract_sums_matching_rows_in_thousands():
    route = {"company": "ALIV", "fs_line": "Interconnect", "tableau_categories": ["INTERCONNECT COST"]}
    monthly, ytd, note = _extract(_crosstab(), route, date(2026, 8, 31))
    assert (monthly, ytd) == (2, 3)  # 1,500 and 3,000 dollars, rounded to $000
    assert "Summed 2" in note


def test_extract_reports_missing_category():
    route = {"company": "ALIV", "fs_line": "Media", "tableau_categories": ["MEDIA"]}
    monthly, ytd, note = _extract(_crosstab(), route, date(2026, 8, 31))
    assert monthly is None and ytd is None
    assert "No exact matching" in note


def test_reseller_commissions_reads_only_top_up_and_plan_rows():
    """Consumer Sales 'Direct Costs Details': the Total also holds DEVICE
    COMMISSIONS, so only TOP UP & PLAN rows count. October 2026 capture:
    257,287 + 9,921 + 31,741 = 298,949 -> 299."""
    from automations.actuals.mapping import INDIVIDUAL_DIRECT_COST_MAPPINGS

    route = next(r for r in INDIVIDUAL_DIRECT_COST_MAPPINGS if r["fs_line"] == "Reseller Commissions")
    wb = Workbook()
    ws = wb.active
    ws.append([None, None, None, None, "July 2026", "October 2026", "Grand Total"])
    ws.append(["Company", "GL Account Mapping", "GL Sub Segment code", "GL Sub Account Description",
               "Actual YTD", "Actual YTD", "Actual YTD"])
    ws.append(["ALIV", "DEVICE COMMISSIONS", 500105, "HANDSET", 97438, 68094, 165532])
    ws.append(["ALIV", "TOP UP & PLAN COMMISSION", 560101, "RECHARGE DEALERS", 264935, 257287, 522222])
    ws.append(["ALIV", "TOP UP & PLAN COMMISSION", 560102, "KIOSKS", 15045, 9921, 24966])
    ws.append(["ALIV", "TOP UP & PLAN COMMISSION", 560103, "BTS RECHARGE", 30222, 31741, 61963])
    ws.append(["ALIV", "Total", "Total", "Total", 407640, 367043, 774683])
    monthly, ytd, _ = _extract(ws, route, date(2026, 10, 31))
    assert (monthly, ytd) == (299, 609)  # YTD 310,202 + 298,949


def test_push_to_talk_is_added_to_reseller_commissions_with_ytd_to_the_closed_month():
    """ALIV Business tab shows the whole year: November must not be in YTD,
    and CBL rows are ignored."""
    from automations.actuals.mapping import INDIVIDUAL_DIRECT_COST_MAPPINGS

    route = next(r for r in INDIVIDUAL_DIRECT_COST_MAPPINGS
                 if r["fs_line"] == "Reseller Commissions - Push to Talk")
    assert route["add_to"] == "Reseller Commissions"
    assert route["individual_tableau_worksheet"] == "Group Direct Costs Details - Actual v Budget"
    wb = Workbook()
    ws = wb.active
    ws.append([None, None, None, None, "July 2026", "July 2026", "October 2026", "October 2026",
               "November 2026", "Grand Total"])
    ws.append(["Company", "GL Account Mapping", "GL Sub Segment code", "GL Sub Account Description",
               "Actual", "Budget", "Actual", "Budget", "Actual", "Actual"])
    ws.append(["ALIV", "PUSH TO TALK COMMISSION", 560104, "COMMISSIONS - PUSH TO TALK",
               70000, 40000, 49476, 40000, 49000, 168476])
    ws.append(["ALIV", "Total", "", "", 70000, 40000, 49476, 40000, 49000, 168476])
    ws.append(["CBL", "PBX", 580201, "PBX COSTS", 1, 1, 164727, 10000, 3, 164731])
    monthly, ytd, _ = _extract(ws, route, date(2026, 10, 31))
    assert (monthly, ytd) == (49, 119)  # 70,000 + 49,476; November left out


def test_internet_bandwidth_adds_business_code_bs_from_aliv_business():
    """October 2026: Engineering HF + TT = 32,464; ALIV Business BS = 24,161;
    together 56,625 -> 57 (statement 57)."""
    from automations.actuals.mapping import INDIVIDUAL_DIRECT_COST_MAPPINGS

    route = next(r for r in INDIVIDUAL_DIRECT_COST_MAPPINGS
                 if r["fs_line"] == "Internet Bandwidth - ALIV Business")
    assert route["add_to"] == "Internet Bandwidth"
    assert route["individual_tableau_workbook"].endswith(
        "Direct Costs_Internet Bandwidth_Aliv Business.twb")
    wb = Workbook()
    ws = wb.active
    ws.append([None, None, None, None, "July 2026", "October 2026", "November 2026"])
    ws.append(["Company", "GL Account Mapping", "GL Sub Segment code", "GL Sub Account Description",
               "Actual", "Actual", "Actual"])
    ws.append(["CBL", "INTERCONNECT CAPACITY", 570001, "INTERNET BANDWIDTH", 0, 24161, 4855])
    ws.append(["CBL", "Total", "", "", 0, 24161, 4855])
    monthly, ytd, _ = _extract(ws, route, date(2026, 10, 31))
    assert (monthly, ytd) == (24, 24)
