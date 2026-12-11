"""SAC: ALIV statement vs Cable Bahamas Group_SAC (consolidated) vs Consumer + Corporate SAC.

Three lines, each the sum of GL sub codes: SAC, Less: Handset revenues, Net SAC.
Figures are October 2026 from the Group "SAC Forecast Details Monthly" tab.
"""
import sys
from datetime import date

from openpyxl import load_workbook

from automations.actuals import sac_validation_service as sac
from automations.actuals.revenue_validation_service import parse_capture

OCT = date(2026, 10, 1)

HEADER = ["GL FS Revenue by Type", "GL FS Type", "GL Sub Segment code", "Actual YTD"]
CONSUMER_ROWS = [
    ("ACCESSORY REVENUE", "470102", "-1,557"),
    ("DEVICE COMMISSIONS", "500105", "68,094"),
    ("DEVICE COST", "500001", "477,483"),
    ("", "500101", "11,385"),
    ("DEVICE REVENUE", "470001", "-507,427"),
    ("", "470201", "-25,000"),
    ("HANDSET PROMOTIONS", "470301", "250,458"),
    ("AMORTIZATION COSTS", "500201", "2,528"),
    ("OTHER COSTS", "500303", "4,167"),
    ("", "500302", "2,269"),
    ("SIM CARD REVENUE", "470101", "-39,480"),
    ("SIM CHARGES", "500301", "7,631"),
]
CORPORATE_ROWS = [
    ("DEVICE COST", "500005", "144,452"),
    ("DEVICE REVENUE", "470005", "-111,824"),
    ("", "470202", "-12,000"),
    ("AMORTIZATION COSTS", "500202", "32,447"),
]
# ALIV SAC_Finance holds the inventory provision and other charges; the Consumer
# workbook does not. 500105 (commissions) is in none of the individual workbooks yet.
FINANCE_CODES = {"500303", "500302"}
COMMISSIONS = {"500105"}


def _block(label, rows, skip=()):
    lines = []
    first = True
    for fs_type, code, value in rows:
        if code in skip:
            continue
        lines.append([label if first else "", fs_type, code, value])
        first = False
    lines.append(["", "Total", "", "999,999"])
    return lines


def _tsv(rows):
    return "\n".join("\t".join(r) for r in rows)


def group_capture():
    return _tsv(
        [HEADER]
        + _block("CONSUMER", CONSUMER_ROWS)
        + _block("CORPORATE", CORPORATE_ROWS)
        + [["Grand Total", "", "", "303,627"]]
    )


def consumer_capture(skip=()):
    return _tsv([HEADER] + _block("CONSUMER", CONSUMER_ROWS, set(skip) | FINANCE_CODES))


def finance_capture():
    rows = [r for r in CONSUMER_ROWS if r[1] in FINANCE_CODES]
    return _tsv([HEADER] + _block("CONSUMER", rows))


def corporate_capture():
    return _tsv([HEADER] + _block("CORPORATE", CORPORATE_ROWS))


def test_october_sub_codes_tie_to_statement_lines():
    codes = sac.code_totals(parse_capture(group_capture(), "MONTH", OCT))
    values = sac.line_values(codes)
    assert values[sac.SAC_LINE] == 750456
    assert values[sac.HANDSET_LINE] == 446830
    assert values[sac.NET_LINE] == 303626
    assert sac.unmapped_codes(codes) == []


def test_unknown_sub_code_is_reported():
    codes = {"500001": 10.0, "599999": 5.0}
    assert sac.unmapped_codes(codes) == ["599999"]


def test_compare_pass_and_review():
    assert sac.compare(750, 750, 750)["status"] == "PASS"
    review = sac.compare(750, 760, 750)
    assert review["status"] == "REVIEW REQUIRED"
    assert "above" in review["note"] and "Individual differs" in review["note"]
    assert sac.compare(750, None, 750)["status"] == "PENDING"


def _patch(monkeypatch, tmp_path):
    monkeypatch.setattr(
        "automations.actuals.revenue_validation_service.resolve_worksheet",
        lambda path, wanted: wanted,
    )
    monkeypatch.setattr(
        "automations.actuals.revenue_validation_service.prepare_revenue_copy",
        lambda source, destination, tabs, closed_period, basis, tableau_settings=None: {"Basis": basis},
    )
    monkeypatch.setattr(sac, "add_sub_code_rows", lambda path, tab: None)
    monkeypatch.setattr(
        "automations.actuals.adaptive_aliv_statement_reader.read_aliv_period",
        lambda path, period: {
            "SAC": (750.45625, 750.45625),
            "LESS: HANDSET REVENUES": (446.82911, 446.82911),
            "NET SAC": (303.62714, 303.62714),
        },
    )
    monkeypatch.setattr("shared.tableau_temp_copies.tableau_temp_folder", lambda: tmp_path / "temp")
    (tmp_path / "temp").mkdir(exist_ok=True)


def _run(tmp_path, consumer_skip=()):
    opened = []

    def capture(worksheet_name, tableau_workbook_path):
        name = opened[-1] if opened else ""
        if "Consumer" in name:
            return consumer_capture(consumer_skip)
        if "Corporate" in name:
            return corporate_capture()
        if "SAC_Finance" in name:
            return finance_capture()
        return group_capture()

    return sac.run_live_sac_validation(
        tableau_workbook_path=tmp_path / sac.CONSOLIDATED_WORKBOOK,
        aliv_fs_path=tmp_path / "aliv.xlsx",
        output_paths={"sac": tmp_path / "out", "tableau_raw_copies": tmp_path / "raw", "logs": tmp_path / "logs"},
        closed_period=OCT,
        capture=capture,
        opener=lambda tableau_workbook_path: opened.append(tableau_workbook_path),
        closer=lambda tableau_workbook_path: None,
        wait_seconds=0,
    ), opened


def test_live_run_three_lines_pass(tmp_path, monkeypatch):
    for name in (sac.CONSOLIDATED_WORKBOOK,) + sac.INDIVIDUAL_WORKBOOKS:
        (tmp_path / name).write_text("<workbook/>", encoding="utf-8")
    _patch(monkeypatch, tmp_path)
    result, opened = _run(tmp_path)
    assert len(opened) == 8
    month = result["companies"]["MONTH"]
    assert [month[l]["fs"] for l in sac.SAC_LINES] == [750, 447, 304]
    assert [month[l]["consolidated"] for l in sac.SAC_LINES] == [750, 447, 304]
    assert [month[l]["individual"] for l in sac.SAC_LINES] == [750, 447, 304]
    assert result["overall_status"] == "PASS"
    sheet = load_workbook(result["final_report"])["ALIV SAC"]
    assert [sheet[f"A{r}"].value for r in (7, 8, 9)] == ["SAC", "Less: Handset revenues", "Net SAC"]
    assert [sheet["B7"].value, sheet["C7"].value, sheet["D7"].value] == [750, 750, 750]
    assert sheet["C9"].value == 304
    assert not list((tmp_path / "temp").glob("*.twb"))


def test_missing_commissions_shows_on_sac_line(tmp_path, monkeypatch):
    for name in (sac.CONSOLIDATED_WORKBOOK,) + sac.INDIVIDUAL_WORKBOOKS:
        (tmp_path / name).write_text("<workbook/>", encoding="utf-8")
    _patch(monkeypatch, tmp_path)
    result, _ = _run(tmp_path, COMMISSIONS)
    month = result["companies"]["MONTH"]
    # 500105 Handset staff commissions 68,094 is missing from the individual workbooks.
    assert month["SAC"]["individual"] == 682
    assert month["SAC"]["v2"] == -68
    assert month["SAC"]["status"] == "REVIEW REQUIRED"
    assert month["Less: Handset revenues"]["status"] == "PASS"
    assert result["overall_status"] == "REVIEW REQUIRED"


def test_missing_individual_workbook_leaves_pending(tmp_path, monkeypatch):
    (tmp_path / sac.CONSOLIDATED_WORKBOOK).write_text("<workbook/>", encoding="utf-8")
    _patch(monkeypatch, tmp_path)
    result, _ = _run(tmp_path)
    net = result["companies"]["MONTH"]["Net SAC"]
    assert net["consolidated"] == 304 and net["individual"] is None
    assert net["status"] == "PENDING"
    assert "ALIV Consumer SAC.twb was not found" in net["note"]


def test_handset_revenues_use_consumer_and_corporate_only(tmp_path, monkeypatch):
    for name in (sac.CONSOLIDATED_WORKBOOK,) + sac.INDIVIDUAL_WORKBOOKS:
        (tmp_path / name).write_text("<workbook/>", encoding="utf-8")
    _patch(monkeypatch, tmp_path)
    # A revenue sub code showing up in SAC_Finance must not be added to Handset revenues.
    monkeypatch.setattr(
        sys.modules[__name__], "finance_capture",
        lambda: _tsv([HEADER] + _block("CONSUMER", [r for r in CONSUMER_ROWS if r[1] in FINANCE_CODES] + [("DEVICE REVENUE", "470001", "-9,000")])),
    )
    result, _ = _run(tmp_path)
    month = result["companies"]["MONTH"]
    assert month["Less: Handset revenues"]["individual"] == 447
    assert month["Net SAC"]["individual"] == 304
