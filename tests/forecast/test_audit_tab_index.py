"""Two long Tableau tabs that start alike must not swap data in the audit workbook.

Excel cuts sheet titles to 31 characters, so the ENGINEERING and ALIV BUSINESS
bandwidth tabs both shorten to "CBL Direct Cost - INTERNET BAND...". The paste
step used to guess by prefix and gave ALIV BUSINESS the ENGINEERING rows.
"""
import pytest
from openpyxl import Workbook

from automations.forecast.excel_service import AUDIT_INDEX_SHEET, read_tableau_audit_sheet
from automations.forecast.service import write_tableau_audit_workbook

ENG = "CBL Direct Cost - INTERNET BANDWIDTH (ENGINEERING) Forecast"
BIZ = "CBL Direct Cost - INTERNET BANDWIDTH (ALIV BUSINESS) Forecast"


def _extracts():
    return {
        ENG: [{"Bus Code Name": "HF", "Vendor Name": "BTC", "Jul-26": 2838}],
        BIZ: [{"Bus Code Name": "BS", "Vendor Name": "LIME", "Jul-26": 4855}],
    }


def test_each_bandwidth_tab_reads_its_own_rows(tmp_path):
    audit = write_tableau_audit_workbook(_extracts(), tmp_path / "audit.xlsx")

    eng = read_tableau_audit_sheet(audit, ENG)
    biz = read_tableau_audit_sheet(audit, BIZ)

    assert [r["Bus Code Name"] for r in eng] == ["HF"]
    assert [r["Bus Code Name"] for r in biz] == ["BS"]


def test_unknown_tab_is_an_error_not_a_guess(tmp_path):
    audit = write_tableau_audit_workbook(_extracts(), tmp_path / "audit.xlsx")
    with pytest.raises(RuntimeError, match="not found"):
        read_tableau_audit_sheet(audit, "CBL Direct Cost - INTERNET BANDWIDTH (OTHER) Forecast")


def test_old_audit_without_index_refuses_collided_titles(tmp_path):
    # An extract saved before the index existed: shortened, suffixed titles only.
    wb = Workbook()
    wb.remove(wb.active)
    for title, code in [("CBL Direct Cost - INTERNET BAND", "HF"), ("CBL Direct Cost - INTERNET BA_2", "BS")]:
        ws = wb.create_sheet(title)
        ws.append(["Bus Code Name", "Jul-26"])
        ws.append([code, 1])
    path = tmp_path / "old_audit.xlsx"
    wb.save(path)

    with pytest.raises(RuntimeError, match="can't be told apart"):
        read_tableau_audit_sheet(path, BIZ)


def test_index_sheet_is_written(tmp_path):
    from openpyxl import load_workbook

    audit = write_tableau_audit_workbook(_extracts(), tmp_path / "audit.xlsx")
    rows = list(load_workbook(audit)[AUDIT_INDEX_SHEET].iter_rows(values_only=True))
    assert rows[0] == ("Tableau Worksheet", "Audit Sheet")
    assert {r[0] for r in rows[1:]} == {ENG, BIZ}
