"""Actuals Validation: reading tabs from Tableau Server instead of Desktop."""

from __future__ import annotations

import threading
from io import BytesIO

import pytest
from openpyxl import Workbook

from automations.actuals import tableau_source
from automations.actuals.tableau_source import DESKTOP, SERVER, crosstab_text


def _xlsx(build) -> bytes:
    book = Workbook()
    build(book.active)
    out = BytesIO()
    book.save(out)
    return out.getvalue()


def _two_header_tab(sheet):
    # Row 1: month spanning Actual / Budget; row 2: the measures.
    sheet.append(["Company", "GL", "October 2026", None])
    sheet.append([None, None, "Actual", "Budget"])
    sheet.merge_cells("C1:D1")
    sheet.append(["ALIV", "620020 Rent", 1500.0, 1200.5])
    sheet.append([None, "620030 Power", -25.25, 0.0])
    sheet.merge_cells("A3:A4")  # company label spans its lines
    sheet.append(["Total", None, 1474.75, 1200.5])
    sheet.merge_cells("A5:B5")  # "Total" spans the label columns
    sheet.append([None, None, None, None])  # empty line is dropped


def test_crosstab_text_reads_like_the_desktop_copy():
    lines = crosstab_text(_xlsx(_two_header_tab)).split("\r\n")
    assert lines[:5] == [
        "Company\tGL\tOctober 2026\t",
        "\t\tActual\tBudget",
        "ALIV\t620020 Rent\t1500\t1200.5",
        "ALIV\t620030 Power\t-25.25\t0",
        "Total\tTotal\t1474.75\t1200.5",
    ]
    assert lines[5:] == [""]  # ends with one line break, empty line gone


def test_percentages_read_as_desktop_shows_them():
    def tab(sheet):
        sheet.append(["Rent", 1500.0, 0.125])
        sheet["C1"].number_format = "0.0%"

    assert crosstab_text(_xlsx(tab)) == "Rent\t1500\t12.5%\r\n"


def test_crosstab_text_of_an_empty_sheet_is_empty():
    assert crosstab_text(_xlsx(lambda sheet: None)) == ""


class FakeReader:
    def __init__(self, content=b""):
        self.content = content
        self.made_current = []
        self.published = []
        self.closed = False
        self.raw_output_folder = None

    def make_current(self, path):
        self.made_current.append(path.name)
        self.published.append(path.name)

    def download(self, path, tab, sequence_number=None):
        return self.content, tab

    def close(self):
        self.closed = True


def test_desktop_is_the_default():
    assert not tableau_source.from_server()
    with tableau_source.reading_from(DESKTOP):
        assert not tableau_source.from_server()


def test_server_reads_publish_then_download_and_sign_in_once(tmp_path):
    reader = FakeReader(_xlsx(_two_header_tab))
    made = []

    def factory(path, credentials):
        made.append(credentials)
        return reader

    from automations.actuals.tableau_desktop_export_service import (
        get_tableau_crosstab_text,
    )

    twb = tmp_path / "OPEX copy.twb"
    with tableau_source.reading_from(SERVER, {"user": "me"}, reader_factory=factory):
        assert tableau_source.from_server()
        first = get_tableau_crosstab_text(
            worksheet_name="Group OPEX", tableau_workbook_path=str(twb)
        )
        get_tableau_crosstab_text(worksheet_name="Group OPEX", tableau_workbook_path=str(twb))
        assert tableau_source.published_this_run() == ["OPEX copy.twb"] * 2
    assert first.startswith("Company\tGL\tOctober 2026")
    assert made == [{"user": "me"}]  # signed in once for the run
    assert reader.closed
    assert not tableau_source.from_server()


def test_server_rows_parse_like_desktop_rows(tmp_path):
    from automations.actuals.tableau_desktop_export_service import (
        get_tableau_crosstab_rows,
    )

    reader = FakeReader(_xlsx(_two_header_tab))
    with tableau_source.reading_from(SERVER, None, reader_factory=lambda p, c: reader):
        rows = get_tableau_crosstab_rows(
            worksheet_name="Group OPEX",
            tableau_workbook_path=str(tmp_path / "a.twb"),
            raw_output_folder=tmp_path,
            sequence_number=3,
        )
    assert rows
    assert reader.raw_output_folder == tmp_path


def test_an_empty_server_tab_is_an_error(tmp_path):
    reader = FakeReader(_xlsx(lambda sheet: None))
    with tableau_source.reading_from(SERVER, None, reader_factory=lambda p, c: reader):
        with pytest.raises(Exception, match="empty table"):
            tableau_source.read_text(tmp_path / "a.twb", "Group OPEX")


def test_server_mode_opens_no_tableau_desktop_and_skips_waits(monkeypatch, tmp_path):
    import time

    from automations.forecast import tableau_service

    def must_not_run(*args, **kwargs):
        raise AssertionError("Tableau Desktop was started")

    monkeypatch.setattr(tableau_service.subprocess, "Popen", must_not_run, raising=False)
    monkeypatch.setattr(tableau_service.os, "startfile", must_not_run, raising=False)
    monkeypatch.setattr(time, "sleep", must_not_run)
    twb = tmp_path / "a.twb"
    twb.write_text("<workbook/>", encoding="utf-8")
    with tableau_source.reading_from(SERVER, None, reader_factory=lambda p, c: FakeReader()):
        tableau_service.open_tableau_workbook(tableau_workbook_path=str(twb))
        tableau_source.desktop_wait(8)


def test_the_choice_belongs_to_the_thread_that_runs():
    seen = []
    with tableau_source.reading_from(SERVER, None, reader_factory=lambda p, c: FakeReader()):
        other = threading.Thread(target=lambda: seen.append(tableau_source.from_server()))
        other.start()
        other.join()
    assert seen == [False]
