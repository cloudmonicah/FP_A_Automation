"""Step 4: validated Excel workbooks are copied to their OneDrive department folders."""
import pytest

from automations.forecast import mapping
from automations.forecast import onedrive_publish as od


def _step3(*items):
    return {"results": [{"category": "OPEX", **item} for item in items]}


def test_every_forecast_workbook_has_a_folder():
    for route in mapping.FORECAST_ROUTES:
        assert od.department_folder(route["workbook"].replace("_Aug ", "_Nov ")), route["workbook"]
    assert od.department_folder("FY27 MOBILE SAC COMMISSIONS_Nov Forecast.xlsx") == "Consumer Sales"
    assert od.department_folder("FY27 Something New_Nov Forecast.xlsx") is None


def test_only_workbooks_that_passed_are_copied():
    plan = od.excel_publish_plan(
        "OPEX",
        _step3(
            {"forecast_workbook": "FY27 OPEX Legal_Nov Forecast.xlsx", "status": "PASS"},
            {"forecast_workbook": "FY27 OPEX Legal_Nov Forecast.xlsx", "status": "NOT VALIDATED"},
            {"forecast_workbook": "FY27 OPEX Human Resources_Nov Forecast.xlsx", "status": "FAIL"},
            {"forecast_workbook": "FY27 OPEX Operations_Nov Forecast.xlsx", "status": "NOT VALIDATED"},
            {"forecast_workbook": "FY27 CORPORATE REVENUE_Nov Forecast.xlsx", "status": "PASS", "category": "Revenue"},
        ),
    )
    assert plan["copy"] == ["FY27 OPEX Legal_Nov Forecast.xlsx"]
    assert [n for n, _ in plan["skipped"]] == [
        "FY27 OPEX Human Resources_Nov Forecast.xlsx",
        "FY27 OPEX Operations_Nov Forecast.xlsx",
    ]


def _shared(tmp_path):
    root = tmp_path / "FY27 Forecast Workbooks"
    for folder in ("Legal", "Finance"):
        (root / folder).mkdir(parents=True)
    return root


def test_copy_replaces_same_name_and_archives_earlier_months(tmp_path):
    out = tmp_path / "out"
    out.mkdir()
    (out / "FY27 OPEX Legal_Nov Forecast.xlsx").write_text("new")
    (out / "FY27 Legal BOARD EXPENSES_Nov Forecast.xlsx").write_text("board")
    root = _shared(tmp_path)
    (root / "Legal" / "FY27 OPEX Legal_Nov Forecast.xlsx").write_text("old")
    (root / "Legal" / "FY27 OPEX Legal_Oct Forecast.xlsx").write_text("october")
    result = od.copy_category_to_onedrive(
        category="OPEX",
        step3_result=_step3(
            {"forecast_workbook": "FY27 OPEX Legal_Nov Forecast.xlsx", "status": "PASS"},
            {"forecast_workbook": "FY27 Legal BOARD EXPENSES_Nov Forecast.xlsx", "status": "PASS"},
            {"forecast_workbook": "FY27 OPEX Service Delivery_Nov Forecast.xlsx", "status": "PASS"},
        ),
        output_folder=out,
        shared_folder=root,
        log_folder=tmp_path / "logs",
    )
    assert (root / "Legal" / "FY27 OPEX Legal_Nov Forecast.xlsx").read_text() == "new"
    # The earlier month goes to the folder's Archive (made if missing).
    assert not (root / "Legal" / "FY27 OPEX Legal_Oct Forecast.xlsx").exists()
    assert (root / "Legal" / "ARCHIVE" / "FY27 OPEX Legal_Oct Forecast.xlsx").read_text() == "october"
    assert (root / "Legal" / "FY27 Legal BOARD EXPENSES_Nov Forecast.xlsx").read_text() == "board"
    status = {r["workbook"]: (r["status"], r["note"]) for r in result["results"]}
    assert status["FY27 OPEX Legal_Nov Forecast.xlsx"] == (
        "COPIED", "Replaced in Legal; moved to Archive: FY27 OPEX Legal_Oct Forecast.xlsx"
    )
    assert status["FY27 Legal BOARD EXPENSES_Nov Forecast.xlsx"] == ("COPIED", "Copied to Legal")
    # Not in the output folder -> failed, others still copied.
    assert status["FY27 OPEX Service Delivery_Nov Forecast.xlsx"][0] == "FAILED"
    assert (result["copied"], result["failed"]) == (2, 1)
    assert result["log_file"]


def test_missing_shared_folder_explains_the_shortcut(tmp_path, monkeypatch):
    monkeypatch.setattr(od, "onedrive_roots", lambda: [tmp_path])
    monkeypatch.setattr(od.settings, "get_path", lambda key: None)
    # A personal folder of the same name without department folders is ignored.
    (tmp_path / "FY27 Forecast Workbooks").mkdir()
    with pytest.raises(Exception, match="Add shortcut to My files"):
        od.shared_forecast_folder("FY27")
    (tmp_path / "Shortcuts" / "FY27 Forecast Workbooks" / "Finance").mkdir(parents=True)
    assert od.shared_forecast_folder("FY27") == tmp_path / "Shortcuts" / "FY27 Forecast Workbooks"


def test_no_shared_folder_fails_each_workbook_without_copying(tmp_path, monkeypatch):
    monkeypatch.setattr(od, "onedrive_roots", lambda: [])
    monkeypatch.setattr(od.settings, "get_path", lambda key: None)
    result = od.copy_category_to_onedrive(
        category="OPEX",
        step3_result=_step3({"forecast_workbook": "FY27 OPEX Legal_Nov Forecast.xlsx", "status": "PASS"}),
        output_folder=tmp_path,
    )
    assert result["failed"] == 1 and "Add shortcut" in result["folder_problem"]


def test_without_step3_every_category_workbook_is_copied(tmp_path):
    names = od.category_excel_workbooks("Other", "Nov")
    assert "FY27 CBL BELOW THE LINE_Nov Forecast.xlsx" in names
    assert "FY27 MOBILE SAC COMMISSIONS_Nov Forecast.xlsx" in names
    assert len(names) == len(set(names)) == 6
    out = tmp_path / "out"
    out.mkdir()
    for name in names:
        (out / name).write_text(name)
    root = tmp_path / "FY27 Forecast Workbooks"
    for folder in ("Finance", "ALIV Business", "Consumer Solutions", "Consumer Sales"):
        (root / folder).mkdir(parents=True)
    result = od.copy_category_to_onedrive(
        category="Other", month_abbr="Nov", output_folder=out, shared_folder=root
    )
    assert (result["copied"], result["failed"], result["skipped"]) == (6, 0, 0)
    assert (root / "Consumer Sales" / "FY27 MOBILE SAC COMMISSIONS_Nov Forecast.xlsx").is_file()
    assert (root / "Consumer Solutions" / "FY27 MOBILE CONSUMER SAC_Nov Forecast.xlsx").is_file()


def test_routes_can_be_narrowed_to_one_workbook():
    legal = mapping.routes_for(["OPEX"], ["FY27 OPEX Legal_Aug Forecast.xlsx"])
    assert legal and {r["workbook"] for r in legal} == {"FY27 OPEX Legal_Aug Forecast.xlsx"}
    assert mapping.forecast_workbooks("Other")[0].endswith("_Aug Forecast.xlsx")
    with pytest.raises(ValueError):
        mapping.routes_for(["OPEX"], ["Nope.xlsx"])


def test_one_workbook_run_replaces_only_its_rows(tmp_path):
    from shared.forecast_validation_report import merge_saved_results

    def run(results, workbooks=None):
        return merge_saved_results(
            output_folder=tmp_path, forecast_month=11, forecast_year=2026,
            forecast_type="FY27 Forecast_102026", categories_run=["OPEX"],
            results=results, workbooks_run=workbooks,
        )

    run([
        {"category": "OPEX", "forecast_workbook": "A_Nov Forecast.xlsx", "status": "FAIL"},
        {"category": "OPEX", "forecast_workbook": "B_Nov Forecast.xlsx", "status": "PASS"},
    ])
    merged = run(
        [{"category": "OPEX", "forecast_workbook": "A_Nov Forecast.xlsx", "status": "PASS"}],
        ["A_Nov Forecast.xlsx"],
    )
    rows = sorted((r["forecast_workbook"], r["status"]) for r in merged)
    assert rows == [("A_Nov Forecast.xlsx", "PASS"), ("B_Nov Forecast.xlsx", "PASS")]


def test_copy_only_the_named_workbook(tmp_path):
    out = tmp_path / "out"
    out.mkdir()
    for name in ("FY27 OPEX Legal_Nov Forecast.xlsx", "FY27 Legal BOARD EXPENSES_Nov Forecast.xlsx"):
        (out / name).write_text("x")
    root = _shared(tmp_path)
    result = od.copy_category_to_onedrive(
        category="OPEX", output_folder=out, shared_folder=root,
        names=["FY27 OPEX Legal_Nov Forecast.xlsx"],
    )
    assert result["copied"] == 1
    assert not (root / "Legal" / "FY27 Legal BOARD EXPENSES_Nov Forecast.xlsx").exists()


def test_shortcut_named_after_the_owner_is_found(tmp_path, monkeypatch):
    monkeypatch.setattr(od, "onedrive_roots", lambda: [tmp_path])
    monkeypatch.setattr(od.settings, "get_path", lambda key: None)
    shortcut = tmp_path / "Stacy Brown-Johnson's files - FY27 Forecast Workbooks"
    (shortcut / "Finance").mkdir(parents=True)
    assert od.shared_forecast_folder("FY27") == shortcut


def test_archive_keeps_later_months_and_other_workbooks(tmp_path):
    folder = tmp_path / "ALIV Business"
    (folder / "Archive").mkdir(parents=True)
    for name in (
        "FY27 ALIV DIRECT COSTS PUSH TO TALK_Dec Forecast.xlsx",   # just copied
        "FY27 ALIV DIRECT COSTS PUSH TO TALK_Nov FORECAST.xlsx",   # earlier -> Archive
        "FY27 ALIV DIRECT COSTS PUSH TO TALK_Jan Forecast.xlsx",   # later in the FY -> stays
        "FY27 OPEX ALIV Business_Nov Forecast.xlsx",               # other workbook -> stays
        "ALIV_Business_Forecast_Submission_November_2026.xlsx",    # not a forecast file
    ):
        (folder / name).write_text(name)
    (folder / "Archive" / "FY27 ALIV DIRECT COSTS PUSH TO TALK_Nov FORECAST.xlsx").write_text("older copy")
    moved, later = od.archive_older_months(folder, "FY27 ALIV DIRECT COSTS PUSH TO TALK_Dec Forecast.xlsx")
    assert moved == ["FY27 ALIV DIRECT COSTS PUSH TO TALK_Nov FORECAST.xlsx"]
    assert later == ["FY27 ALIV DIRECT COSTS PUSH TO TALK_Jan Forecast.xlsx"]
    archive = folder / "Archive"
    assert (archive / "FY27 ALIV DIRECT COSTS PUSH TO TALK_Nov FORECAST.xlsx").read_text() == "older copy"
    assert (archive / "FY27 ALIV DIRECT COSTS PUSH TO TALK_Nov FORECAST (2).xlsx").is_file()
    assert sorted(p.name for p in folder.iterdir() if p.is_file()) == [
        "ALIV_Business_Forecast_Submission_November_2026.xlsx",
        "FY27 ALIV DIRECT COSTS PUSH TO TALK_Dec Forecast.xlsx",
        "FY27 ALIV DIRECT COSTS PUSH TO TALK_Jan Forecast.xlsx",
        "FY27 OPEX ALIV Business_Nov Forecast.xlsx",
    ]
