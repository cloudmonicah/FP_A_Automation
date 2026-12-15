"""Update Workbook Filters page: one workbook or several, save and optionally publish."""
from datetime import date

import pytest

from automations.forecast import publish_service as pub
from tests.forecast.test_publish_service import _twb
from ui.workbook_update_view import default_forecast_start, describe_period, parse_forecast_start


class FakePublisher:
    instances = []

    def __init__(self, server, username, password, site):
        self.server, self.username, self.site = server, username, site
        self.published = []
        self.closed = False
        FakePublisher.instances.append(self)

    archive = False  # True: the file's server workbook is in an Archive project

    def find(self, content_url):
        from types import SimpleNamespace

        return SimpleNamespace(content_url=content_url, name="Legal", project_id="p1")

    def refuse_archive(self, project_id, name, path=None):
        if self.archive:
            from shared.friendly_errors import PlainLanguageError

            raise PlainLanguageError(f"{name} is in an archive project")

    def publish(self, path, content_url=None, *, existing=None, show_tabs=None):
        content_url = content_url or getattr(existing, "content_url", None)
        self.published.append((path.name, content_url, path.read_text(encoding="utf-8")))
        self.show_tabs = show_tabs
        return {"project": "Finance", "name": "Legal", "webpage_url": "http://server/legal",
                "content_url": "Legal"}

    # Looking up by project and name (for files with no or a wrong server ID).
    server_workbooks = {}

    def find_by_name(self, project, name):
        return self.server_workbooks.get((project, name))

    def publish_new(self, path, project, name, *, show_tabs=True):
        self.published.append((path.name, None, path.read_text(encoding="utf-8")))
        self.created = (project, name, show_tabs)
        return {"project": project, "name": name, "content_url": "FY27FORECASTWORKBOOKS"}

    def close(self):
        self.closed = True


def test_current_period_is_read_from_the_file(tmp_path):
    period = pub.read_workbook_period(_twb(tmp_path))
    assert period == {
        "forecast_start": [date(2026, 10, 1)],
        "forecast_types": ["FY27 Forecast_082026", "FY27 Forecast_092026"],
    }


def test_save_only_does_not_sign_in(tmp_path):
    FakePublisher.instances.clear()
    path = _twb(tmp_path)
    result = pub.update_one_workbook(
        path,
        forecast_start=date(2026, 11, 1),
        forecast_type="FY27 Forecast_102026",
        publisher_factory=FakePublisher,
        log_folder=tmp_path / "logs",
    )
    assert not FakePublisher.instances
    assert result["saved"] and not result["published"]
    assert result["before"]["forecast_start"] == [date(2026, 10, 1)]
    assert pub.read_workbook_period(path) == {
        "forecast_start": [date(2026, 11, 1)],
        "forecast_types": ["FY27 Forecast_102026"],
    }
    log = (tmp_path / "logs").glob("Workbook Update Legal *.log")
    assert "Published: no" in next(log).read_text(encoding="utf-8")


def test_publish_sends_the_saved_file(tmp_path):
    FakePublisher.instances.clear()
    path = _twb(tmp_path)
    result = pub.update_one_workbook(
        path,
        forecast_start=date(2026, 11, 1),
        forecast_type="FY27 Forecast_102026",
        publish=True,
        username="me",
        password="secret-pw",
        publisher_factory=FakePublisher,
        log_folder=tmp_path / "logs",
    )
    publisher = FakePublisher.instances[0]
    assert publisher.server == "http://10.160.39.21" and publisher.closed
    name, content_url, text = publisher.published[0]
    assert (name, content_url) == ("Legal.twb", "Legal")
    assert "#2026-11-01#" in text and "FY27 Forecast_102026" in text
    assert result["published"] and result["url"] == "http://server/legal"
    log_text = next((tmp_path / "logs").glob("*.log")).read_text(encoding="utf-8")
    assert "secret-pw" not in log_text


def test_failed_sign_in_leaves_the_file_unchanged(tmp_path):
    path = _twb(tmp_path)
    before = path.read_text(encoding="utf-8")

    def refuse(*args):
        raise RuntimeError("401 Unauthorized")

    with pytest.raises(RuntimeError):
        pub.update_one_workbook(
            path,
            forecast_start=date(2026, 11, 1),
            forecast_type="FY27 Forecast_102026",
            publish=True,
            username="me",
            password="x",
            publisher_factory=refuse,
        )
    assert path.read_text(encoding="utf-8") == before


def test_bad_forecast_type_is_refused_before_saving(tmp_path):
    path = _twb(tmp_path)
    before = path.read_text(encoding="utf-8")
    with pytest.raises(ValueError, match="FY27 Forecast_102026"):
        pub.update_one_workbook(path, forecast_start=date(2026, 11, 1), forecast_type="Oct forecast")
    assert path.read_text(encoding="utf-8") == before


def test_page_helpers():
    assert parse_forecast_start("11/01/2026") == date(2026, 11, 1)
    assert parse_forecast_start("2026-11-01") == date(2026, 11, 1)
    with pytest.raises(Exception, match="MM/DD/YYYY"):
        parse_forecast_start("Nov 2026")
    assert default_forecast_start(date(2026, 12, 10)) == date(2026, 12, 1)
    assert describe_period({"forecast_start": [], "forecast_types": []}) == (
        "Forecast Start: none found     Forecast Type: none found"
    )



# ---------- several workbooks (by category) ----------


def _no_server_id(folder, name):
    import re

    path = _twb(folder, name)
    text = re.sub(r"<repository-location[^>]*/>", "", path.read_text(encoding="utf-8"))
    path.write_text(text, encoding="utf-8")
    return path


def test_category_workbooks_lists_every_twb_in_the_folder(tmp_path):
    (tmp_path / "SAC" / "Archive").mkdir(parents=True)
    for name in ("ALIV Consumer SAC.twb", "Cable Bahamas Group_SAC.twb", "~ALIV Consumer SAC__1.twbr", "notes.txt"):
        (tmp_path / "SAC" / name).write_text("x")
    (tmp_path / "SAC" / "Archive" / "Old.twb").write_text("x")
    found = pub.category_workbooks(["SAC", "Below the Line"], root=tmp_path)
    assert [p.name for p in found["SAC"]] == ["ALIV Consumer SAC.twb", "Cable Bahamas Group_SAC.twb"]
    assert found["Below the Line"] == []
    assert pub.category_workbooks([], root=tmp_path) == {}
    assert pub.WORKBOOK_FOLDERS == (
        "OPEX", "Direct Cost", "Revenue", "SAC", "Below the Line",
        "Internal Audit", "FY27 Forecast Workbooks",
    )


def test_many_save_only_updates_each_file(tmp_path):
    FakePublisher.instances.clear()
    paths = [_twb(tmp_path, "A.twb"), _twb(tmp_path, "B.twb")]
    seen = []
    result = pub.update_many_workbooks(
        paths,
        forecast_start=date(2026, 11, 1),
        forecast_type="FY27 Forecast_102026",
        publisher_factory=FakePublisher,
        log_folder=tmp_path / "logs",
        progress=lambda i, n, name: seen.append((i, n, name)),
    )
    assert not FakePublisher.instances
    assert (result["saved"], result["published"], result["failed"]) == (2, 0, 0)
    assert seen == [(1, 2, "A.twb"), (2, 2, "B.twb")]
    for path in paths:
        assert pub.read_workbook_period(path)["forecast_types"] == ["FY27 Forecast_102026"]
    assert "saved only 2" in open(result["log_file"], encoding="utf-8").read()


def test_many_publish_signs_in_once_and_skips_files_without_server_id(tmp_path):
    FakePublisher.instances.clear()
    a, b = _twb(tmp_path, "A.twb"), _twb(tmp_path, "B.twb")
    missing = _no_server_id(tmp_path, "C.twb")
    before = missing.read_text(encoding="utf-8")
    result = pub.update_many_workbooks(
        [a, missing, b, tmp_path / "Gone.twb"],
        forecast_start=date(2026, 11, 1),
        forecast_type="FY27 Forecast_102026",
        publish=True,
        username="me",
        password="secret-pw",
        publisher_factory=FakePublisher,
        log_folder=tmp_path / "logs",
    )
    assert len(FakePublisher.instances) == 1
    publisher = FakePublisher.instances[0]
    assert publisher.closed
    assert [p[0] for p in publisher.published] == ["A.twb", "B.twb"]
    statuses = {r["workbook"]: r["status"] for r in result["results"]}
    assert statuses == {"A.twb": "PUBLISHED", "C.twb": "FAILED", "B.twb": "PUBLISHED", "Gone.twb": "FAILED"}
    assert missing.read_text(encoding="utf-8") == before
    assert "secret-pw" not in open(result["log_file"], encoding="utf-8").read()


def test_many_failed_sign_in_changes_nothing(tmp_path):
    paths = [_twb(tmp_path, "A.twb"), _twb(tmp_path, "B.twb")]
    before = [p.read_text(encoding="utf-8") for p in paths]

    def refuse(*args):
        raise RuntimeError("401 Unauthorized")

    result = pub.update_many_workbooks(
        paths,
        forecast_start=date(2026, 11, 1),
        forecast_type="FY27 Forecast_102026",
        publish=True,
        username="me",
        password="x",
        publisher_factory=refuse,
    )
    assert result["failed"] == 2
    assert all("sign-in failed" in r["note"] for r in result["results"])
    assert [p.read_text(encoding="utf-8") for p in paths] == before


def test_many_one_publish_failure_does_not_stop_the_rest(tmp_path):
    class Flaky(FakePublisher):
        def publish(self, path, content_url=None, **kwargs):
            if path.name == "A.twb":
                raise RuntimeError("boom")
            return super().publish(path, content_url, **kwargs)

    result = pub.update_many_workbooks(
        [_twb(tmp_path, "A.twb"), _twb(tmp_path, "B.twb")],
        forecast_start=date(2026, 11, 1),
        forecast_type="FY27 Forecast_102026",
        publish=True,
        username="me",
        password="x",
        publisher_factory=Flaky,
    )
    first, second = result["results"]
    assert first["status"] == "FAILED" and first["note"].startswith("Saved, but publishing failed")
    assert second["status"] == "PUBLISHED"


def test_publish_without_step3_lists_every_category_workbook():
    from automations.forecast.mapping import routes_for

    plan = pub.publishable_workbooks("Other")
    expected = {r["individual_tableau_workbook"] for r in routes_for(["Other"]) if r.get("individual_tableau_workbook")}
    assert {p.name for p in plan["publish"]} == expected and not plan["skipped"]


def test_missing_tableau_library_gives_a_clear_message(monkeypatch):
    import builtins

    real_import = builtins.__import__

    def no_tsc(name, *args, **kwargs):
        if name == "tableauserverclient":
            raise ImportError(name)
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, "__import__", no_tsc)
    from shared.friendly_errors import PlainLanguageError

    with pytest.raises(PlainLanguageError, match="tableauserverclient"):
        pub.TableauServerPublisher("http://server", "me", "x")


def test_token_sign_in_is_used_when_set_up(monkeypatch):
    import sys
    import types

    calls = {}

    class Auth:
        def __init__(self, *args, **kwargs):
            calls["auth"] = (type(self).__name__, args, kwargs)

    class PersonalAccessTokenAuth(Auth):
        pass

    class TableauAuth(Auth):
        pass

    class Server:
        def __init__(self, url, use_server_version=True):
            self.auth = types.SimpleNamespace(sign_in=lambda auth: None, sign_out=lambda: None)

    fake = types.SimpleNamespace(
        Server=Server, PersonalAccessTokenAuth=PersonalAccessTokenAuth, TableauAuth=TableauAuth
    )
    monkeypatch.setitem(sys.modules, "tableauserverclient", fake)
    monkeypatch.setattr(pub, "token_sign_in", lambda: {"token_name": "FPA"})
    monkeypatch.setenv("TABLEAU_PAT_SECRET", "s3cret")
    pub.TableauServerPublisher("http://server", None, None)
    assert calls["auth"] == ("PersonalAccessTokenAuth", ("FPA", "s3cret"), {"site_id": ""})
    # A typed user name still signs in with the password.
    pub.TableauServerPublisher("http://server", "NEWCOMOBILE\\me", "pw")
    assert calls["auth"][0] == "TableauAuth"


def _without_server_id(tmp_path, name="FY27 FORECAST WORKBOOKS.twb"):
    import re

    path = _twb(tmp_path, name)
    path.write_text(re.sub(r"<repository-location[^>]*/>", "", path.read_text(encoding="utf-8")),
                    encoding="utf-8")
    return path


def test_file_without_id_is_linked_to_the_named_server_workbook(tmp_path):
    FakePublisher.instances.clear()
    FakePublisher.server_workbooks = {("Cable Bahamas Group Dashboard", "FY27 FORECAST WORKBOOKS"): object()}
    path = _without_server_id(tmp_path)
    result = pub.update_one_workbook(
        path, forecast_start=date(2026, 12, 1), forecast_type="FY27 Forecast_112026",
        publish=True, username="me", password="pw", publisher_factory=FakePublisher,
        server_project="Cable Bahamas Group Dashboard", server_name="FY27 FORECAST WORKBOOKS",
        show_all_tabs=True,
    )
    assert result["published"] and FakePublisher.instances[0].show_tabs is True
    assert pub.server_details(path)["content_url"] == "Legal"   # ID now saved in the file
    FakePublisher.server_workbooks = {}


def test_named_workbook_missing_is_published_new_only_when_asked(tmp_path):
    FakePublisher.instances.clear()
    FakePublisher.server_workbooks = {}
    path = _without_server_id(tmp_path)
    before = path.read_text(encoding="utf-8")
    kwargs = dict(forecast_start=date(2026, 12, 1), forecast_type="FY27 Forecast_112026",
                  publish=True, username="me", password="pw", publisher_factory=FakePublisher,
                  server_project="Cable Bahamas Group Dashboard", server_name="FY27 FORECAST WORKBOOKS")
    with pytest.raises(Exception, match="no workbook called"):
        pub.update_one_workbook(path, **kwargs)
    assert path.read_text(encoding="utf-8") == before
    pub.update_one_workbook(path, create_if_missing=True, **kwargs)
    assert FakePublisher.instances[-1].created == (
        "Cable Bahamas Group Dashboard", "FY27 FORECAST WORKBOOKS", True)
    assert pub.server_details(path)["content_url"] == "FY27FORECASTWORKBOOKS"


def test_several_monthly_forecasts_are_narrowed_to_one(tmp_path):
    path = _twb(tmp_path)
    result = pub.update_one_workbook(path, forecast_start=date(2026, 12, 1),
                                     forecast_type="FY27 Forecast_112026")
    assert pub.read_workbook_period(path)["forecast_types"] == ["FY27 Forecast_112026"]
    assert "Non Forecast" in path.read_text(encoding="utf-8")


def test_a_file_pointing_into_archive_is_not_changed_or_published(tmp_path):
    import pytest

    FakePublisher.instances.clear()
    path = _twb(tmp_path)
    before = path.read_text(encoding="utf-8")
    FakePublisher.archive = True
    try:
        with pytest.raises(Exception, match="archive"):
            pub.update_one_workbook(
                path, forecast_start=date(2026, 11, 1), forecast_type="FY27 Forecast_102026",
                publish=True, username="me", password="pw", publisher_factory=FakePublisher,
            )
    finally:
        FakePublisher.archive = False
    assert path.read_text(encoding="utf-8") == before
    assert FakePublisher.instances[0].published == [] and FakePublisher.instances[0].closed


def _real_publisher(projects, workbooks=()):
    """A TableauServerPublisher with a fake server: projects are (id, name, parent_id)."""
    from types import SimpleNamespace

    publisher = pub.TableauServerPublisher.__new__(pub.TableauServerPublisher)
    published = []

    class Pager(list):
        def __init__(self, endpoint, options=None):
            super().__init__(endpoint.items)

    class Workbooks:
        items = list(workbooks)

        def publish(self, item, path, mode):
            published.append((item.project_id, item.name))
            return SimpleNamespace(name=item.name, content_url="x", updated_at="", webpage_url="")

    tsc = SimpleNamespace(
        Pager=Pager,
        WorkbookItem=lambda project_id, name, show_tabs: SimpleNamespace(project_id=project_id, name=name),
        Server=SimpleNamespace(PublishMode=SimpleNamespace(Overwrite="o", CreateNew="n")),
        RequestOptions=lambda pagesize=None: SimpleNamespace(filter=SimpleNamespace(add=lambda f: None)),
        Filter=lambda *a: None,
    )
    tsc.RequestOptions.Field = SimpleNamespace(Name="name")
    tsc.RequestOptions.Operator = SimpleNamespace(Equals="eq")
    publisher._tsc = tsc
    publisher.server = SimpleNamespace(
        projects=SimpleNamespace(items=[SimpleNamespace(id=i, name=n, parent_id=p) for i, n, p in projects]),
        workbooks=Workbooks(),
    )
    return publisher, published


def test_server_never_publishes_into_an_archive_project(tmp_path, monkeypatch):
    import pytest
    from types import SimpleNamespace

    monkeypatch.setattr(pub, "_published_state_path", lambda: tmp_path / "state.json")
    projects = [("fs", "Financial Services", None), ("arc", "Archive", "fs"),
                ("old", "OPEX", "arc"), ("live", "OPEX", None)]
    publisher, published = _real_publisher(projects)
    assert publisher.project_path("old") == "Financial Services / Archive / OPEX"
    assert publisher.project_id("OPEX") == "live"          # the archived OPEX is never chosen

    path = _twb(tmp_path)
    archived = SimpleNamespace(project_id="old", name="Consumer Marketing", project_name="OPEX", show_tabs=True)
    with pytest.raises(Exception, match="never publishes into an Archive"):
        publisher.publish(path, existing=archived)
    with pytest.raises(Exception, match="no live project"):
        publisher.publish_new(path, "Archive", "X")
    live = SimpleNamespace(project_id="live", name="Consumer Marketing", project_name="OPEX", show_tabs=True)
    publisher.publish(path, existing=live)
    assert published == [("live", "Consumer Marketing")]


def test_name_lookup_ignores_workbooks_in_archive(tmp_path):
    from types import SimpleNamespace

    projects = [("arc", "Archive", None), ("old", "OPEX", "arc"), ("live", "OPEX", None)]
    in_archive = SimpleNamespace(name="Legal", project_id="old", project_name="OPEX")
    live = SimpleNamespace(name="Legal", project_id="live", project_name="OPEX")
    publisher, _ = _real_publisher(projects, [in_archive])
    assert publisher.find_by_name("OPEX", "Legal") is None
    publisher, _ = _real_publisher(projects, [in_archive, live])
    assert publisher.find_by_name("OPEX", "Legal") is live
