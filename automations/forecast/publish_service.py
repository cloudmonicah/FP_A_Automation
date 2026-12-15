"""Step 4: publish the individual Tableau workbooks that passed Step 3.

For each workbook:
1. Set the period in the saved .twb (no Tableau Desktop): every Forecast Start
   parameter gets the forecast start date, and every Forecast Type filter
   (worksheets, data-source filters and "All Using This Data Source" filters)
   gets the forecast type in place of its monthly "FYxx Forecast_MMYYYY" value.
   The file is written to a temporary file, checked, then put in place.
2. Publish the saved file to Tableau Server through the REST API, overwriting
   the workbook already there: it is found by the server ID the .twb records
   (<repository-location id="Legal" path="/workbooks"/>) and keeps its project,
   name and tab setting.

Only workbooks whose every checked Step 3 sheet passed are published.
"""
from __future__ import annotations

import os
import re
import xml.etree.ElementTree as ET
from datetime import date, datetime
from pathlib import Path

TABLEAU_USER_NAMESPACE = "http://www.tableausoftware.com/xml/user"
MONTHLY_FORECAST = re.compile(r"FY\d{2} Forecast_\d{6}", re.I)

# Keep Tableau's own "user:" prefix when the file is written back.
ET.register_namespace("user", TABLEAU_USER_NAMESPACE)


def _key(value) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value or "").lower())


# ============================================================
# WHICH WORKBOOKS
# ============================================================


def publishable_workbooks(category: str, step3_result: dict | None = None) -> dict:
    """Split a category's workbooks by their Step 3 results.

    With no Step 3 result (Publish is run by hand), every workbook of the
    category is published.

    Returns {"publish": [Path], "skipped": [(workbook name, reason)]}. A
    workbook is published only if at least one of its sheets passed and none
    failed or needed action. Sheets not checked automatically (NOT VALIDATED)
    do not block a workbook that has other passing sheets.
    """
    from automations.forecast.mapping import routes_for

    folders = {}
    for route in routes_for([category]):
        name = route.get("individual_tableau_workbook")
        folder = route.get("individual_tableau_folder")
        if name and folder:
            folders.setdefault(_key(name), Path(folder) / name)
    if step3_result is None:
        return {"publish": list(folders.values()), "skipped": []}
    by_workbook: dict[str, list[str]] = {}
    for item in step3_result.get("results", []):
        if item.get("category", category) != category:
            continue
        name = item.get("individual_tableau_workbook")
        if not name:
            continue
        by_workbook.setdefault(_key(name), []).append(str(item.get("status") or ""))
    publish, skipped = [], []
    for key, path in folders.items():
        statuses = by_workbook.get(key, [])
        blocking = [s for s in statuses if s in ("FAIL", "ACTION REQUIRED", "PENDING")]
        if blocking:
            skipped.append((path.name, f"Step 3: {len(blocking)} sheet(s) did not pass"))
        elif "PASS" not in statuses:
            skipped.append((path.name, "Step 3 did not check this workbook"))
        else:
            publish.append(path)
    return {"publish": publish, "skipped": skipped}


# ============================================================
# SET THE PERIOD IN THE .TWB
# ============================================================


def _set_opening_parameters(root, parameters, start_value: str) -> int:
    """Some workbooks (Consumer Revenue) reset Forecast Start from another
    parameter every time they open, which the server does on every view:
    that one must hold the same month or the server shows the old one."""
    sources = {
        c.get("default-value-field").split("].[")[-1].strip("[]")
        for c in parameters
        if c.get("default-value-field")
    }
    changed = 0
    for column in root.iter("column"):
        if "param-domain-type" in column.attrib and str(column.get("name") or "").strip("[]") in sources:
            column.set("value", start_value)
            calculation = column.find("calculation")
            if calculation is not None:
                calculation.set("formula", start_value)
            members = column.find("members")
            if members is not None and not any(m.get("value") == start_value for m in members):
                ET.SubElement(members, "member", value=start_value)
            changed += 1
    return changed


def set_opening_value(path, forecast_start: date) -> bool:
    """Save ``forecast_start`` in the parameter Forecast Start resets from on
    opening, if the workbook has one. Returns True when the file changed."""
    path = Path(path)
    tree = ET.parse(path)
    root = tree.getroot()
    start_value = f"#{forecast_start:%Y-%m-%d}#"
    parameters = [
        column
        for column in root.iter("column")
        if "param-domain-type" in column.attrib
        and any(_key(column.get(f)) == "forecaststart" for f in ("caption", "name"))
    ]
    if not any(c.get("default-value-field") for c in parameters):
        return False
    _set_opening_parameters(root, parameters, start_value)
    temporary = path.with_name(f"{path.stem}.publishing.tmp")
    tree.write(temporary, encoding="utf-8", xml_declaration=True)
    os.replace(temporary, path)
    return True


def set_workbook_period(path, forecast_start: date, forecast_type: str) -> dict:
    """Set Forecast Start and Forecast Type everywhere in the saved workbook."""
    path = Path(path)
    tree = ET.parse(path)
    root = tree.getroot()
    start_value = f"#{forecast_start:%Y-%m-%d}#"
    parameters = [
        column
        for column in root.iter("column")
        if "param-domain-type" in column.attrib
        and any(_key(column.get(f)) == "forecaststart" for f in ("caption", "name"))
    ]
    if not parameters:
        raise ValueError(f"{path.name}: no Forecast Start parameter found.")
    for column in parameters:
        column.set("value", start_value)
        calculation = column.find("calculation")
        if calculation is not None:
            calculation.set("formula", start_value)
        members = column.find("members")
        if members is not None and not any(m.get("value") == start_value for m in members):
            ET.SubElement(members, "member", value=start_value)
    _set_opening_parameters(root, parameters, start_value)
    type_filters = 0
    narrowed = 0
    for item in root.iter("filter"):
        if not item.get("column", "").endswith("[none:Forecast Type:nk]"):
            continue
        monthly = [
            member
            for member in item.iter("groupfilter")
            if member.get("function") == "member"
            and MONTHLY_FORECAST.fullmatch(member.get("member", "").strip('"'))
        ]
        if len(monthly) > 1:
            # Several monthly forecasts ticked (e.g. 082026..112026): keep only the
            # chosen one. "Non Forecast" and other non-monthly values stay ticked.
            parents = {child: parent for parent in item.iter() for child in parent}
            for extra in monthly[1:]:
                parents[extra].remove(extra)
            narrowed += 1
        if monthly:
            monthly[0].set("member", f'"{forecast_type}"')
            type_filters += 1
    temporary = path.with_name(f"{path.stem}.publishing.tmp")
    tree.write(temporary, encoding="utf-8", xml_declaration=True)
    check = ET.parse(temporary).getroot()
    if not any(
        c.get("value") == start_value
        for c in check.iter("column")
        if "param-domain-type" in c.attrib
    ):
        temporary.unlink(missing_ok=True)
        raise RuntimeError(f"{path.name}: Forecast Start could not be verified after saving.")
    os.replace(temporary, path)
    return {
        "forecast_start": start_value,
        "forecast_type": forecast_type,
        "parameters": len(parameters),
        "forecast_type_filters": type_filters,
        "forecast_type_filters_narrowed": narrowed,
    }


DEFAULT_SERVER = "http://10.160.39.21"


def server_address(path) -> str:
    """The Tableau Server the workbook's published data source is on."""
    root = ET.parse(path).getroot()
    connection = next(
        (c for c in root.iter("connection") if c.get("class") == "sqlproxy" and c.get("server")),
        None,
    )
    if connection is None:
        return DEFAULT_SERVER
    scheme = "https" if connection.get("channel") == "https" else "http"
    port = connection.get("port")
    default = "443" if scheme == "https" else "80"
    return f"{scheme}://{connection.get('server')}" + (f":{port}" if port and port != default else "")


def link_to_server_workbook(path, content_url: str, site: str = "") -> None:
    """Record the server workbook's ID in the .twb, as Tableau Desktop does after
    publishing, so the next publish replaces it without asking."""
    path = Path(path)
    tree = ET.parse(path)
    root = tree.getroot()
    location = root.find("./repository-location")
    if location is None:
        location = ET.Element("repository-location")
        manifest = root.find("./document-format-change-manifest")
        root.insert(list(root).index(manifest) + 1 if manifest is not None else 0, location)
    location.set("id", content_url)
    location.set("path", f"/t/{site}/workbooks" if site else "/workbooks")
    location.set("revision", location.get("revision") or "1.0")
    if site:
        location.set("site", site)
    temporary = path.with_name(f"{path.stem}.linking.tmp")
    tree.write(temporary, encoding="utf-8", xml_declaration=True)
    os.replace(temporary, path)


def server_details(path) -> dict:
    """Server address, site and workbook ID recorded in a published .twb."""
    from shared.friendly_errors import PlainLanguageError

    root = ET.parse(path).getroot()
    location = root.find("./repository-location")
    if location is None or not location.get("id"):
        raise PlainLanguageError(
            f"{Path(path).name} has no Tableau Server ID in the file (it was not "
            "published from this copy), so the server workbook to replace is not known."
        )
    connection = next(
        (c for c in root.iter("connection") if c.get("class") == "sqlproxy" and c.get("server")),
        None,
    )
    server = None
    if connection is not None:
        scheme = "https" if connection.get("channel") == "https" else "http"
        port = connection.get("port")
        default = "443" if scheme == "https" else "80"
        server = f"{scheme}://{connection.get('server')}" + (
            f":{port}" if port and port != default else ""
        )
    return {"content_url": location.get("id"), "site": location.get("site") or "", "server": server}


def read_workbook_period(path) -> dict:
    """The Forecast Start and monthly Forecast Type(s) a saved .twb holds now."""
    path = Path(path)
    root = ET.parse(path).getroot()
    starts = set()
    for column in root.iter("column"):
        if "param-domain-type" not in column.attrib:
            continue
        if not any(_key(column.get(f)) == "forecaststart" for f in ("caption", "name")):
            continue
        match = re.search(r"(\d{4}-\d{2}-\d{2})", column.get("value") or "")
        if match:
            starts.add(datetime.strptime(match[1], "%Y-%m-%d").date())
    types = set()
    for item in root.iter("filter"):
        if not item.get("column", "").endswith("[none:Forecast Type:nk]"):
            continue
        for member in item.iter("groupfilter"):
            value = member.get("member", "").strip('"')
            if member.get("function") == "member" and MONTHLY_FORECAST.fullmatch(value):
                types.add(value)
    return {
        "forecast_start": sorted(starts),
        "forecast_types": sorted(types),
    }


def update_one_workbook(
    path,
    *,
    forecast_start: date,
    forecast_type: str,
    publish: bool = False,
    username: str | None = None,
    password: str | None = None,
    log_folder=None,
    publisher_factory=None,
    server_project: str | None = None,
    server_name: str | None = None,
    create_if_missing: bool = False,
    show_all_tabs: bool = False,
) -> dict:
    """Set Forecast Start / Forecast Type in one .twb, save it, and publish it if asked.

    The server workbook to replace is the one whose ID is saved in the file,
    or - when ``server_project`` and ``server_name`` are given - the workbook
    with that name in that project (published as new there if
    ``create_if_missing``). After publishing, the file records the server
    workbook's ID, so later publishes find it on their own.
    ``show_all_tabs`` publishes with "Show sheets as tabs" on.

    When publishing, Tableau Server sign-in happens first: if it fails, the
    file is not changed."""
    path = Path(path)
    if not path.is_file() or path.suffix.lower() != ".twb":
        raise ValueError(f"{path.name or path} is not a Tableau .twb file.")
    forecast_type = str(forecast_type or "").strip()
    if not MONTHLY_FORECAST.fullmatch(forecast_type):
        raise ValueError(
            f'Forecast Type "{forecast_type}" should look like FY27 Forecast_102026.'
        )
    from shared.friendly_errors import PlainLanguageError

    publisher = None
    details = None
    existing = None
    target = bool(server_project and server_name)
    if publish:
        factory = publisher_factory or TableauServerPublisher
        if target:
            details = {"server": server_address(path), "site": "", "content_url": None}
            publisher = factory(details["server"], username, password, details["site"])
            try:
                existing = publisher.find_by_name(server_project, server_name)
            except Exception:
                publisher.close()
                raise
            if existing is None and not create_if_missing:
                publisher.close()
                raise PlainLanguageError(
                    f'There is no workbook called "{server_name}" in project "{server_project}". '
                    'Check the name, or tick "publish as new if it isn\'t there". The file was not changed.'
                )
        else:
            details = server_details(path)
            publisher = factory(details["server"], username, password, details["site"])
            try:
                # Before the file is changed: is it pointing at a live workbook?
                existing = publisher.find(details["content_url"])
                publisher.refuse_archive(existing.project_id, existing.name, path)
            except Exception:
                publisher.close()
                raise
    try:
        before = read_workbook_period(path)
        period = set_workbook_period(path, forecast_start, forecast_type)
        result = {
            "workbook": path.name,
            "path": str(path),
            "before": before,
            "saved": True,
            "published": False,
            **period,
        }
        notes = []
        if not period["forecast_type_filters"]:
            notes.append(
                "No monthly Forecast Type filter was found, so only Forecast Start was changed."
            )
        if period.get("forecast_type_filters_narrowed"):
            notes.append(
                f"{period['forecast_type_filters_narrowed']} Forecast Type filter(s) had several "
                f"monthly forecasts ticked; now only {forecast_type} (plus Non Forecast) is."
            )
        if publisher is not None:
            show_tabs = True if show_all_tabs else None
            if target and existing is None:
                published = publisher.publish_new(path, server_project, server_name, show_tabs=True)
                notes.append("It was not on the server, so it was published as a new workbook.")
            elif target:
                published = publisher.publish(path, existing=existing, show_tabs=show_tabs)
            else:
                published = publisher.publish(path, existing=existing, show_tabs=show_tabs)
            if target and published.get("content_url"):
                link_to_server_workbook(path, published["content_url"], details["site"])
                notes.append("The file now records this server workbook, so next time it is found on its own.")
            if show_all_tabs:
                notes.append('Published with "Show sheets as tabs" on.')
            result.update(
                published=True,
                project=published.get("project"),
                server_name=published.get("name"),
                url=published.get("webpage_url", ""),
            )
            notes.append(f"Published to {published.get('project')} as {published.get('name')}.")
        result["notes"] = notes
    finally:
        if publisher is not None:
            publisher.close()
    if log_folder:
        log_folder = Path(log_folder)
        log_folder.mkdir(parents=True, exist_ok=True)
        log_file = log_folder / f"Workbook Update {path.stem} {datetime.now():%Y%m%d_%H%M%S}.log"
        log_file.write_text(
            "\n".join(
                [
                    f"Workbook: {path}",
                    f"Before: Forecast Start {', '.join(f'{d:%m/%d/%Y}' for d in before['forecast_start']) or 'none'}"
                    f" | Forecast Type {', '.join(before['forecast_types']) or 'none'}",
                    f"After:  Forecast Start {forecast_start:%m/%d/%Y} | Forecast Type {forecast_type}",
                    f"Parameters set: {period['parameters']}  Forecast Type filters set: {period['forecast_type_filters']}",
                    f"Published: {'yes' if result['published'] else 'no'}",
                ]
                + result["notes"]
            ),
            encoding="utf-8",
        )
        result["log_file"] = str(log_file)
    return result


# Update Workbook Filters page: one category per workbook folder under workbooks_root.
WORKBOOK_FOLDERS = (
    "OPEX",
    "Direct Cost",
    "Revenue",
    "SAC",
    "Below the Line",
    "Internal Audit",
    "FY27 Forecast Workbooks",
)


def category_workbooks(categories, root=None) -> dict:
    """{category: [Path]} of every .twb directly in that category's folder.

    Subfolders (Archive, Dashboards, ...) and Tableau's ~ recovery files are left out."""
    from shared import settings

    root = Path(root) if root else Path(settings.get_path("workbooks_root") or r"E:\Workbooks")
    found: dict = {}
    for category in categories:
        folder = root / category
        paths = [p for p in folder.glob("*.twb") if p.is_file() and not p.name.startswith("~")] if folder.is_dir() else []
        found[category] = sorted(paths, key=lambda p: p.name.lower())
    return found


def update_many_workbooks(
    paths,
    *,
    forecast_start: date,
    forecast_type: str,
    publish: bool = False,
    username: str | None = None,
    password: str | None = None,
    log_folder=None,
    publisher_factory=None,
    progress=None,
) -> dict:
    """Set Forecast Start / Forecast Type in each workbook, save it, and publish it if asked.

    One by one; a problem with one workbook does not stop the others. When
    publishing, sign-in happens once per server before any file is changed;
    a workbook with no server ID in its file is left unchanged."""
    from shared.friendly_errors import explain

    paths = [Path(p) for p in paths]
    forecast_type = str(forecast_type or "").strip()
    if not MONTHLY_FORECAST.fullmatch(forecast_type):
        raise ValueError(f'Forecast Type "{forecast_type}" should look like FY27 Forecast_102026.')
    results = []
    publishers: dict = {}
    plan = []
    for path in paths:
        record = {"workbook": path.name, "path": str(path), "status": "FAILED", "note": ""}
        results.append(record)
        if not path.is_file():
            record["note"] = f"{path} was not found."
            continue
        details = None
        if publish:
            try:
                details = server_details(path)
            except Exception as exc:
                record["note"] = explain(exc) + " Not changed."
                continue
        plan.append((path, record, details))
    if publish:
        factory = publisher_factory or TableauServerPublisher
        for path, record, details in plan:
            key = (details["server"], details["site"])
            if key in publishers:
                continue
            try:
                publishers[key] = factory(details["server"], username, password, details["site"])
            except Exception as exc:
                publishers[key] = exc
    try:
        for index, (path, record, details) in enumerate(plan, 1):
            if progress:
                progress(index, len(plan), path.name)
            publisher = None
            if publish:
                publisher = publishers[(details["server"], details["site"])]
                if isinstance(publisher, Exception):
                    record["note"] = f"Tableau Server sign-in failed: {explain(publisher)} Not changed."
                    continue
            try:
                record["before"] = read_workbook_period(path)
                period = set_workbook_period(path, forecast_start, forecast_type)
                record.update(status="SAVED", note="Saved.")
                if not period["forecast_type_filters"]:
                    record["note"] = "Saved; no monthly Forecast Type filter, so only Forecast Start changed."
                if publisher is not None:
                    published = publisher.publish(path, details["content_url"])
                    record.update(
                        status="PUBLISHED",
                        note=f"Saved and published to {published.get('project')} as {published.get('name')}.",
                        url=published.get("webpage_url", ""),
                    )
            except Exception as exc:
                saved = record["status"] == "SAVED"
                record["status"] = "FAILED"
                record["note"] = ("Saved, but publishing failed: " if saved else "") + explain(exc)
    finally:
        for publisher in publishers.values():
            if not isinstance(publisher, Exception):
                publisher.close()
    counts = {s: sum(r["status"] == s for r in results) for s in ("PUBLISHED", "SAVED", "FAILED")}
    log_file = None
    if log_folder:
        log_folder = Path(log_folder)
        log_folder.mkdir(parents=True, exist_ok=True)
        log_file = log_folder / f"Workbook Update {len(results)} workbooks {datetime.now():%Y%m%d_%H%M%S}.log"
        log_file.write_text(
            "\n".join(
                [
                    f"Forecast Start: {forecast_start:%m/%d/%Y}  Forecast Type: {forecast_type}",
                    f"Publish: {'yes' if publish else 'no'}",
                    f"Published {counts['PUBLISHED']}, saved only {counts['SAVED']}, failed {counts['FAILED']}",
                    "",
                ]
                + [f"{r['status']:<10} {r['workbook']}  {r['note']}" for r in results]
            ),
            encoding="utf-8",
        )
    return {"results": results, **{k.lower(): v for k, v in counts.items()},
            "log_file": str(log_file) if log_file else None}


# ============================================================
# PUBLISH
# ============================================================


TOKEN_NAME_VARIABLE = "TABLEAU_PAT_NAME"
TOKEN_SECRET_VARIABLE = "TABLEAU_PAT_SECRET"


def token_sign_in() -> dict | None:
    """This person's own personal access token, if they set one up on their PC.

    Each person signs in as themselves: a token is personal, so it is kept in
    that person's Windows environment variables (TABLEAU_PAT_NAME and
    TABLEAU_PAT_SECRET), never in settings.json, the .exe folder or the log.
    Without one, the app asks for their Tableau Server user name and password."""
    import os

    from shared import settings

    name = (os.environ.get(TOKEN_NAME_VARIABLE) or str(settings.load().get("tableau_pat_name") or "")).strip()
    secret = os.environ.get(TOKEN_SECRET_VARIABLE, "")
    return {"token_name": name} if name and secret else None


PUBLISHED_STATE_FILE = "server_published.json"


def _published_state_path() -> Path:
    from shared import settings

    return settings.user_dir() / PUBLISHED_STATE_FILE


def file_fingerprint(path) -> str:
    import hashlib

    return hashlib.sha1(Path(path).read_bytes()).hexdigest()


def remember_published(path, result: dict) -> None:
    """Note which file content the app last published to which server workbook,
    so reading tabs from the server can skip publishing an unchanged file."""
    import json

    if not result.get("content_url"):
        return
    state_path = _published_state_path()
    try:
        state = json.loads(state_path.read_text(encoding="utf-8")) if state_path.is_file() else {}
    except (OSError, ValueError):
        state = {}
    state[result["content_url"]] = {
        "fingerprint": file_fingerprint(path),
        "updated_at": result.get("updated_at", ""),
        "file": str(path),
    }
    try:
        state_path.parent.mkdir(parents=True, exist_ok=True)
        state_path.write_text(json.dumps(state, indent=1), encoding="utf-8")
    except OSError as exc:
        print(f"[PUBLISH STATE NOT SAVED] {exc}", flush=True)


def last_published(content_url: str) -> dict | None:
    import json

    try:
        return json.loads(_published_state_path().read_text(encoding="utf-8")).get(content_url)
    except (OSError, ValueError):
        return None


def is_archive_path(project_path: str) -> bool:
    """True for an Archive project or any project inside one."""
    return any("archive" in part.strip().lower() for part in str(project_path or "").split(" / "))


class TableauServerPublisher:
    """Signs in once and overwrites workbooks in their current project.

    With no user name it signs in with the personal access token (see
    ``token_sign_in``), the way the API version of the app did."""

    def __init__(self, server_url: str, username: str | None, password: str | None, site: str = ""):
        import os

        try:
            import tableauserverclient as TSC
        except ImportError as exc:
            from shared.friendly_errors import PlainLanguageError

            raise PlainLanguageError(
                "Publishing needs the Tableau Server add-on (tableauserverclient), which is not "
                "installed in this copy of the app. Run: pip install -r requirements.txt"
            ) from exc

        self._tsc = TSC
        self.server = TSC.Server(server_url, use_server_version=True)
        token = None if username else token_sign_in()
        if token:
            auth = TSC.PersonalAccessTokenAuth(
                token["token_name"], os.environ[TOKEN_SECRET_VARIABLE], site_id=site
            )
            who = f'token "{token["token_name"]}"'
        else:
            auth = TSC.TableauAuth(username or "", password or "", site_id=site)
            who = f'"{username}"'
        try:
            self.server.auth.sign_in(auth)
        except Exception as exc:
            if "401" not in str(exc) and "Sign" not in type(exc).__name__:
                raise
            from shared.friendly_errors import PlainLanguageError

            if token:
                raise PlainLanguageError(
                    f"Tableau Server did not accept the sign-in with {who}. Check the token has not "
                    "expired or been revoked (My Account Settings on Tableau Server) and that the "
                    f"{TOKEN_SECRET_VARIABLE} environment variable holds its secret. To sign in with "
                    f"your user name and password instead, remove the {TOKEN_NAME_VARIABLE} and "
                    f"{TOKEN_SECRET_VARIABLE} environment variables."
                ) from exc
            raise PlainLanguageError(
                f"Tableau Server did not accept the sign-in for {who}. It uses Windows "
                "(Active Directory) accounts: type the user name with its domain, for example "
                "NEWCOMOBILE\\moncloud, and your Windows password. If that still fails, check "
                "you can sign in to http://10.160.39.21 in a browser with the same details."
            ) from exc

    def close(self):
        try:
            self.server.auth.sign_out()
        except Exception:
            pass

    def find(self, content_url: str):
        TSC = self._tsc
        options = TSC.RequestOptions()
        options.filter.add(
            TSC.Filter(TSC.RequestOptions.Field.ContentUrl, TSC.RequestOptions.Operator.Equals, content_url)
        )
        found, _ = self.server.workbooks.get(options)
        if len(found) != 1:
            from shared.friendly_errors import PlainLanguageError

            if not found:
                raise PlainLanguageError(
                    f'The server workbook this file points to (ID "{content_url}") is not on '
                    "Tableau Server: it was renamed, moved or deleted, or you can't see its "
                    "project. Publish this workbook once from Tableau Desktop to the right "
                    "project and name, then save the file; the app publishes it from then on."
                )
            raise PlainLanguageError(
                f'{len(found)} workbooks on Tableau Server have the ID "{content_url}", so the '
                "app can't tell which to replace. Publish it once from Tableau Desktop."
            )
        return found[0]

    def _projects(self) -> dict:
        if getattr(self, "_project_cache", None) is None:
            self._project_cache = {p.id: p for p in self._tsc.Pager(self.server.projects)}
        return self._project_cache

    def project_path(self, project_id) -> str:
        """The project with its parents, e.g. "Financial Services / Archive"."""
        projects = self._projects()
        names, seen = [], set()
        while project_id and project_id in projects and project_id not in seen:
            seen.add(project_id)
            names.append(projects[project_id].name)
            project_id = getattr(projects[project_id], "parent_id", None)
        return " / ".join(reversed(names))

    def in_archive(self, project_id) -> bool:
        return is_archive_path(self.project_path(project_id))

    def refuse_archive(self, project_id, workbook_name: str, path=None) -> None:
        """Never publish into an Archive project (or a project inside one)."""
        if not self.in_archive(project_id):
            return
        from shared.friendly_errors import PlainLanguageError

        file = f"{Path(path).name} points to" if path else "The target is"
        raise PlainLanguageError(
            f'{file} "{workbook_name}" in the archive project "{self.project_path(project_id)}" '
            "on Tableau Server, so it was not published: the app never publishes into an "
            "Archive project. On Update Workbook Filters > One workbook, fill in Replace on "
            "server with the live project and workbook name to point this file at the right "
            "server workbook."
        )

    def project_id(self, project_name: str):
        """The ID of the live project with this name (case and spaces ignored), or None.

        A project inside an Archive project is never chosen."""
        wanted = _key(project_name)
        for project in self._projects().values():
            if _key(project.name) == wanted and not self.in_archive(project.id):
                return project.id
        return None

    def find_by_name(self, project_name: str, name: str):
        """The workbook called ``name`` in ``project_name``, or None.

        Raises when the project is not found, listing the closest names."""
        from shared.friendly_errors import PlainLanguageError

        TSC = self._tsc
        if self.project_id(project_name) is None:
            raise PlainLanguageError(
                f'There is no project called "{project_name}" on Tableau Server that you can see. '
                "Type it as it appears on the server, e.g. Cable Bahamas Group Dashboard."
            )
        options = TSC.RequestOptions(pagesize=1000)
        options.filter.add(
            TSC.Filter(TSC.RequestOptions.Field.Name, TSC.RequestOptions.Operator.Equals, name)
        )
        live = self.project_id(project_name)
        found = [w for w in TSC.Pager(self.server.workbooks, options) if w.project_id == live]
        if len(found) > 1:
            raise PlainLanguageError(
                f'{len(found)} workbooks called "{name}" are in project "{project_name}".'
            )
        return found[0] if found else None

    def where_is(self, content_url: str) -> str:
        """Plain words for where a server workbook ID is, for messages."""
        try:
            found = self.find(content_url)
            return f'"{found.name}" in project "{found.project_name}"'
        except Exception:
            return "not on the server"

    def publish(self, path, content_url: str | None = None, *, existing=None,
                show_tabs: bool | None = None) -> dict:
        TSC = self._tsc
        existing = existing or self.find(content_url)
        self.refuse_archive(existing.project_id, existing.name, path)
        item = TSC.WorkbookItem(
            project_id=existing.project_id,
            name=existing.name,
            show_tabs=existing.show_tabs if show_tabs is None else show_tabs,
        )
        published = self.server.workbooks.publish(item, str(path), TSC.Server.PublishMode.Overwrite)
        result = self._result(published, existing.project_name)
        remember_published(path, result)
        return result

    def publish_new(self, path, project_name: str, name: str, *, show_tabs: bool = True) -> dict:
        TSC = self._tsc
        project_id = self.project_id(project_name)
        if project_id is None:
            from shared.friendly_errors import PlainLanguageError

            raise PlainLanguageError(
                f'There is no live project called "{project_name}" on Tableau Server that you can '
                "see (projects inside Archive are never used)."
            )
        self.refuse_archive(project_id, name, path)
        item = TSC.WorkbookItem(project_id=project_id, name=name, show_tabs=show_tabs)
        published = self.server.workbooks.publish(item, str(path), TSC.Server.PublishMode.CreateNew)
        result = self._result(published, project_name)
        remember_published(path, result)
        return result

    @staticmethod
    def _result(published, project_name) -> dict:
        return {
            "project": project_name,
            "name": published.name,
            "content_url": getattr(published, "content_url", "") or "",
            "updated_at": str(getattr(published, "updated_at", "") or ""),
            "webpage_url": getattr(published, "webpage_url", "") or "",
        }


def publish_category(
    *,
    category: str,
    step3_result: dict | None = None,
    forecast_start: date,
    forecast_type: str,
    username: str,
    password: str,
    log_folder=None,
    publisher_factory=None,
) -> dict:
    """Set the period in, save and publish the workbooks of ``category``.

    Every workbook when ``step3_result`` is None; otherwise those that passed Step 3."""
    plan = publishable_workbooks(category, step3_result)
    results = [
        {"workbook": name, "status": "SKIPPED", "note": reason} for name, reason in plan["skipped"]
    ]
    from shared.friendly_errors import explain

    publisher = None
    if plan["publish"]:
        # Sign in once, before any workbook file is changed.
        try:
            details = server_details(plan["publish"][0])
            factory = publisher_factory or TableauServerPublisher
            publisher = factory(details["server"], username, password, details["site"])
        except Exception as exc:
            note = f"Tableau Server sign-in failed: {explain(exc)}"
            results += [{"workbook": p.name, "status": "FAILED", "note": note} for p in plan["publish"]]
            plan["publish"] = []
    try:
        for path in plan["publish"]:
            record = {"workbook": path.name, "status": "FAILED", "note": ""}
            results.append(record)
            try:
                if not path.is_file():
                    raise FileNotFoundError(f"{path} was not found.")
                details = server_details(path)
                period = set_workbook_period(path, forecast_start, forecast_type)
                print(f"Step 4 {category}: saved {path.name} | {period}", flush=True)
                published = publisher.publish(path, details["content_url"])
                record.update(
                    status="PUBLISHED",
                    project=published.get("project"),
                    note=f"Published to {published.get('project')} as {published.get('name')}",
                    url=published.get("webpage_url", ""),
                )
                print(f"Step 4 {category}: published {path.name} -> {published}", flush=True)
            except Exception as exc:
                record["note"] = explain(exc)
                print(f"Step 4 {category}: {path.name} failed: {exc}", flush=True)
    finally:
        if publisher is not None:
            publisher.close()
    published = sum(r["status"] == "PUBLISHED" for r in results)
    failed = sum(r["status"] == "FAILED" for r in results)
    log_file = None
    if log_folder:
        log_folder = Path(log_folder)
        log_folder.mkdir(parents=True, exist_ok=True)
        log_file = log_folder / f"Step 4 Publish {category} {datetime.now():%Y%m%d_%H%M%S}.log"
        log_file.write_text(
            "\n".join(
                [
                    f"Step 4 publish: {category}",
                    f"Forecast Start: {forecast_start:%m/%d/%Y}  Forecast Type: {forecast_type}",
                    f"Published {published}, failed {failed}, skipped {len(results) - published - failed}",
                    "",
                ]
                + [f"{r['status']:<10} {r['workbook']}  {r.get('note', '')}" for r in results]
            ),
            encoding="utf-8",
        )
    return {
        "category": category,
        "published": published,
        "failed": failed,
        "skipped": len(results) - published - failed,
        "results": results,
        "log_file": str(log_file) if log_file else None,
    }
