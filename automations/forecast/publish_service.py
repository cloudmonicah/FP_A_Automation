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
    type_filters = 0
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
            raise ValueError(f"{path.name}: a Forecast Type filter selects more than one monthly forecast.")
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
    }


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
) -> dict:
    """Set Forecast Start / Forecast Type in one .twb, save it, and publish it if asked.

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
    publisher = None
    details = None
    if publish:
        details = server_details(path)
        factory = publisher_factory or TableauServerPublisher
        publisher = factory(details["server"], username, password, details["site"])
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
        if publisher is not None:
            published = publisher.publish(path, details["content_url"])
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
WORKBOOK_FOLDERS = ("OPEX", "Direct Cost", "Revenue", "SAC", "Below the Line")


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
            raise ValueError(
                f'Expected one workbook on Tableau Server with ID "{content_url}"; found {len(found)}.'
            )
        return found[0]

    def publish(self, path, content_url: str) -> dict:
        TSC = self._tsc
        existing = self.find(content_url)
        item = TSC.WorkbookItem(project_id=existing.project_id, name=existing.name, show_tabs=existing.show_tabs)
        published = self.server.workbooks.publish(item, str(path), TSC.Server.PublishMode.Overwrite)
        return {
            "project": existing.project_name,
            "name": published.name,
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
