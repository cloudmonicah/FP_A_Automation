"""Step 4: copy the validated forecast Excel workbooks to the shared OneDrive folders.

The shared folder is Stacy Brown-Johnson's OneDrive folder
Forecast > FY26 Forecast > Working Forecasts > FY27 Forecast Workbooks, with one
subfolder per department (Finance, Legal, ...). Each person adds it to their own
OneDrive once ("Add shortcut to My files") so it syncs to this PC; the app then
copies files into it like any other folder. ``forecast_workbooks_folder`` in
settings.json overrides the search.
"""

from __future__ import annotations

import re
import shutil
from datetime import datetime
from pathlib import Path

from shared import settings
from shared.friendly_errors import PlainLanguageError
from shared.output_root import onedrive_roots

SHARED_LINK_LOCATION = (
    "Stacy Brown-Johnson's OneDrive > Forecast > FY26 Forecast > Working Forecasts"
)

# Excel workbook (without "_<Mon> Forecast.xlsx") -> department folder.
EXCEL_FOLDERS = {
    "FY27 OPEX ALIV Business": "ALIV Business",
    "FY27 OPEX Media (ALIV BUSINESS)": "ALIV Business",
    "FY27 ALIV DIRECT COSTS PUSH TO TALK": "ALIV Business",
    "FY27 CBL DIRECT COSTS INTERNET BANDWIDTH (ALIV BUSINESS)": "ALIV Business",
    "FY27 CBL DIRECT COSTS PBX SERVICE FEES": "ALIV Business",
    "FY27 CORPORATE REVENUE": "ALIV Business",
    "FY27 MEDIA REVENUE": "ALIV Business",
    "FY27 MOBILE CORPORATE SAC": "ALIV Business",
    "FY27 OPEX ALIV Head Office": "ALIV Head Office",
    "FY27 OPEX CBL Head Office": "CBL Head Office",
    "FY27 OPEX Consumer Sales": "Consumer Sales",
    "FY27 ALIV DIRECT COSTS (CONSUMER SALES) COMMISSIONS": "Consumer Sales",
    "FY27 MOBILE SAC COMMISSIONS": "Consumer Sales",
    "FY27 OPEX Consumer Marketing & Product Development": "Consumer Solutions",
    "FY27 CBL & ALIV DIRECT COSTS ROAMING INTERCONNECT OTHER": "Consumer Solutions",
    "FY27 CBL DIRECT COSTS CONTENT FEES": "Consumer Solutions",
    "FY27 CONSUMER REVENUE": "Consumer Solutions",
    "FY27 MOBILE CONSUMER SAC": "Consumer Solutions",
    "FY27 OPEX Customer Experience & Contact Center": "Customer Experience",
    "FY27 OPEX Engineering & Technology": "Engineering",
    "FY27 CBL DIRECT COSTS INTERNET BANDWIDTH (ENGINEERING)": "Engineering",
    "FY27 ALIV OPEX Finance": "Finance",
    "FY27 Aliv Gen & Admin Finance Opex": "Finance",
    "FY27 CBL Gen & Admin Finance Opex": "Finance",
    "FY27 CBL OPEX Finance": "Finance",
    "FY27 OPEX INTERNAL AUDIT": "Finance",
    "FY27 ALIV DIRECT COSTS (FINANCE) COMMISSIONS SERVICE FEES": "Finance",
    "FY27 INTERCOMPANY REVENUE": "Finance",
    "FY27 ALIV BELOW THE LINE": "Finance",
    "FY27 CBL BELOW THE LINE": "Finance",
    "FY27 MOBILE SAC_FINANCE": "Finance",
    "FY27 OPEX Human Resources": "Human Resources",
    "FY27 OPEX Information Technology": "Information Technology",
    "FY27 Legal BOARD EXPENSES": "Legal",
    "FY27 OPEX Legal": "Legal",
    "FY27 OPEX Media (MARKETING)": "Media",
    "FY27 CBL DIRECT COSTS MEDIA CONTENT FEES": "Media",
    "FY27 OPEX OSP Outside Plant": "OSP - Outside Plant",
    "FY27 OPEX Operations": "Operations",
    "FY27 OPEX Service Delivery": "Service Delivery",
}

_MONTH_SUFFIX = re.compile(
    r"_(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) Forecast\.xlsx$", re.I
)


def _key(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", value.lower())


_FOLDER_BY_KEY = {_key(stem): folder for stem, folder in EXCEL_FOLDERS.items()}


def department_folder(workbook_name: str) -> str | None:
    """The department folder for an Excel forecast workbook, or None if not mapped."""
    stem = _MONTH_SUFFIX.sub("", Path(workbook_name).name)
    return _FOLDER_BY_KEY.get(_key(stem))


_MONTHS = ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")


def _fiscal_position(month_abbr: str) -> int:
    """July = 0 .. June = 11 (the July-June fiscal year)."""
    month = [m.lower() for m in _MONTHS].index(month_abbr.lower()) + 1
    return (month - 7) % 12


def _archive_folder(folder: Path) -> Path:
    """The department's Archive folder (any capitalisation); made if missing."""
    for child in folder.iterdir():
        if child.is_dir() and child.name.casefold() == "archive":
            return child
    archive = folder / "ARCHIVE"
    archive.mkdir()
    return archive


def archive_older_months(folder: Path, name: str) -> tuple[list[str], list[str]]:
    """Move the same workbook's earlier months from ``folder`` into its Archive folder.

    For "..._Dec Forecast.xlsx", "..._Nov Forecast.xlsx" is moved. A later month
    (in the July-June year) is left where it is. A file with the same name already
    in Archive is kept; the moved one gets " (2)", " (3)", ... added.
    Returns (moved names, later-month names left in place)."""
    match = _MONTH_SUFFIX.search(name)
    if not match:
        return [], []
    stem = _key(name[: match.start()])
    new_position = _fiscal_position(match.group(1))
    moved, later = [], []
    for other in sorted(folder.iterdir()):
        found = _MONTH_SUFFIX.search(other.name)
        if not other.is_file() or not found or other.name.casefold() == name.casefold():
            continue
        if _key(other.name[: found.start()]) != stem:
            continue
        if _fiscal_position(found.group(1)) > new_position:
            later.append(other.name)
            continue
        archive = _archive_folder(folder)
        target = archive / other.name
        number = 2
        while target.exists():
            target = archive / f"{other.stem} ({number}){other.suffix}"
            number += 1
        shutil.move(str(other), str(target))
        moved.append(other.name)
    return moved, later


def shared_forecast_folder(fiscal_year: str = "FY27") -> Path:
    """The synced "<FY> Forecast Workbooks" folder holding the department folders."""
    name = f"{fiscal_year} Forecast Workbooks"
    configured = settings.get_path("forecast_workbooks_folder")
    if configured is not None:
        if not configured.is_dir():
            raise PlainLanguageError(
                f"settings.json points the forecast workbooks folder to {configured}, "
                "which was not found."
            )
        return configured
    for root in onedrive_roots():
        for parent in (root, root / "Shortcuts", root / "My files" / "Shortcuts"):
            # OneDrive names a shortcut "<owner>'s files - <folder>"; match either.
            try:
                children = sorted(c for c in parent.iterdir() if c.is_dir())
            except OSError:
                continue
            for candidate in children:
                named = candidate.name.casefold()
                if named != name.casefold() and not named.endswith(" - " + name.casefold()):
                    continue
                # The real one has the department folders; a personal folder with
                # the same name (holding .twb files) does not.
                if (candidate / "Finance").is_dir():
                    return candidate
    raise PlainLanguageError(
        f'The shared "{name}" folder is not on this computer.\n\n'
        f"In OneDrive on the web, go to {SHARED_LINK_LOCATION}, click the \"{name}\" "
        'folder\'s "..." menu and choose "Add shortcut to My files". Wait for OneDrive '
        "to show the folder on this PC, then publish again."
    )


def category_excel_workbooks(category: str, month_abbr: str) -> list[str]:
    """Every Excel forecast workbook of ``category`` for the month, e.g. "_Nov Forecast.xlsx"."""
    from automations.forecast.mapping import routes_for

    names: list[str] = []
    for route in routes_for([category]):
        name = _MONTH_SUFFIX.sub(f"_{month_abbr} Forecast.xlsx", route["workbook"])
        if name not in names:
            names.append(name)
    return names


def excel_publish_plan(
    category: str, step3_result: dict | None = None, *, month_abbr: str | None = None
) -> dict:
    """Excel workbooks of ``category`` to copy.

    With no Step 3 result (Publish is run by hand) every workbook of the
    category for ``month_abbr``; otherwise those whose checked sheets all passed.
    Returns {"copy": [workbook name], "skipped": [(workbook name, reason)]}."""
    if step3_result is None:
        return {"copy": category_excel_workbooks(category, month_abbr), "skipped": []}
    statuses: dict[str, list[str]] = {}
    for item in step3_result.get("results", []):
        if item.get("category", category) != category:
            continue
        name = Path(str(item.get("forecast_workbook") or "")).name
        if name:
            statuses.setdefault(name, []).append(str(item.get("status") or ""))
    copy, skipped = [], []
    for name, found in statuses.items():
        blocking = [s for s in found if s in ("FAIL", "ACTION REQUIRED", "PENDING")]
        if blocking:
            skipped.append((name, f"Step 3: {len(blocking)} sheet(s) did not pass"))
        elif "PASS" not in found:
            skipped.append((name, "Step 3 did not check this workbook"))
        else:
            copy.append(name)
    return {"copy": copy, "skipped": skipped}


def copy_category_to_onedrive(
    *,
    category: str,
    step3_result: dict | None = None,
    month_abbr: str | None = None,
    output_folder,
    fiscal_year: str = "FY27",
    shared_folder=None,
    log_folder=None,
    names=None,
) -> dict:
    """Copy the category's Excel workbooks (or just ``names``) into their department folders.

    A file with the same name already in the folder is replaced; the same
    workbook's earlier months are moved into that folder's Archive folder."""
    from shared.friendly_errors import explain

    folder_problem = ""
    plan = (
        {"copy": list(names), "skipped": []} if names
        else excel_publish_plan(category, step3_result, month_abbr=month_abbr)
    )
    results = [{"workbook": n, "status": "SKIPPED", "note": r} for n, r in plan["skipped"]]
    if plan["copy"]:
        try:
            root = Path(shared_folder) if shared_folder else shared_forecast_folder(fiscal_year)
        except Exception as exc:
            # One reason for all of them; the message shows it once.
            note = "Not copied: the shared folder was not found (see above)."
            results += [{"workbook": n, "status": "FAILED", "note": note} for n in plan["copy"]]
            plan["copy"] = []
            folder_problem = explain(exc)
    for name in plan["copy"]:
        record = {"workbook": name, "status": "FAILED", "note": ""}
        results.append(record)
        try:
            source = Path(output_folder) / name
            if not source.is_file():
                raise PlainLanguageError(f"{name} is not in the Forecast Output Folder.")
            folder = department_folder(name)
            if folder is None:
                raise PlainLanguageError(f"{name} has no OneDrive folder in the mapping.")
            target_folder = root / folder
            if not target_folder.is_dir():
                raise PlainLanguageError(f'The "{folder}" folder was not found in {root}.')
            target = target_folder / name
            replaced = target.exists()
            shutil.copy2(source, target)
            note = f"{'Replaced in' if replaced else 'Copied to'} {folder}"
            try:
                moved, later = archive_older_months(target_folder, name)
            except PermissionError:
                moved, later = [], []
                note += "; an older month could not be moved to Archive (open in Excel?)"
            if moved:
                note += "; moved to Archive: " + ", ".join(moved)
            if later:
                note += "; a later month is already there and was left: " + ", ".join(later)
            record.update(status="COPIED", folder=folder, note=note)
        except PermissionError:
            record["note"] = f"{name} is open in Excel (here or by someone in OneDrive). Close it and publish again."
        except Exception as exc:
            record["note"] = explain(exc)
    copied = sum(r["status"] == "COPIED" for r in results)
    failed = sum(r["status"] == "FAILED" for r in results)
    log_file = None
    if log_folder:
        log_folder = Path(log_folder)
        log_folder.mkdir(parents=True, exist_ok=True)
        log_file = log_folder / f"Step 4 Excel {category} {datetime.now():%Y%m%d_%H%M%S}.log"
        log_file.write_text(
            "\n".join(
                [f"Step 4 Excel copy to OneDrive: {category}"]
                + ([folder_problem] if folder_problem else [])
                + [
                 f"Copied {copied}, failed {failed}, skipped {len(results) - copied - failed}", ""]
                + [f"{r['status']:<8} {r['workbook']}  {r.get('note', '')}" for r in results]
            ),
            encoding="utf-8",
        )
    return {
        "category": category,
        "copied": copied,
        "failed": failed,
        "skipped": len(results) - copied - failed,
        "results": results,
        "folder_problem": folder_problem,
        "log_file": str(log_file) if log_file else None,
    }
