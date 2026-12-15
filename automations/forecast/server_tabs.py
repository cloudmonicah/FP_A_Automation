"""Read forecast tabs from Tableau Server instead of Tableau Desktop.

Steps 2 and 3 normally open each .twb in Tableau Desktop, click the tab and
copy its crosstab. With "Read tabs from: Tableau Server" the app instead:

  1. sets the period in the .twb exactly as before (Step 1 for the
     consolidated workbook, Step 3's preparation for each individual one),
  2. publishes the file over its server workbook - only when the file
     changed since the app last published it, and
  3. downloads the tab's crosstab from the server (REST ``crosstab/excel``).

The rows come back shaped like the Desktop copy (labels repeated down the
lines, months as "Jul-26", whole dollars), so pasting and validating are
unchanged. Tableau Desktop stays available as the fallback.

The download alone can't set the period: Forecast Start is a parameter the
server keeps as published, so publishing first is what makes the server show
the chosen month.
"""

from __future__ import annotations

import io
import re
import time
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

from shared.friendly_errors import PlainLanguageError

from .tableau_service import raw_copy_path

DESKTOP = "Tableau Desktop"
SERVER = "Tableau Server"
SOURCES = (DESKTOP, SERVER)


def _key(name) -> str:
    """Names match ignoring case and extra spaces."""
    return " ".join(str(name or "").split()).casefold()


# ------------------------------------------------------------------
# Crosstab .xlsx -> rows like the Desktop clipboard copy
# ------------------------------------------------------------------


def _header(cell) -> str:
    """Month headers as the Desktop copy shows them ("Jul-26")."""
    if isinstance(cell, (date, datetime)):
        return cell.strftime("%b-%y")
    text = str(cell if cell is not None else "").strip()
    match = re.fullmatch(r"([A-Za-z]{3})[A-Za-z]*[- ,]+(\d{4}|\d{2})", text)
    if match:
        return f"{match.group(1).title()}-{match.group(2)[-2:]}"
    return text


def is_total(value) -> bool:
    return str(value or "").strip().casefold() in {"total", "grand total"}


def is_figure_header(header: str) -> bool:
    return header == "Grand Total" or bool(
        re.fullmatch(r"[A-Za-z]+[- ]\d{2,4}|[A-Za-z]+ \d{4}", header)
    )


def crosstab_xlsx_to_rows(content: bytes) -> list[dict]:
    """Turn Tableau's crosstab .xlsx into row dictionaries.

    A label Tableau repeats down several lines is one merged cell in the
    download; it is copied to every line it covers, like the clipboard copy.
    A total line keeps the labels to its left ("CBL / Total / Total").
    """
    from openpyxl import load_workbook

    sheet = load_workbook(io.BytesIO(content), data_only=True).worksheets[0]
    raw = [list(row) for row in sheet.iter_rows(values_only=True)]
    filled = [list(row) for row in raw]
    for merged in sheet.merged_cells.ranges:
        top = sheet.cell(merged.min_row, merged.min_col).value
        for r in range(merged.min_row - 1, min(merged.max_row, len(filled))):
            for c in range(merged.min_col - 1, min(merged.max_col, len(filled[r]))):
                filled[r][c] = top
    keep = [i for i, line in enumerate(raw) if any(cell not in (None, "") for cell in line)]
    lines = [raw[i] for i in keep]
    filled = [filled[i] for i in keep]
    if not lines:
        raise PlainLanguageError("Tableau Server returned an empty table for this tab.")

    header = [_header(cell) for cell in lines[0]]
    first_number = next((i for i, h in enumerate(header) if is_figure_header(h)), len(header))
    rows, above = [], [None] * first_number
    for line, merged_line in zip(lines[1:], filled[1:]):
        labels = list(line[:first_number])
        if not any(is_total(v) for v in labels):
            labels = list(merged_line[:first_number])
            above = labels
        else:
            cut = next(i for i, v in enumerate(labels) if is_total(v))
            labels = [
                above[i] if i < cut and labels[i] in (None, "")
                else ("Total" if labels[i] in (None, "") else labels[i])
                for i in range(first_number)
            ]
        values = labels + list(line[first_number:])
        rows.append({name: ("" if value is None else str(value)) for name, value in zip(header, values)})
    return rows


def _figure(value):
    text = str(value if value is not None else "").replace(",", "").strip()
    if not text:
        return 0.0
    try:
        return float(text)
    except ValueError:
        return None


def drop_zero_rows(rows: list[dict]) -> list[dict]:
    """Remove detail lines whose every figure is blank or zero.

    The workbooks' "Zero Filter" hides these in Tableau Desktop; on the server
    the same line can come back as -0.0000000000000568 (rounding noise), and
    the rows below it in Excel would shift. Total lines are always kept.
    """
    if not rows:
        return rows
    figures = [h for h in rows[0] if is_figure_header(h)]
    if not figures:
        return rows
    kept = []
    for row in rows:
        labels = [v for k, v in row.items() if k not in figures]
        values = [_figure(row.get(h)) for h in figures]
        if not any(is_total(v) for v in labels) and all(v is not None and abs(v) < 0.005 for v in values):
            continue
        kept.append(row)
    return kept


def round_to_whole_numbers(rows: list[dict]) -> list[dict]:
    """Whole dollars, as Tableau shows them; halves round away from zero."""
    if not rows:
        return rows
    figures = [h for h in rows[0] if is_figure_header(h)]
    out = []
    for row in rows:
        row = dict(row)
        for h in figures:
            text = str(row.get(h) or "").replace(",", "").strip()
            if not text:
                continue
            try:
                row[h] = str(int(Decimal(text).quantize(Decimal("1"), rounding=ROUND_HALF_UP)))
            except (InvalidOperation, ValueError):
                continue
        out.append(row)
    return out


def rows_from_crosstab(content: bytes) -> list[dict]:
    return round_to_whole_numbers(drop_zero_rows(crosstab_xlsx_to_rows(content)))


# ------------------------------------------------------------------
# Reading tabs
# ------------------------------------------------------------------


class ServerTabReader:
    """Publishes a .twb when it changed, then downloads its tabs.

    ``publisher`` is a signed-in ``publish_service.TableauServerPublisher``;
    use ``open_reader`` to sign in from a file's server address.
    """

    def __init__(self, publisher, raw_output_folder=None):
        self.publisher = publisher
        self.raw_output_folder = raw_output_folder
        self._workbooks = {}  # content_url -> server workbook
        self._views = {}  # workbook id -> views
        self.published = []  # file names published during this run

    def close(self):
        self.publisher.close()

    def __enter__(self):
        return self

    def __exit__(self, *_):
        self.close()

    def _workbook(self, content_url: str, refresh: bool = False):
        if refresh or content_url not in self._workbooks:
            self._workbooks[content_url] = self.publisher.find(content_url)
        return self._workbooks[content_url]

    def make_current(self, path) -> bool:
        """Publish ``path`` over its server workbook unless the server already
        has exactly this file from the app. Returns True when it published."""
        from .publish_service import file_fingerprint, last_published, server_details

        content_url = server_details(path)["content_url"]
        workbook = self._workbook(content_url)
        record = last_published(content_url)
        if (
            record
            and record.get("fingerprint") == file_fingerprint(path)
            and str(record.get("updated_at")) == str(getattr(workbook, "updated_at", "") or "")
        ):
            return False
        started = time.perf_counter()
        print(f'Publishing "{Path(path).name}" so the server shows the period...', flush=True)
        self.publisher.publish(path, existing=workbook)
        print(f"Published in {time.perf_counter() - started:.0f}s", flush=True)
        self._workbook(content_url, refresh=True)
        self._views.pop(workbook.id, None)
        self.published.append(Path(path).name)
        return True

    def _view(self, workbook, tab: str):
        if workbook.id not in self._views:
            self.publisher.server.workbooks.populate_views(workbook)
            self._views[workbook.id] = list(workbook.views)
        for view in self._views[workbook.id]:
            if _key(view.name) == _key(tab):
                return view
        names = ", ".join(sorted(v.name for v in self._views[workbook.id])[:15]) or "none"
        raise PlainLanguageError(
            f'The tab "{tab}" is not on Tableau Server in "{workbook.name}". Hidden tabs are '
            "not published; unhide it in Tableau Desktop, save, and run again (the app "
            f"publishes the file). Tabs on the server include: {names}."
        )

    def read_tab(self, path, tab: str, sequence_number=None) -> list[dict]:
        """The tab's crosstab from the server, as rows like the Desktop copy."""
        content, name = self.download(path, tab, sequence_number)
        rows = rows_from_crosstab(content)
        if not rows:
            raise PlainLanguageError(f'Tableau Server returned an empty table for "{name}".')
        return rows

    def download(self, path, tab: str, sequence_number=None) -> tuple[bytes, str]:
        """The tab's crosstab .xlsx as the server sends it, and the tab's name."""
        from .publish_service import server_details

        TSC = self.publisher._tsc
        workbook = self._workbook(server_details(path)["content_url"])
        view = self._view(workbook, tab)
        started = time.perf_counter()
        self.publisher.server.views.populate_excel(view, TSC.ExcelRequestOptions(maxage=1))
        content = b"".join(view.excel)
        if self.raw_output_folder is not None:
            # A copy of exactly what the server sent; never stops the run.
            try:
                raw = raw_copy_path(self.raw_output_folder, view.name, sequence_number).with_suffix(".xlsx")
                raw.write_bytes(content)
            except OSError as exc:
                print(f"[RAW COPY NOT SAVED] {view.name}: {exc}", flush=True)
        print(f"Tableau Server: {view.name} downloaded in "
              f"{time.perf_counter() - started:.1f}s", flush=True)
        return content, view.name


def open_reader(path, credentials: dict | None, raw_output_folder=None, publisher_factory=None):
    """Sign in to the server ``path`` was published to."""
    from .publish_service import TableauServerPublisher, server_address, server_details

    try:
        site = server_details(path)["site"]
    except Exception:  # no server ID in this file: reported when its tab is read
        site = ""
    credentials = credentials or {}
    factory = publisher_factory or TableauServerPublisher
    publisher = factory(
        server_address(path), credentials.get("username"), credentials.get("password"), site
    )
    return ServerTabReader(publisher, raw_output_folder)


def extract_worksheets_from_server(reader: ServerTabReader, path, worksheet_names):
    """Step 2: like ``tableau_service.extract_forecast_worksheets``, from the server.

    Returns ({tab: rows}, {tab: reason}); one bad tab never stops the others.
    """
    names, seen = [], set()
    for name in worksheet_names:
        name = str(name or "").strip()
        if name and _key(name) not in seen:
            seen.add(_key(name))
            names.append(name)
    results, errors = {}, {}
    for number, name in enumerate(names, start=1):
        try:
            results[name] = reader.read_tab(path, name, number)
        except Exception as exc:  # noqa: BLE001 - report every tab, keep going
            errors[name] = str(exc) if isinstance(exc, PlainLanguageError) else f"{type(exc).__name__}: {exc}"
            print(f"[TABLEAU SERVER READ FAILED] {name}: {errors[name]}", flush=True)
    return results, errors
