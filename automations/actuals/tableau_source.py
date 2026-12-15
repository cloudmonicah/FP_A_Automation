"""Where Actuals Validation reads its Tableau tabs: Tableau Desktop or Tableau Server.

Every Actuals area (OPEX, Direct Cost, Revenue, SAC, Below the Line and the
individual workbooks) prepares a working copy of a .twb with the closed
period set, opens it in Tableau Desktop and copies a tab. With
"Tableau Server" chosen, the same three calls are answered from the server
instead, so the areas themselves are unchanged:

  * ``forecast.tableau_service.open_tableau_workbook`` opens nothing,
  * ``get_tableau_crosstab_text`` / ``get_tableau_crosstab_rows`` publish
    the prepared copy over its server workbook (only when it changed since the
    app last published it) and download the tab.

The choice holds for one run: ``with reading_from(SERVER, credentials): ...``
around the run, on the thread that runs it. Desktop is the default and the
fallback when the server is down.
"""

from __future__ import annotations

import threading
from contextlib import contextmanager
from pathlib import Path

from automations.forecast.server_tabs import DESKTOP, SERVER, SOURCES  # noqa: F401
from shared.friendly_errors import PlainLanguageError

_state = threading.local()


@contextmanager
def reading_from(source: str, credentials: dict | None = None, *, reader_factory=None):
    """Read tabs from ``source`` for the code run inside this block.

    Sign-in happens at the first tab read (the server address comes from that
    workbook) and is reused for the rest of the run.
    """
    previous = getattr(_state, "server", None)
    _state.server = (
        {"credentials": credentials, "reader": None, "factory": reader_factory}
        if source == SERVER
        else None
    )
    try:
        yield
    finally:
        server = _state.server
        _state.server = previous
        if server and server["reader"] is not None:
            try:
                server["reader"].close()
            except Exception:  # sign-out problems never fail a finished run
                pass


def from_server() -> bool:
    return getattr(_state, "server", None) is not None


def published_this_run() -> list[str]:
    server = getattr(_state, "server", None)
    return list(server["reader"].published) if server and server["reader"] else []


def _reader(path):
    server = _state.server
    if server["reader"] is None:
        from automations.forecast.server_tabs import open_reader

        server["reader"] = (server["factory"] or open_reader)(path, server["credentials"])
    return server["reader"]


def read_text(tableau_workbook_path, worksheet_name: str, *, raw_output_folder=None,
              sequence_number=None) -> str:
    """The tab from Tableau Server, as the text Tableau Desktop copies."""
    if not tableau_workbook_path:
        raise PlainLanguageError(
            f'Can\'t read "{worksheet_name}" from Tableau Server: no workbook was given.'
        )
    path = Path(tableau_workbook_path)
    reader = _reader(path)
    if raw_output_folder is not None:
        reader.raw_output_folder = raw_output_folder
    reader.make_current(path)
    content, name = reader.download(path, worksheet_name, sequence_number)
    text = crosstab_text(content)
    if not text.strip():
        raise PlainLanguageError(f'Tableau Server returned an empty table for "{name}".')
    return text


def _cell_text(value, number_format: str = "") -> str:
    from datetime import date, datetime

    if value is None:
        return ""
    if "%" in (number_format or "") and isinstance(value, (int, float)):
        # Var % columns: Desktop copies "12.5%"; the parsers skip such cells.
        return f"{value * 100:.1f}%"
    if isinstance(value, (datetime, date)):
        return value.strftime("%B %Y")
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return f"{value:.6f}".rstrip("0").rstrip(".")
    return str(value)


def crosstab_text(content: bytes) -> str:
    """Tableau Server's crosstab .xlsx as Tableau Desktop's clipboard text.

    Header rows are kept as they are (a month spanning its Actual / Budget /
    Var columns stays in the first of them, blanks after, as Desktop copies
    it). In the lines below, a label spanning several lines is repeated on
    each, and a "Total" spanning several label columns fills each of them,
    as the Desktop copy shows. Lines with nothing in them are dropped.
    """
    from io import BytesIO

    from openpyxl import load_workbook

    from automations.forecast.server_tabs import is_total

    sheet = load_workbook(BytesIO(content), data_only=True).worksheets[0]
    grid = [[cell.value for cell in row] for row in sheet.iter_rows()]
    formats = [[cell.number_format for cell in row] for row in sheet.iter_rows()]
    for merged in sheet.merged_cells.ranges:
        top = sheet.cell(merged.min_row, merged.min_col).value
        down = merged.max_row > merged.min_row and merged.max_col == merged.min_col
        if not (down or is_total(top)):
            continue  # a header spanning its columns stays in the first one
        for r in range(merged.min_row - 1, merged.max_row):
            for c in range(merged.min_col - 1, merged.max_col):
                if r < len(grid) and c < len(grid[r]):
                    grid[r][c] = top
    lines = [
        "\t".join(_cell_text(cell, fmt) for cell, fmt in zip(row, row_formats))
        for row, row_formats in zip(grid, formats)
        if any(cell not in (None, "") for cell in row)
    ]
    return "\r\n".join(lines) + "\r\n" if lines else ""


def desktop_wait(seconds: float) -> None:
    """Wait for Tableau Desktop to settle; nothing to wait for on the server."""
    if seconds and not from_server():
        import time

        time.sleep(seconds)
