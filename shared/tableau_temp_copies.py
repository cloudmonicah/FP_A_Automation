"""Location for temporary Tableau (.twb) working copies.

Temporary copies must NEVER be written next to the source workbooks. They are
placed in a folder on this PC only (%LOCALAPPDATA%\\FPA Automation\\Tableau Temp
Copies), never a synced or shared folder, and deleted after each run.
"""
from __future__ import annotations

import time
from pathlib import Path
from uuid import uuid4

TEMP_COPY_FOLDER_NAME = "_Tableau_Temp_Copies"
STALE_AFTER_SECONDS = 12 * 60 * 60


def tableau_temp_folder() -> Path:
    from shared.output_root import local_work_folder

    return local_work_folder("Tableau Temp Copies")


def cleanup_stale_temp_copies(folder: Path | None = None) -> None:
    """Remove leftovers from crashed or killed runs (older than 12 hours)."""
    folder = folder or tableau_temp_folder()
    cutoff = time.time() - STALE_AFTER_SECONDS
    for item in folder.glob("*.twb"):
        try:
            if item.stat().st_mtime < cutoff:
                item.unlink()
        except OSError:
            pass


def temp_twb_path(source: str | Path, tag: str) -> Path:
    """Return a unique temp .twb path for ``source`` outside the source folder."""
    source = Path(source)
    folder = tableau_temp_folder()
    cleanup_stale_temp_copies(folder)
    return folder / f"{source.stem}_{tag}_{uuid4().hex[:8]}.twb"


def open_on_sheet(root, tab) -> None:
    """Make a .twb copy open on ``tab`` (``root`` is the parsed workbook XML).

    Tableau opens a workbook on the sheet whose window is marked maximized.
    Opening on the right tab means a long Window menu (where later tabs fall
    off the bottom of the screen) can no longer stop a capture.
    """
    import xml.etree.ElementTree as ET

    windows = root.find("./windows")
    if windows is None:
        return
    target = None
    for window in windows.findall("window"):
        if window.get("name") == tab:
            target = window
        elif window.get("maximized") is not None:
            del window.attrib["maximized"]
    if target is None:
        target = ET.SubElement(windows, "window", {"class": "worksheet", "name": tab})
    target.set("maximized", "true")

