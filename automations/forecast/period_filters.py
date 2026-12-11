"""Make sure a Tableau tab shows every month of the fiscal year.

A forecast tab must cover July to June. When someone leaves a month filter on
a tab (e.g. MY(GL Posting Date) ticked for July-October only), the copied
figures and the validation total silently miss the other months. These
helpers:

  * ``select_all_fiscal_months``: rewrite the tab's GL Posting Date filter in
    the saved .twb so every fiscal month is selected (done when the period is
    set, before Tableau opens the file);
  * ``missing_fiscal_months``: after a copy, list the fiscal months that are
    not columns of the crosstab, so a short copy is never used.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from datetime import date

USER_NS = "http://www.tableausoftware.com/xml/user"
# Write the "user:" prefix Tableau itself uses (instead of ns0:).
ET.register_namespace("user", USER_NS)

# [my:GL Posting Date:ok], [tmn:GL Posting Date:ok], [mn:GL Posting Date:ok] ...
_POSTING_DATE = re.compile(r"\[(\w+):GL Posting Date:\w+\]$")


def fiscal_end_year(any_day: date) -> int:
    """FY27 runs July 2026 - June 2027: its end year is 2027."""
    return any_day.year + 1 if any_day.month >= 7 else any_day.year


def previous_forecast_type(forecast_start: date) -> str:
    """The Tableau Forecast Type for a run: the month before Forecast Start.

    October 2026 (Forecast Start 10/1/2026) -> "FY27 Forecast_092026"; July
    2027 -> "FY27 Forecast_062027" (June belongs to the fiscal year before).
    """
    month, year = (12, forecast_start.year - 1) if forecast_start.month == 1 else (
        forecast_start.month - 1, forecast_start.year)
    end = fiscal_end_year(date(year, month, 1))
    return f"FY{str(end)[-2:]} Forecast_{month:02d}{year}"


def fiscal_months(end_year: int) -> list[tuple[int, int]]:
    """(year, month) for July of end_year-1 through June of end_year."""
    return [(end_year - 1, m) for m in range(7, 13)] + [(end_year, m) for m in range(1, 7)]


def _month_names(year: int, month: int) -> set[str]:
    day = date(year, month, 1)
    return {
        f"{day:%b}-{day:%y}".casefold(),      # Jul-26
        f"{day:%b} {day:%y}".casefold(),      # Jul 26
        f"{day:%b}-{day:%Y}".casefold(),      # Jul-2026
        f"{day:%b} {day:%Y}".casefold(),      # Jul 2026
        f"{day:%B} {day:%Y}".casefold(),      # July 2026
        f"{day:%B}-{day:%Y}".casefold(),
    }


def _looks_like_month_header(header) -> bool:
    text = " ".join(str(header or "").split())
    return bool(re.fullmatch(r"[A-Za-z]{3,9}[- ]\d{2}(\d{2})?", text))


def missing_fiscal_months(headers, end_year: int) -> list[str]:
    """Fiscal months that are not column headers, e.g. ["Nov-26", "Dec-26", ...].

    A tab with no month columns at all (an annual summary) has nothing to
    check and returns [].
    """
    found = {" ".join(str(h or "").split()).casefold() for h in headers if _looks_like_month_header(h)}
    if not found:
        return []
    return [
        f"{date(y, m, 1):%b-%y}"
        for y, m in fiscal_months(end_year)
        if not (_month_names(y, m) & found)
    ]


def describe_months(months: list[str]) -> str:
    if len(months) <= 3:
        return ", ".join(months)
    return f"{months[0]} to {months[-1]} ({len(months)} months)"


def select_all_fiscal_months(worksheet: ET.Element, end_year: int) -> list[str]:
    """Select every fiscal month in the tab's GL Posting Date filter(s).

    Returns a short description of each filter changed ([] when every month
    was already selected). Month-Year ([my:...], members like 202607) and
    truncated-month ([tmn:...], members like #2026-07-01 00:00:00#) filters
    are set to the twelve fiscal months, so other years stay out; any other
    GL Posting Date filter (e.g. month number) is set to all values.
    """
    changed = []
    wanted = {
        "my": [f"{y}{m:02d}" for y, m in fiscal_months(end_year)],
        "tmn": [f"#{y}-{m:02d}-01 00:00:00#" for y, m in fiscal_months(end_year)],
    }
    for item in worksheet.iter("filter"):
        if item.get("class") != "categorical":
            continue
        match = _POSTING_DATE.search(item.get("column", ""))
        if not match:
            continue
        level = match.group(0)
        groups = list(item.iter("groupfilter"))
        if any(g.get("function") == "level-members" for g in groups) and not any(
            g.get("function") in {"except", "member"} for g in groups
        ):
            continue  # already "All"
        members = {
            str(g.get("member") or "").strip('"')
            for g in groups
            if g.get("function") == "member"
        }
        prefix = match.group(1)
        if prefix in wanted:
            if set(wanted[prefix]) <= members:
                continue
            for child in list(item):
                item.remove(child)
            union = ET.SubElement(item, "groupfilter", function="union")
            union.set(f"{{{USER_NS}}}ui-enumeration", "inclusive")
            union.set(f"{{{USER_NS}}}ui-marker", "enumerate")
            for value in wanted[prefix]:
                ET.SubElement(union, "groupfilter", function="member", level=level, member=value)
        else:
            for child in list(item):
                item.remove(child)
            everything = ET.SubElement(item, "groupfilter", function="level-members", level=level)
            everything.set(f"{{{USER_NS}}}ui-enumeration", "all")
            everything.set(f"{{{USER_NS}}}ui-marker", "enumerate")
        shown = ", ".join(sorted(members)) or "a partial selection"
        changed.append(f"{prefix.upper()}(GL Posting Date) was {shown[:80]}; now all fiscal months")
    return changed
