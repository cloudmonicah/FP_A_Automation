"""SAC (Subscriber Acquisition Costs) actuals validation — ALIV only.

Statement: the "SAC", "Less: Handset revenues" and "Net SAC" lines of the
ALIV P & L_ sheet ($000).
Consolidated Tableau: Cable Bahamas Group_SAC.twb, tab "SAC YEAR TO DATE SUMMARY".
Individual Tableau: the same tab in ALIV Consumer SAC.twb (every GL FS Revenue
by Type except CORPORATE), ALIV Corporate SAC.twb (CORPORATE) and
ALIV SAC_Finance.twb (inventory provision, other charges) and 500105 from the
Direct Costs Details tab of Cable Bahamas Group Direct Costs_Top Up Plan and
Handset Commission.twb, added up.
The individual workbooks are taken from the folder of the consolidated one.

Each tab is captured twice from a temporary copy, with the Revenue run's period
settings (prepare_revenue_copy): the closed month (MONTH) and July..closed
month (YTD). GL Sub Segment code is added to the tab's rows in the copy, and
each report line is the sum of its sub codes (SAC_LINES). Handset revenues are
credits in Tableau, so their sign is flipped to match the statement.
"""
from __future__ import annotations
from automations.actuals import tableau_source

import getpass
import shutil
import time
from datetime import date, datetime
from pathlib import Path
from uuid import uuid4

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from automations.actuals.below_the_line_validation_service import (
    AMOUNT_FORMAT,
    add_sub_code_rows,
    write_executive_summary,
    _capture_note,
    capture_with_reopen,
    BAND_FILL,
    BORDER,
    MONTHLY_COLOR,
    NAVY,
    STATUS_COLORS,
    TOLERANCE_000,
    YTD_COLOR,
    _number,
    canonical,
    round_000,
)

AREA = "SAC"
TAB = "SAC YEAR TO DATE SUMMARY"
CONSOLIDATED_WORKBOOK = "Cable Bahamas Group_SAC.twb"
# Individual = these workbooks added together (same folder as the consolidated one).
# ALIV SAC_Finance holds 500303 Inventory SAC provision and 500302 Other charges.
# 500105 Handset staff commissions consumer is in none of the SAC workbooks; it
# comes from the Direct Costs Details tab of this workbook (same folder).
COMMISSION_WORKBOOK = "Cable Bahamas Group Direct Costs_Top Up Plan and Handset Commission.twb"
COMMISSION_TAB = "Direct Costs Details"
INDIVIDUAL_WORKBOOKS = (
    "ALIV Consumer SAC.twb",
    "ALIV Corporate SAC.twb",
    "ALIV SAC_Finance.twb",
    COMMISSION_WORKBOOK,
)
# Tab per workbook (default TAB) and, where a workbook also holds other costs,
# the only sub codes taken from it.
WORKBOOK_TABS = {COMMISSION_WORKBOOK: COMMISSION_TAB}
WORKBOOK_CODES = {COMMISSION_WORKBOOK: ("500105",)}
# Which individual workbooks feed each line (Net SAC = SAC − Handset revenues).
INDIVIDUAL_SOURCES = {
    "SAC": INDIVIDUAL_WORKBOOKS,
    "Less: Handset revenues": ("ALIV Consumer SAC.twb", "ALIV Corporate SAC.twb"),
}

SAC_LINE = "SAC"
HANDSET_LINE = "Less: Handset revenues"
NET_LINE = "Net SAC"
# Statement line -> GL sub codes added up in Tableau (October 2026 tie-out:
# SAC 750,456; Handset revenues -446,830; Net SAC 303,627).
SAC_CODES = (
    "500001",  # Handset landed cost - pre acq
    "500101",  # Prepaid acquisition
    "500105",  # Handset staff commissions consumer
    "500201",  # Consumer postpaid IFRS h/set def amort costs
    "500301",  # SIM card cost
    "500302",  # Other charges
    "500303",  # Inventory SAC provision
    "500005",  # Corporate postpaid acquisition
    "500202",  # Corporate postpaid IFRS h/set def amort costs
)
HANDSET_CODES = (
    "470001",  # Device revenue - prepaid acquisition
    "470201",  # IFRS 15 equipment revenue - consumer
    "470301",  # Handset promotions & discounts
    "470101",  # SIM card revenue
    "470102",  # Accessory revenue
    "470005",  # Device revenue - corporate postpaid acquisition
    "470202",  # IFRS 15 equipment revenue - corporate
)
SAC_LINES = (SAC_LINE, HANDSET_LINE, NET_LINE)
SUB_CODE = "GL Sub Segment code"


def code_totals(rows, company=None, only=None) -> dict:
    """{sub code: Actual ($)} from a parsed capture; Total rows skipped.

    ``company`` keeps only that Company's rows (when the tab shows Company);
    ``only`` keeps only those sub codes."""
    totals: dict = {}
    if not rows:
        return totals
    dims = [k for k in rows[0] if k == "Company" or k.startswith("GL ")]
    for row in rows:
        if any(canonical(row.get(d)) in ("TOTAL", "GRAND TOTAL") for d in dims):
            continue
        if company and "Company" in row and canonical(row.get("Company")) != canonical(company):
            continue
        if only is not None and str(row.get(SUB_CODE) or "").strip() not in only:
            continue
        code = str(row.get(SUB_CODE) or "").strip()
        value = _number(row.get("_actual"))
        if not code or value is None:
            continue
        totals[code] = totals.get(code, 0.0) + value
    return totals


def parse_month_columns(text, basis, closed_period):
    """Rows of a tab that shows each month as columns ("October 2026 Actual YTD").

    ``_actual`` is the sum of the Actual columns for the closed month (MONTH)
    or July..closed month (YTD); other months and Grand Total are ignored."""
    import re

    from automations.actuals.direct_cost_validation_service import (
        _parse_direct_cost_crosstab_text,
    )

    rows = _parse_direct_cost_crosstab_text(text)
    if not rows:
        raise ValueError("Capture is empty.")
    fiscal_start = date(closed_period.year - (closed_period.month < 7), 7, 1)
    lower = fiscal_start if basis == "YTD" else date(closed_period.year, closed_period.month, 1)
    wanted = []
    for header in rows[0]:
        match = re.match(r"^([A-Z]+ \d{4}) ACTUAL", canonical(header))
        if not match:
            continue
        month = datetime.strptime(match[1].title(), "%B %Y").date()
        if lower <= month <= closed_period:
            wanted.append(header)
    expected = 1 if basis == "MONTH" else (
        (closed_period.year - lower.year) * 12 + closed_period.month - lower.month + 1
    )
    if len(wanted) != expected:
        raise ValueError(
            f"Expected {expected} month column(s) up to {closed_period:%B %Y}; found {len(wanted)}."
        )
    dims = [h for h in rows[0] if h == "Company" or h.startswith("GL ")]
    last = {h: "" for h in dims}
    for row in rows:
        for h in dims:
            value = str(row.get(h) or "").strip()
            if value:
                if value != last[h]:
                    for lower_dim in dims[dims.index(h) + 1 :]:
                        last[lower_dim] = ""
                last[h] = value
            else:
                row[h] = last[h]
        parts = [_number(row.get(h)) for h in wanted]
        parts = [v for v in parts if v is not None]
        row["_actual"] = sum(parts) if parts else ""
    return rows


def line_values(codes) -> dict | None:
    """{line: $} for SAC, Handset revenues (shown positive) and Net SAC."""
    if codes is None:
        return None
    sac = sum(codes.get(c, 0.0) for c in SAC_CODES)
    handset = sum(codes.get(c, 0.0) for c in HANDSET_CODES)
    return {SAC_LINE: sac, HANDSET_LINE: -handset, NET_LINE: sac + handset}


def unmapped_codes(codes) -> list[str]:
    known = set(SAC_CODES) | set(HANDSET_CODES)
    return sorted(c for c, v in (codes or {}).items() if c not in known and round(v))


def compare(fs, consolidated, individual, line=SAC_LINE) -> dict:
    """One SAC line ($000 inputs). V1 = Consolidated − FS; V2 = Individual − Consolidated."""
    v1 = None if fs is None or consolidated is None else round(consolidated - fs, 1)
    v2 = None if consolidated is None or individual is None else round(individual - consolidated, 1)
    notes = []
    if fs is None:
        notes.append("Financial statement value missing")
    if consolidated is None:
        notes.append("Consolidated Tableau value missing")
    elif v1 is not None and abs(v1) > TOLERANCE_000:
        notes.append(
            f"Tableau is ${abs(v1):,.0f}K {'above' if v1 > 0 else 'below'} the Financial Statement"
        )
    if individual is None:
        notes.append("Individual Tableau not captured")
    elif v2 is not None and abs(v2) > TOLERANCE_000:
        notes.append(f"Individual differs from Consolidated by {v2:,.1f}")
    if v1 is None or v2 is None:
        status = "PENDING"
    elif abs(v1) <= TOLERANCE_000 and abs(v2) <= TOLERANCE_000:
        status = "PASS"
    else:
        status = "REVIEW REQUIRED"
    return {
        "line": line,
        "fs": fs,
        "consolidated": consolidated,
        "individual": individual,
        "v1": v1,
        "v2": v2,
        "status": status,
        "note": "; ".join(notes),
    }


def write_report(path, compared, closed_period, forecast_type, forecast_start, run_at=None):
    """One sheet, "ALIV SAC": Statement | Consolidated | Individual | V1 | V2 | Status | Notes."""
    run_at = run_at or datetime.now()
    font = "Aptos"
    workbook = Workbook()
    ws = workbook.active
    ws.title = "ALIV SAC"
    ws.sheet_view.showGridLines = False
    last = 15
    ws["A1"] = "ALIV SAC — ACTUALS VALIDATION"
    ws["A1"].font = Font(name=font, size=16, bold=True, color="FFFFFF")
    for col in range(1, last + 1):
        ws.cell(1, col).fill = PatternFill("solid", fgColor=NAVY)
    start = forecast_start
    if isinstance(start, (date, datetime)):
        start = f"{start:%Y-%m-%d}"
    ws["A2"] = (
        f"Closed period: {closed_period:%B %Y}  |  Forecast: {forecast_type} from {start}"
        f"  |  Run: {run_at:%Y-%m-%d %H:%M}  |  By: {getpass.getuser()}"
    )
    ws["A2"].font = Font(name=font, size=10, color="404040")
    ws["A3"] = (
        "All amounts in $000. Consolidated = Cable Bahamas Group_SAC.twb; Individual = "
        "ALIV Consumer SAC.twb + ALIV Corporate SAC.twb + ALIV SAC_Finance.twb (tab \"SAC YEAR TO DATE SUMMARY\"). "
        "Each line adds its GL sub codes (SAC: 500xxx from Consumer + Corporate + SAC_Finance, "
        "plus 500105 from Direct Costs_Top Up Plan and Handset Commission; "
        "Handset revenues: 470xxx from Consumer + Corporate, shown positive; "
        "Net SAC = SAC − Handset revenues). V1 = Consolidated − Financial Statement. V2 = Individual − Consolidated. V1, V2 and "
        "Status are live Excel formulas. PASS when both variances are within the tolerance in O4."
    )
    ws["A3"].font = Font(name=font, size=9, italic=True, color="595959")
    ws["N4"] = "Tolerance (± $000)"
    ws["O4"] = TOLERANCE_000
    ws["N4"].font = Font(name=font, size=10, bold=True)
    ws["N4"].alignment = Alignment(horizontal="right")
    ws["O4"].font = Font(name=font, size=10, bold=True)
    ws.merge_cells("B5:H5")
    ws.merge_cells("I5:O5")
    ws["B5"] = f"MONTHLY — {closed_period:%B %Y}"
    ws["I5"] = f"YEAR TO DATE — {closed_period:%B %Y}"
    for col in range(2, last + 1):
        ws.cell(5, col).fill = PatternFill("solid", fgColor=MONTHLY_COLOR if col <= 8 else YTD_COLOR)
    for cell in ("B5", "I5"):
        ws[cell].font = Font(name=font, size=11, bold=True, color="FFFFFF")
        ws[cell].alignment = Alignment(horizontal="center")
    block = [
        "Financial Statement",
        "Consolidated Tableau",
        "Individual Tableau",
        "V1\nConsolidated − FS",
        "V2\nIndividual − Consolidated",
        "Status",
        "Notes",
    ]
    for col, text in enumerate(["Financial Statement Line"] + block + block, 1):
        cell = ws.cell(6, col, text)
        cell.font = Font(name=font, size=10, bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.fill = PatternFill(
            "solid", fgColor=NAVY if col == 1 else (MONTHLY_COLOR if col <= 8 else YTD_COLOR)
        )
    ws.row_dimensions[6].height = 36
    L = get_column_letter
    for row, line in enumerate(SAC_LINES, 7):
        is_net = line == NET_LINE
        ws.cell(row, 1, line)
        for first_col, basis in ((2, "MONTH"), (9, "YTD")):
            item = compared[basis][line]
            fs, cons, ind, v1, v2, status, note = range(first_col, first_col + 7)
            ws.cell(row, fs, item["fs"])
            ws.cell(row, cons, item["consolidated"])
            ws.cell(row, ind, item["individual"])
            ws.cell(row, v1, f'=IF(OR({L(fs)}{row}="",{L(cons)}{row}=""),"",{L(cons)}{row}-{L(fs)}{row})')
            ws.cell(row, v2, f'=IF(OR({L(cons)}{row}="",{L(ind)}{row}=""),"",{L(ind)}{row}-{L(cons)}{row})')
            ws.cell(
                row,
                status,
                f'=IF(OR({L(v1)}{row}="",{L(v2)}{row}=""),"PENDING",'
                f'IF(AND(ABS({L(v1)}{row})<=$O$4,ABS({L(v2)}{row})<=$O$4),"PASS","REVIEW REQUIRED"))',
            )
            ws.cell(row, note, item.get("note") or "")
            for col in (fs, cons, ind, v1, v2):
                ws.cell(row, col).number_format = AMOUNT_FORMAT
                ws.cell(row, col).font = Font(name=font, size=10, bold=is_net)
            ws.cell(row, status).font = Font(
                name=font, size=10, bold=True, color=STATUS_COLORS.get(item["status"], "404040")
            )
            ws.cell(row, status).alignment = Alignment(horizontal="center")
            ws.cell(row, note).alignment = Alignment(wrap_text=True, vertical="center")
            ws.cell(row, note).font = Font(name=font, size=10)
        ws.cell(row, 1).font = Font(name=font, size=10, bold=is_net)
        for col in range(1, last + 1):
            ws.cell(row, col).border = (
                Border(top=Side(style="thin", color="404040"), bottom=Side(style="double", color="404040"))
                if is_net
                else Border(bottom=BORDER)
            )
        ws.row_dimensions[row].height = 30
    for col in range(1, last + 1):
        ws.column_dimensions[get_column_letter(col)].width = 14
    ws.column_dimensions["A"].width = 30
    for letter in ("G", "N"):
        ws.column_dimensions[letter].width = 18
    for letter in ("H", "O"):
        ws.column_dimensions[letter].width = 34
    ws.freeze_panes = "B7"
    checks, exceptions = [], []
    for basis, label in (("MONTH", "Monthly"), ("YTD", "Year to Date")):
        items = [compared[basis][line] for line in SAC_LINES]
        checks.append({"group": "ALIV SAC", "check": label, "statuses": [i["status"] for i in items]})
        for item in items:
            if item["status"] != "PASS":
                exceptions.append({
                    "sheet": "ALIV SAC",
                    "line": item["line"],
                    "check": label,
                    "status": item["status"],
                    "note": item.get("note") or "",
                })
    write_executive_summary(
        workbook,
        title="ALIV SAC — EXECUTIVE SUMMARY",
        run_line=ws["A2"].value,
        scope_line=(
            "ALIV statement vs Cable Bahamas Group_SAC.twb (Consolidated) vs the individual "
            "workbooks. SAC, Less: Handset revenues and Net SAC are built from GL sub codes. "
            f"Amounts in $000; tolerance ±{TOLERANCE_000:g}."
        ),
        checks=checks,
        exceptions=exceptions,
    )
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    return path


def run_live_sac_validation(
    *,
    tableau_workbook_path,
    aliv_fs_path,
    output_paths,
    closed_period,
    tableau_settings=None,
    capture=None,
    opener=None,
    closer=None,
    wait_seconds=8,
):
    from automations.actuals.adaptive_aliv_statement_reader import norm, read_aliv_period
    from automations.actuals.crosstab_audit import append_crosstab
    from automations.actuals.revenue_validation_service import (
        parse_capture,
        prepare_revenue_copy,
        resolve_worksheet,
        revenue_forecast_settings,
    )
    from shared.friendly_errors import PlainLanguageError, explain
    from shared.tableau_temp_copies import temp_twb_path

    if capture is None:
        from automations.actuals.tableau_desktop_export_service import (
            get_tableau_crosstab_text,
        )

        capture = get_tableau_crosstab_text
    if opener is None:
        from automations.forecast.tableau_service import open_tableau_workbook

        opener = open_tableau_workbook
    if closer is None:
        from automations.actuals.tableau_desktop_close_service import (
            close_tableau_forecast_workbook,
        )

        closer = close_tableau_forecast_workbook

    consolidated = Path(tableau_workbook_path or "")
    if not consolidated.is_file() or consolidated.suffix.lower() != ".twb":
        raise ValueError(f"Select the SAC consolidated TWB ({CONSOLIDATED_WORKBOOK}).")
    sources = [("consolidated", consolidated)] + [
        ("individual", consolidated.parent / name) for name in INDIVIDUAL_WORKBOOKS
    ]
    notes = {"MONTH": [], "YTD": []}
    found = read_aliv_period(aliv_fs_path, closed_period)
    statement = {line: found.get(norm(line)) for line in SAC_LINES}
    for line, value in statement.items():
        if value is None:
            for basis in notes:
                notes[basis].append(f"ALIV statement line not found (or found twice): {line}")
    tag = closed_period.strftime("%Y-%m")
    folder = Path(output_paths.get("sac") or Path(output_paths["month_folder"]) / AREA)
    folder.mkdir(parents=True, exist_ok=True)
    raw = Path(output_paths["tableau_raw_copies"]) / f"SAC_Actuals_{uuid4().hex[:8]}"
    raw.mkdir(parents=True, exist_ok=True)
    audit = raw / "SAC_Actuals_Crosstabs.xlsx"
    values = {basis: {} for basis in ("MONTH", "YTD")}
    filters_used = []
    sequence = 0
    for basis in ("MONTH", "YTD"):
        for role, source in sources:
            sequence += 1
            temporary = None
            opened = False
            try:
                if not source.is_file():
                    raise PlainLanguageError(
                        f"{source.name} was not found next to {consolidated.name}."
                    )
                months_as_columns = source.name in WORKBOOK_TABS
                tab = resolve_worksheet(source, WORKBOOK_TABS.get(source.name, TAB))
                temporary = temp_twb_path(source, f"SAC_{basis}")
                shutil.copy2(source, temporary)
                filters = prepare_revenue_copy(
                    temporary,
                    temporary,
                    [tab],
                    closed_period,
                    basis,
                    tableau_settings,
                    require_date_filter=not months_as_columns,
                )
                add_sub_code_rows(temporary, tab)
                filters_used.append({"Basis": basis, "Workbook": source.name, **filters})
                print(f"SAC {basis}: {source.name} | {filters}", flush=True)
                opener(tableau_workbook_path=str(temporary))
                opened = True
                if wait_seconds:
                    tableau_source.desktop_wait(wait_seconds)
                text = capture_with_reopen(
                    capture=capture,
                    opener=opener,
                    closer=closer,
                    tab=tab,
                    workbook=temporary,
                    wait_seconds=wait_seconds,
                    label=f"SAC {basis}: {source.name}",
                )
                (raw / f"{sequence:03d}_SAC_{basis}_{source.stem}.txt").write_text(text, encoding="utf-8")
                rows = (
                    parse_month_columns(text, basis, closed_period)
                    if months_as_columns
                    else parse_capture(text, basis, closed_period)
                )
                append_crosstab(
                    audit,
                    [{k: v for k, v in r.items() if not k.startswith("_")} for r in rows],
                    source=source,
                    tab=tab,
                    company="ALIV",
                    area=AREA,
                    basis=basis,
                    sequence=sequence,
                    filters=filters,
                )
                only = WORKBOOK_CODES.get(source.name)
                codes = code_totals(rows, company="ALIV" if only else None, only=only)
                if not codes and not only:
                    raise ValueError(f"{source.name} capture shows no GL Sub Segment codes.")
                values[basis][source.name] = codes
                extra = unmapped_codes(codes)
                if extra:
                    notes[basis].append(
                        f"{source.name}: sub codes not in the SAC mapping: {', '.join(extra)}"
                    )
                print(f"SAC {basis}: {source.name} = {line_values(codes)}", flush=True)
            except Exception as exc:
                values[basis][source.name] = None
                notes[basis].append(f"{source.name}: {_capture_note(exc)}")
                print(f"SAC {basis}: {source.name} failed: {exc}", flush=True)
            finally:
                if opened:
                    try:
                        closer(tableau_workbook_path=str(temporary))
                    except Exception as close_exc:
                        print(f"SAC: close warning: {close_exc}", flush=True)
                if temporary is not None:
                    try:
                        temporary.unlink()
                    except OSError:
                        pass
    compared = {}
    for index, basis in enumerate(("MONTH", "YTD")):
        group = line_values(values[basis].get(consolidated.name))
        parts = [values[basis].get(name) for name in INDIVIDUAL_WORKBOOKS]
        individual = None
        if None not in parts:

            def pooled(names):
                merged: dict = {}
                for name in names:
                    for code, value in values[basis][name].items():
                        merged[code] = merged.get(code, 0.0) + value
                return line_values(merged)

            sac_part = pooled(INDIVIDUAL_SOURCES[SAC_LINE])[SAC_LINE]
            handset_part = pooled(INDIVIDUAL_SOURCES[HANDSET_LINE])[HANDSET_LINE]
            individual = {
                SAC_LINE: sac_part,
                HANDSET_LINE: handset_part,
                NET_LINE: sac_part - handset_part,
            }
        compared[basis] = {}
        for line in SAC_LINES:
            fs = statement[line]
            item = compare(
                None if fs is None else round_000(fs[index]),
                None if group is None else round_000(group[line] / 1000),
                None if individual is None else round_000(individual[line] / 1000),
                line,
            )
            compared[basis][line] = item
        if notes[basis]:
            net = compared[basis][NET_LINE]
            net["note"] = "; ".join(filter(None, [net["note"]] + notes[basis]))
    forecast_start, forecast_type = revenue_forecast_settings(closed_period, tableau_settings)
    report = folder / f"SAC_Actuals_Validation_{tag}.xlsx"
    write_report(report, compared, closed_period, forecast_type, forecast_start)
    statuses = {item["status"] for b in compared for item in compared[b].values()}
    status = (
        "REVIEW REQUIRED" if "REVIEW REQUIRED" in statuses
        else "PENDING" if "PENDING" in statuses
        else "PASS"
    )
    log = Path(output_paths["logs"]) / f"SAC_Validation_{tag}_{datetime.now():%Y%m%d_%H%M%S}.log"
    log.parent.mkdir(parents=True, exist_ok=True)
    log.write_text(
        "\n".join(
            [f"SAC actuals: {tag}", f"Overall: {status}", f"Report: {report}", f"Crosstabs: {audit}"]
            + [f"{b}: {n}" for b in notes for n in notes[b]]
        ),
        encoding="utf-8",
    )
    print(f"SAC: report saved: {report}", flush=True)
    return {
        "area": AREA,
        "overall_status": status,
        "validation_workbook": str(report),
        "final_report": str(report),
        "raw_tableau_workbook": str(audit),
        "log_file": str(log),
        "forecast_start": forecast_start,
        "forecast_type": forecast_type,
        "filters_used": filters_used,
        "values": values,
        "companies": compared,
    }
