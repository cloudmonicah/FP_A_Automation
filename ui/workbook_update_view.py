"""Update Tableau workbooks' Forecast Start / Forecast Type, and publish them if asked.

One workbook picked by hand, or several picked by forecast category (OPEX,
Direct Cost, Revenue, Other) and updated one by one. The .twb file is changed in place
without opening Tableau Desktop; publishing overwrites the workbook already on
Tableau Server, in its current project and with its current name.
"""
from __future__ import annotations

import logging
import threading
from datetime import date, datetime
from pathlib import Path
from tkinter import filedialog, messagebox

import ttkbootstrap as tb

from shared.friendly_errors import PlainLanguageError, explain
from ui.common import confirm_close_tableau, get_attention, tableau_sign_in

log = logging.getLogger(__name__)

DEFAULT_WORKBOOK_FOLDER = Path("E:/Workbooks")


def parse_forecast_start(text: str) -> date:
    text = str(text or "").strip()
    for pattern in ("%m/%d/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, pattern).date()
        except ValueError:
            pass
    raise PlainLanguageError(
        f'Forecast Start "{text}" is not a date. Type it as MM/DD/YYYY, for example 11/01/2026.'
    )


def default_forecast_start(today: date | None = None) -> date:
    """The 1st of the current month."""
    today = today or date.today()
    return date(today.year, today.month, 1)


def describe_period(period: dict) -> str:
    starts = ", ".join(f"{d:%m/%d/%Y}" for d in period.get("forecast_start") or []) or "none found"
    types = ", ".join(period.get("forecast_types") or []) or "none found"
    return f"Forecast Start: {starts}     Forecast Type: {types}"


class WorkbookUpdateView(tb.Frame):
    def __init__(self, parent) -> None:
        super().__init__(parent)
        self._busy = False
        self._build_variables()
        self._build_workspace()

    # =========================================================
    # LAYOUT
    # =========================================================

    def _build_variables(self) -> None:
        from automations.forecast.period_filters import previous_forecast_type

        start = default_forecast_start()
        self.workbook_var = tb.StringVar()
        self.current_var = tb.StringVar(value="Select a workbook to see its current settings.")
        self.forecast_start_var = tb.StringVar(value=f"{start:%m/%d/%Y}")
        self.forecast_type_var = tb.StringVar(value=previous_forecast_type(start))
        self.publish_var = tb.BooleanVar(value=False)
        self.server_link_var = tb.StringVar(value="")
        self.server_project_var = tb.StringVar(value="")
        self.server_name_var = tb.StringVar(value="")
        self.create_new_var = tb.BooleanVar(value=False)
        self.show_tabs_var = tb.BooleanVar(value=False)
        self.mode_var = tb.StringVar(value="one")
        self.category_vars = {}
        self.workbook_check_vars = {}
        self.status_var = tb.StringVar(value="Ready")
        self.result_var = tb.StringVar(value="")

    def _build_workspace(self) -> None:
        title = tb.Frame(self)
        title.pack(fill="x", pady=(0, 14))
        tb.Label(title, text="Update Workbook Filters", font=("Segoe UI", 22, "bold")).pack(anchor="w")
        tb.Label(
            title,
            text=(
                "Set Forecast Start and Forecast Type in Tableau workbooks, save them, and publish "
                "them to Tableau Server if you choose: one workbook, or several by category."
            ),
            font=("Segoe UI", 10),
            bootstyle="secondary",
        ).pack(anchor="w", pady=(3, 0))

        mode = tb.Frame(self)
        mode.pack(fill="x", pady=(0, 10))
        tb.Radiobutton(
            mode, text="One workbook", value="one", variable=self.mode_var,
            bootstyle="toolbutton", command=self._mode_changed,
        ).pack(side="left")
        tb.Radiobutton(
            mode, text="Several workbooks (by category)", value="many", variable=self.mode_var,
            bootstyle="toolbutton", command=self._mode_changed,
        ).pack(side="left", padx=(6, 0))

        self.body = tb.Frame(self)
        self.body.pack(fill="x")
        card = tb.Labelframe(self.body, text="Workbook", padding=16)
        self.single_card = card
        card.pack(fill="x", pady=(0, 12))
        card.columnconfigure(1, weight=1)
        tb.Label(card, text="Tableau workbook (.twb)").grid(row=0, column=0, sticky="w")
        tb.Entry(card, textvariable=self.workbook_var).grid(row=0, column=1, sticky="ew", padx=8)
        tb.Button(card, text="Browse", bootstyle="secondary-outline", command=self._browse).grid(
            row=0, column=2
        )
        tb.Label(card, text="Now in the file").grid(row=1, column=0, sticky="w", pady=(10, 0))
        tb.Label(card, textvariable=self.current_var, bootstyle="info").grid(
            row=1, column=1, columnspan=2, sticky="w", padx=8, pady=(10, 0)
        )
        tb.Label(card, text="On Tableau Server").grid(row=2, column=0, sticky="w", pady=(6, 0))
        tb.Label(card, textvariable=self.server_link_var, bootstyle="info").grid(
            row=2, column=1, columnspan=2, sticky="w", padx=8, pady=(6, 0)
        )
        # Only needed when the file has no server ID, or its ID is out of date.
        target = tb.Frame(card)
        target.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        tb.Label(target, text="Replace on server (optional): project").pack(side="left")
        tb.Entry(target, textvariable=self.server_project_var, width=30).pack(side="left", padx=(6, 12))
        tb.Label(target, text="workbook name").pack(side="left")
        tb.Entry(target, textvariable=self.server_name_var, width=34).pack(side="left", padx=(6, 12))
        tb.Checkbutton(
            target, text="publish as new if it isn't there", variable=self.create_new_var,
        ).pack(side="left")
        tb.Label(
            card,
            text=(
                "Leave project and name blank to replace the server workbook the file already "
                "points to. Fill them in when the file isn't on the server yet or points to a "
                "workbook that was renamed; the file then remembers it."
            ),
            font=("Segoe UI", 9), bootstyle="secondary", wraplength=820, justify="left",
        ).grid(row=4, column=0, columnspan=3, sticky="w", pady=(4, 0))
        self.multi_card = self._build_multi_card(self.body)
        settings = tb.Labelframe(self, text="New settings", padding=16)
        settings.pack(fill="x", pady=(0, 12))
        tb.Label(settings, text="Forecast Start (MM/DD/YYYY)").grid(row=0, column=0, sticky="w")
        start_entry = tb.Entry(settings, textvariable=self.forecast_start_var, width=16)
        start_entry.grid(row=0, column=1, sticky="w", padx=8)
        start_entry.bind("<FocusOut>", self._suggest_type)
        start_entry.bind("<Return>", self._suggest_type)
        tb.Label(settings, text="Forecast Type").grid(row=0, column=2, sticky="w", padx=(18, 0))
        tb.Entry(settings, textvariable=self.forecast_type_var, width=26).grid(
            row=0, column=3, sticky="w", padx=8
        )
        tb.Label(
            settings,
            text="Forecast Type fills in from Forecast Start (the month before it); you can change it.",
            font=("Segoe UI", 9),
            bootstyle="secondary",
        ).grid(row=1, column=0, columnspan=4, sticky="w", pady=(6, 0))
        tb.Checkbutton(
            settings,
            text="Publish to Tableau Server after saving (overwrites the workbook on the server)",
            variable=self.publish_var,
            bootstyle="round-toggle",
        ).grid(row=2, column=0, columnspan=4, sticky="w", pady=(12, 0))
        tb.Checkbutton(
            settings,
            text="Show every sheet as a tab on the server (\"Show sheets as tabs\")",
            variable=self.show_tabs_var,
        ).grid(row=3, column=0, columnspan=4, sticky="w", pady=(6, 0))

        actions = tb.Frame(self)
        actions.pack(fill="x", pady=(0, 12))
        self.update_button = tb.Button(
            actions, text="Update Workbook", bootstyle="success", command=self._start_update
        )
        self.update_button.pack(side="left")
        tb.Label(actions, textvariable=self.status_var, font=("Segoe UI", 10, "bold")).pack(
            side="left", padx=14
        )
        self.result_label = tb.Label(self, textvariable=self.result_var, justify="left", wraplength=820)
        self.result_label.pack(anchor="w")
        self.results_table = tb.Treeview(
            self, columns=("workbook", "status", "note"), show="headings", height=8
        )
        for column, text, width in (
            ("workbook", "Workbook", 300), ("status", "Status", 100), ("note", "Note", 520),
        ):
            self.results_table.heading(column, text=text, anchor="w")
            self.results_table.column(column, width=width, anchor="w")

    def _build_multi_card(self, parent):
        from ttkbootstrap.scrolled import ScrolledFrame

        from automations.forecast.publish_service import WORKBOOK_FOLDERS

        card = tb.Labelframe(parent, text="Workbooks by category", padding=16)
        row = tb.Frame(card)
        row.pack(fill="x")
        tb.Label(row, text="Categories").pack(side="left", anchor="n", padx=(0, 10))
        boxes = tb.Frame(row)
        boxes.pack(side="left")
        for index, category in enumerate(WORKBOOK_FOLDERS):
            var = tb.BooleanVar(value=False)
            self.category_vars[category] = var
            tb.Checkbutton(
                boxes, text=category, variable=var, command=self._refresh_workbook_list,
            ).grid(row=index // 4, column=index % 4, sticky="w", padx=(0, 12), pady=2)
        tb.Button(
            row, text="Tick all", bootstyle="link", command=lambda: self._tick_all(True)
        ).pack(side="right")
        tb.Button(
            row, text="Untick all", bootstyle="link", command=lambda: self._tick_all(False)
        ).pack(side="right")
        self.workbook_list = ScrolledFrame(card, height=220, autohide=True)
        self.workbook_list.pack(fill="x", pady=(10, 0))
        self.workbook_count_var = tb.StringVar(value="Tick one or more categories.")
        tb.Label(card, textvariable=self.workbook_count_var, bootstyle="secondary").pack(
            anchor="w", pady=(6, 0)
        )
        return card

    def _refresh_workbook_list(self) -> None:
        from automations.forecast.publish_service import category_workbooks

        for child in self.workbook_list.winfo_children():
            child.destroy()
        chosen = [c for c, v in self.category_vars.items() if v.get()]
        previous = {k: v.get() for k, v in self.workbook_check_vars.items()}
        self.workbook_check_vars = {}
        for category, paths in category_workbooks(chosen).items():
            tb.Label(
                self.workbook_list, text=category, font=("Segoe UI", 10, "bold")
            ).pack(anchor="w", pady=(6, 2))
            if not paths:
                tb.Label(
                    self.workbook_list, text="No .twb files found in this folder.", bootstyle="secondary"
                ).pack(anchor="w", padx=(14, 0))
            for path in paths:
                key = str(path)
                var = tb.BooleanVar(value=previous.get(key, True))
                self.workbook_check_vars[key] = var
                text = path.name if path.is_file() else f"{path.name}  (not found)"
                tb.Checkbutton(
                    self.workbook_list, text=text, variable=var, command=self._count_workbooks,
                ).pack(anchor="w", padx=(14, 0))
        self._count_workbooks()

    def _tick_all(self, value: bool) -> None:
        for var in self.workbook_check_vars.values():
            var.set(value)
        self._count_workbooks()

    def _selected_workbooks(self) -> list[Path]:
        return [Path(k) for k, v in self.workbook_check_vars.items() if v.get()]

    def _count_workbooks(self) -> None:
        count = len(self._selected_workbooks())
        self.workbook_count_var.set(
            f"{count} workbook(s) selected." if self.workbook_check_vars else "Tick one or more categories."
        )

    def _mode_changed(self) -> None:
        many = self.mode_var.get() == "many"
        if many:
            self.single_card.pack_forget()
            self.multi_card.pack(fill="x", pady=(0, 12))
            self.update_button.configure(text="Update Selected Workbooks")
        else:
            self.multi_card.pack_forget()
            self.single_card.pack(fill="x", pady=(0, 12))
            self.update_button.configure(text="Update Workbook")
            self.results_table.pack_forget()
        self.result_var.set("")

    # =========================================================
    # INPUTS
    # =========================================================

    def _browse(self) -> None:
        current = Path(self.workbook_var.get().strip() or ".")
        folder = current.parent if current.suffix else DEFAULT_WORKBOOK_FOLDER
        chosen = filedialog.askopenfilename(
            parent=self.winfo_toplevel(),
            title="Select the Tableau workbook to update",
            initialdir=str(folder) if folder.exists() else None,
            filetypes=[("Tableau workbook", "*.twb")],
        )
        if chosen:
            self.workbook_var.set(str(Path(chosen)))
            self._show_current()

    def _show_current(self) -> None:
        from automations.forecast.publish_service import read_workbook_period, server_details

        try:
            details = server_details(self.workbook_var.get().strip())
            self.server_link_var.set(f'linked (server ID "{details["content_url"]}")')
        except Exception:
            self.server_link_var.set(
                "not linked - fill in the project and name below to publish it"
            )

        try:
            self.current_var.set(describe_period(read_workbook_period(self.workbook_var.get().strip())))
        except Exception as exc:
            log.exception("Could not read workbook period")
            self.current_var.set(f"Could not read the file: {explain(exc)}")

    def _suggest_type(self, _event=None) -> None:
        from automations.forecast.period_filters import previous_forecast_type

        try:
            self.forecast_type_var.set(previous_forecast_type(parse_forecast_start(self.forecast_start_var.get())))
        except PlainLanguageError:
            pass

    # =========================================================
    # RUN
    # =========================================================

    def _start_update(self) -> None:
        if self._busy:
            return
        if self.mode_var.get() == "many":
            self._start_many()
            return
        top = self.winfo_toplevel()
        path = Path(self.workbook_var.get().strip())
        if not path.is_file() or path.suffix.lower() != ".twb":
            messagebox.showerror("Update Workbook", "Select a Tableau .twb workbook first.", parent=top)
            return
        try:
            forecast_start = parse_forecast_start(self.forecast_start_var.get())
        except PlainLanguageError as exc:
            messagebox.showerror("Update Workbook", str(exc), parent=top)
            return
        forecast_type = self.forecast_type_var.get().strip()
        publish = bool(self.publish_var.get())
        project = self.server_project_var.get().strip()
        name = self.server_name_var.get().strip()
        if publish and bool(project) != bool(name):
            messagebox.showerror(
                "Update Workbook", "Fill in both the server project and workbook name, or neither.",
                parent=top,
            )
            return
        where = ""
        if publish and project:
            where = (f'\nOn the server: "{name}" in project "{project}"'
                     + (" (published as new if it isn't there)" if self.create_new_var.get() else "")
                     + "\n")
        if publish and self.show_tabs_var.get():
            where += 'Every sheet will show as a tab on the server.\n'
        question = (
            f"{path.name}\n{where}\n"
            f"Forecast Start: {forecast_start:%m/%d/%Y}\n"
            f"Forecast Type: {forecast_type}\n\n"
            "The workbook file will be saved with these settings"
            + (" and then published to Tableau Server, replacing the version there." if publish else ".")
            + "\n\nContinue?"
        )
        if not messagebox.askyesno("Update Workbook", question, parent=top):
            return
        credentials = {}
        if publish:
            credentials = tableau_sign_in(self, "Sign in, save and publish")
            if credentials is None:
                return
        if not confirm_close_tableau(self):
            return
        self._busy = True
        self.update_button.configure(state="disabled")
        self.status_var.set("Publishing..." if publish else "Saving...")
        self.result_var.set("")
        inputs = {
            "path": path,
            "forecast_start": forecast_start,
            "forecast_type": forecast_type,
            "publish": publish,
            "server_project": project or None,
            "server_name": name or None,
            "create_if_missing": bool(self.create_new_var.get()),
            "show_all_tabs": bool(self.show_tabs_var.get()),
            **credentials,
        }
        threading.Thread(target=self._run_update, args=(inputs,), daemon=True).start()

    def _start_many(self) -> None:
        top = self.winfo_toplevel()
        paths = self._selected_workbooks()
        if not paths:
            messagebox.showerror("Update Workbooks", "Tick at least one workbook.", parent=top)
            return
        try:
            forecast_start = parse_forecast_start(self.forecast_start_var.get())
        except PlainLanguageError as exc:
            messagebox.showerror("Update Workbooks", str(exc), parent=top)
            return
        forecast_type = self.forecast_type_var.get().strip()
        publish = bool(self.publish_var.get())
        names = "\n".join(f"  - {p.name}" for p in paths[:15])
        if len(paths) > 15:
            names += f"\n  ... and {len(paths) - 15} more"
        question = (
            f"{len(paths)} workbook(s):\n{names}\n\n"
            f"Forecast Start: {forecast_start:%m/%d/%Y}\nForecast Type: {forecast_type}\n\n"
            "Each workbook file will be saved with these settings"
            + (" and then published to Tableau Server, replacing the version there." if publish else ".")
            + "\n\nContinue?"
        )
        if not messagebox.askyesno("Update Workbooks", question, parent=top):
            return
        credentials = {}
        if publish:
            credentials = tableau_sign_in(self, "Sign in, save and publish")
            if credentials is None:
                return
        if not confirm_close_tableau(self):
            return
        self._busy = True
        self.update_button.configure(state="disabled")
        self.status_var.set(f"Updating 0 of {len(paths)}...")
        self.result_var.set("")
        for item in self.results_table.get_children():
            self.results_table.delete(item)
        self.results_table.pack(fill="x", pady=(8, 0))
        inputs = {
            "forecast_start": forecast_start,
            "forecast_type": forecast_type,
            "publish": publish,
            **credentials,
        }
        threading.Thread(target=self._run_many, args=(paths, inputs), daemon=True).start()

    def _run_many(self, paths, inputs: dict) -> None:
        from automations.forecast.publish_service import update_many_workbooks
        from shared.logging_setup import log_dir

        def progress(index, total, name):
            self.after(0, lambda: self.status_var.set(f"Updating {index} of {total}: {name}"))

        try:
            result = update_many_workbooks(
                paths, log_folder=log_dir() / "Workbook Updates", progress=progress, **inputs
            )
            self.after(0, lambda r=result: self._many_complete(r))
        except Exception as exc:
            log.exception("Workbook update failed")
            self.after(0, lambda e=exc: self._update_failed(e))

    def _many_complete(self, result: dict) -> None:
        self._busy = False
        self.update_button.configure(state="normal")
        parts = []
        if result["published"]:
            parts.append(f"{result['published']} published")
        if result["saved"]:
            parts.append(f"{result['saved']} saved")
        if result["failed"]:
            parts.append(f"{result['failed']} failed")
        self.status_var.set(", ".join(parts) or "Nothing updated")
        for item in result["results"]:
            self.results_table.insert(
                "", "end", values=(item["workbook"], item["status"], item["note"])
            )
        if result.get("log_file"):
            self.result_var.set(f"Log: {result['log_file']}")
        get_attention(self, success=not result["failed"])
        failures = [item for item in result["results"] if item["status"] == "FAILED"]
        if failures:
            messagebox.showwarning(
                "Update Workbooks",
                f"{len(failures)} workbook(s) need attention:\n\n"
                + "\n\n".join(f"{item['workbook']}\n    {item['note']}" for item in failures[:12])
                + (f"\n\n... and {len(failures) - 12} more (see the table and log)."
                   if len(failures) > 12 else ""),
                parent=self.winfo_toplevel(),
            )

    def _run_update(self, inputs: dict) -> None:
        from automations.forecast.publish_service import update_one_workbook
        from shared.logging_setup import log_dir

        path = inputs.pop("path")
        try:
            result = update_one_workbook(path, log_folder=log_dir() / "Workbook Updates", **inputs)
            self.after(0, lambda r=result: self._update_complete(r))
        except Exception as exc:
            log.exception("Workbook update failed")
            self.after(0, lambda e=exc: self._update_failed(e))

    def _update_complete(self, result: dict) -> None:
        self._busy = False
        self.update_button.configure(state="normal")
        self.status_var.set("Published" if result["published"] else "Saved")
        lines = [
            f"{result['workbook']} saved.",
            f"Before:  {describe_period(result['before'])}",
            f"After:   Forecast Start: {datetime.strptime(result['forecast_start'], '#%Y-%m-%d#'):%m/%d/%Y}"
            f"     Forecast Type: {result['forecast_type']}",
        ] + result.get("notes", [])
        if result.get("url"):
            lines.append(result["url"])
        self.result_var.set("\n".join(lines))
        self._show_current()
        get_attention(self, success=True)

    def _update_failed(self, error: Exception) -> None:
        self._busy = False
        self.update_button.configure(state="normal")
        self.status_var.set("Stopped - see message")
        get_attention(self, success=False)
        messagebox.showerror(
            "Update Workbook",
            f"{explain(error)}\n\nIf publishing failed at sign-in, the workbook file was not changed.",
            parent=self.winfo_toplevel(),
        )
