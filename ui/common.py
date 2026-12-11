"""Small helpers shared by the app's pages."""

from __future__ import annotations

import logging
import os
import sys
from pathlib import Path
from tkinter import messagebox

log = logging.getLogger(__name__)


def confirm_close_tableau(widget) -> bool:
    """Before a run that opens Tableau: save and close any open workbooks.

    Done automatically, with no question. Saving happens here, before the run
    changes any .twb file; saving later would write Tableau's older on-screen
    values over the run's changes. Returns False only if a workbook could not
    be closed (the person is told why).
    """
    try:
        from automations.actuals.tableau_desktop_close_service import (
            close_all_tableau_workbooks,
            list_open_tableau_workbooks,
        )

        if not list_open_tableau_workbooks():
            return True
    except Exception:
        # Not on Windows, or Tableau can't be inspected: nothing to close.
        return True

    top = widget.winfo_toplevel()
    top.configure(cursor="watch")
    top.update_idletasks()
    try:
        result = close_all_tableau_workbooks(save=True)
    finally:
        top.configure(cursor="")
    if result.get("warning"):
        messagebox.showwarning(
            "Tableau",
            "Tableau workbooks are saved and closed before each run, but these are "
            "still open, so the run did not start:\n\n"
            + result["warning"].split(": ", 1)[-1]
            + "\n\nTableau may be waiting for an answer (for example where to save a new "
            "workbook). Save or close them in Tableau, then click the button again.",
            parent=top,
        )
        return False
    return True


def _flash_taskbar(window) -> None:
    """Flash the taskbar button until the window is focused (Windows only)."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        from ctypes import wintypes

        class FLASHWINFO(ctypes.Structure):
            _fields_ = [
                ("cbSize", wintypes.UINT),
                ("hwnd", wintypes.HWND),
                ("dwFlags", wintypes.DWORD),
                ("uCount", wintypes.UINT),
                ("dwTimeout", wintypes.DWORD),
            ]

        hwnd = ctypes.windll.user32.GetParent(window.winfo_id()) or window.winfo_id()
        flash_all, flash_until_focused = 0x3, 0xC
        info = FLASHWINFO(ctypes.sizeof(FLASHWINFO), hwnd, flash_all | flash_until_focused, 0, 0)
        ctypes.windll.user32.FlashWindowEx(ctypes.byref(info))
    except Exception:
        log.debug("Could not flash the taskbar", exc_info=True)


def _play_sound(success: bool) -> None:
    if sys.platform != "win32":
        return
    try:
        import winsound

        winsound.MessageBeep(winsound.MB_ICONASTERISK if success else winsound.MB_ICONHAND)
    except Exception:
        pass


def get_attention(widget, *, success: bool = True):
    """Bring the app to the front, flash its taskbar button and play a sound."""
    window = widget.winfo_toplevel()
    try:
        window.deiconify()
        window.lift()
        window.attributes("-topmost", True)
        window.after(1500, lambda: window.attributes("-topmost", False))
        window.focus_force()
    except Exception:
        pass
    _flash_taskbar(window)
    _play_sound(success)
    return window


def notify_finished(widget, title: str, message: str, *, success: bool = True, open_path=None) -> None:
    """Tell the person a run has finished, even if they switched to another window.

    Brings the app to the front, flashes its taskbar button, plays the Windows
    sound, then shows a dialog. With ``open_path``, offers to open that file.
    """
    window = get_attention(widget, success=success)
    if not success:
        messagebox.showerror(title, message, parent=window)
        return
    if open_path and Path(open_path).exists():
        if messagebox.askyesno(title, f"{message}\n\nOpen the report now?", parent=window):
            try:
                os.startfile(str(open_path))  # type: ignore[attr-defined]
            except Exception as exc:
                messagebox.showerror(title, f"Could not open the report:\n{exc}", parent=window)
    else:
        messagebox.showinfo(title, message, parent=window)


def default_tableau_username() -> str:
    """DOMAIN\\user for this Windows sign-in (Tableau Server uses Active Directory)."""
    import getpass
    import os

    user = os.environ.get("USERNAME") or getpass.getuser()
    domain = os.environ.get("USERDOMAIN", "")
    if domain and domain.upper() != os.environ.get("COMPUTERNAME", "").upper():
        return f"{domain}\\{user}"
    return user


def tableau_sign_in(widget, button_text: str = "Sign in and publish") -> dict | None:
    """Sign-in details for publishing: none needed when this PC has a personal
    access token set up (returns {}); otherwise asks for a user name and password."""
    from automations.forecast.publish_service import token_sign_in

    if token_sign_in():
        return {}
    return ask_tableau_credentials(widget, button_text)


def ask_tableau_credentials(widget, button_text: str = "Sign in and publish") -> dict | None:
    """Ask for a Tableau Server user name and password, for this run only.

    Nothing is saved or logged. Returns {"username", "password"} or None when
    the person cancels."""
    import getpass

    import ttkbootstrap as tb

    top = widget.winfo_toplevel()
    dialog = tb.Toplevel(top)
    dialog.title("Sign in to Tableau Server")
    dialog.transient(top)
    dialog.resizable(False, False)
    frame = tb.Frame(dialog, padding=16)
    frame.pack(fill="both", expand=True)
    tb.Label(
        frame,
        text=(
            "Your own Tableau Server sign-in, as on http://10.160.39.21: user name with "
            "its domain (for example NEWCOMOBILE\\moncloud) and password. The user "
            "name is remembered; the password is used for this publish only and is not saved."
        ),
        wraplength=320,
        justify="left",
    ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))
    from shared import settings

    remembered = str(settings.load().get("tableau_username") or "").strip()
    username = tb.StringVar(value=remembered or default_tableau_username())
    password = tb.StringVar()
    tb.Label(frame, text="User name").grid(row=1, column=0, sticky="w", pady=4)
    tb.Entry(frame, textvariable=username, width=30).grid(row=1, column=1, pady=4)
    tb.Label(frame, text="Password").grid(row=2, column=0, sticky="w", pady=4)
    password_entry = tb.Entry(frame, textvariable=password, show="*", width=30)
    password_entry.grid(row=2, column=1, pady=4)
    answer = {}

    def ok(_event=None):
        if username.get().strip() and password.get():
            answer["username"] = username.get().strip()
            answer["password"] = password.get()
            try:  # remember the user name (never the password) for next time
                settings.save_user_settings({"tableau_username": answer["username"]})
            except OSError:
                pass
            dialog.destroy()

    buttons = tb.Frame(frame)
    buttons.grid(row=3, column=0, columnspan=2, sticky="e", pady=(12, 0))
    tb.Button(buttons, text=button_text, bootstyle="success", command=ok).pack(
        side="left", padx=(0, 6)
    )
    tb.Button(buttons, text="Cancel", bootstyle="secondary-outline", command=dialog.destroy).pack(
        side="left"
    )
    dialog.bind("<Return>", ok)
    dialog.bind("<Escape>", lambda _e: dialog.destroy())
    password_entry.focus_set()
    dialog.grab_set()
    widget.wait_window(dialog)
    return answer or None
