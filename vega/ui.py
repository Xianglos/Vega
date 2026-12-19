"""English-language Excel messages and the custom Confirm/Cancel dialog."""

from __future__ import annotations

import sys
from typing import Any

from vega.errors import ExcelInteractionError


def _win32_message_box(message: str, title: str, icon: str) -> None:
    """Fallback message box when xlwings cannot display an Excel message."""
    try:
        import ctypes

        icon_flag = {"info": 0x40, "warning": 0x30, "error": 0x10}.get(icon, 0x40)
        # MB_OK | MB_TOPMOST. The text is passed as a Unicode string.
        ctypes.windll.user32.MessageBoxW(0, str(message), str(title), icon_flag | 0x40000)
    except Exception:
        # Last-resort diagnostics for a non-Windows or broken GUI environment.
        print(f"[{title}] {message}", file=sys.stderr)


class ExcelUI:
    """Displays all Vega prompts in English.

    Information, warning and error messages use Excel's native message box
    through xlwings. Confirmation dialogs use Tk's standard library so their
    buttons can carry the exact required labels ``Confirm`` and ``Cancel``.
    """

    def info(self, message: str, title: str = "Vega") -> None:
        """Display an informational message."""
        self._message(message, title, "info")

    def warning(self, message: str, title: str = "Vega") -> None:
        """Display a warning message."""
        self._message(message, title, "warning")

    def error(self, message: str, title: str = "Vega") -> None:
        """Display an error message."""
        self._message(message, title, "error")

    @staticmethod
    def _message(message: str, title: str, icon: str) -> None:
        try:
            import xlwings as xw

            xw.msgbox(str(message), title=str(title), buttons="ok", icon=icon)
            return
        except Exception:
            _win32_message_box(str(message), str(title), icon)

    def confirm(
        self,
        title: str,
        message: str,
        *,
        confirm_label: str = "Confirm",
        cancel_label: str = "Cancel",
    ) -> bool:
        """Show a single modal confirmation dialog; closing it means Cancel."""
        try:
            import tkinter as tk
            from tkinter import scrolledtext, ttk
        except Exception as exc:
            raise ExcelInteractionError(
                "Vega could not display the confirmation dialog because Python's "
                "tkinter module is unavailable. Use the standard Windows Python "
                f"build with Tcl/Tk support. Details: {exc}"
            ) from exc

        root: Any = None
        try:
            root = tk.Tk()
            root.withdraw()
            dialog = tk.Toplevel(root)
            dialog.title(str(title))
            dialog.resizable(False, False)
            try:
                dialog.attributes("-topmost", True)
            except Exception:
                pass

            container = ttk.Frame(dialog, padding=18)
            container.pack(fill="both", expand=True)
            message_text = str(message)
            visible_lines = min(max(message_text.count("\n") + 1, 4), 28)
            message_widget = scrolledtext.ScrolledText(
                container,
                width=104,
                height=visible_lines,
                wrap="word",
                font=("Segoe UI", 9),
                relief="flat",
                borderwidth=0,
                highlightthickness=0,
            )
            message_widget.insert("1.0", message_text)
            message_widget.configure(state="disabled")
            message_widget.pack(fill="both", expand=True)

            button_row = ttk.Frame(container)
            button_row.pack(fill="x", pady=(16, 0))
            outcome = {"confirmed": False}

            def approve() -> None:
                outcome["confirmed"] = True
                dialog.destroy()

            def reject() -> None:
                outcome["confirmed"] = False
                dialog.destroy()

            confirm_button = ttk.Button(
                button_row, text=str(confirm_label), command=approve
            )
            cancel_button = ttk.Button(
                button_row, text=str(cancel_label), command=reject
            )
            cancel_button.pack(side="right")
            confirm_button.pack(side="right", padx=(0, 10))

            dialog.protocol("WM_DELETE_WINDOW", reject)
            dialog.bind("<Escape>", lambda _event: reject())
            dialog.update_idletasks()
            width = max(dialog.winfo_reqwidth(), 420)
            height = dialog.winfo_reqheight()
            x = max(0, (dialog.winfo_screenwidth() - width) // 2)
            y = max(0, (dialog.winfo_screenheight() - height) // 2)
            dialog.geometry(f"+{x}+{y}")
            dialog.deiconify()
            dialog.update()
            dialog.lift()
            try:
                dialog.focus_force()
            except Exception:
                pass
            # A destructive action should not be committed by an accidental
            # Enter key: focus starts on Cancel and Escape also cancels.
            cancel_button.focus_set()
            dialog.grab_set()
            root.wait_window(dialog)
            return bool(outcome["confirmed"])
        except ExcelInteractionError:
            raise
        except Exception as exc:
            raise ExcelInteractionError(
                f"Vega could not display the confirmation dialog: {exc}"
            ) from exc
        finally:
            if root is not None:
                try:
                    root.destroy()
                except Exception:
                    pass
