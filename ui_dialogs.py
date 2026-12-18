from __future__ import annotations

import tkinter as tk
from tkinter import ttk, messagebox

FOOTER_TEXT = "Designed by 🔨"


def add_footer(parent: tk.Widget) -> ttk.Frame:
    """Einheitliche Fußzeile analog CopyDings."""
    bar = ttk.Frame(parent)
    bar.pack(side=tk.BOTTOM, fill=tk.X, padx=8, pady=(2, 6))
    ttk.Separator(bar, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 4))
    ttk.Label(bar, text=FOOTER_TEXT, foreground="#555555").pack(side=tk.RIGHT)
    return bar


def confirm_unsaved_changes(parent: tk.Misc, action_label: str = "Fortfahren") -> str:
    """
    Sachlicher Standard-Sicherheitsdialog ohne Stoppschild/Audio.
    Rückgabe: 'save' | 'discard' | 'cancel'
    """
    result = {"choice": "cancel"}

    dlg = tk.Toplevel(parent)
    dlg.title("Sicherheitsabfrage – Ungespeicherte Änderungen")
    dlg.transient(parent)
    dlg.grab_set()
    dlg.resizable(False, False)

    frame = ttk.Frame(dlg, padding=16)
    frame.pack(fill=tk.BOTH, expand=True)

    msg = (
        f"Es liegen ungespeicherte Änderungen vor.\n\n"
        f"Wie möchtest du vor „{action_label}“ verfahren?"
    )
    ttk.Label(frame, text=msg, justify=tk.LEFT, wraplength=380).pack(anchor=tk.W, pady=(0, 14))

    btns = ttk.Frame(frame)
    btns.pack(fill=tk.X)

    def choose(val: str) -> None:
        result["choice"] = val
        dlg.destroy()

    ttk.Button(btns, text="Speichern & weiter", command=lambda: choose("save")).pack(
        side=tk.LEFT, padx=(0, 6)
    )
    ttk.Button(btns, text="Verwerfen", command=lambda: choose("discard")).pack(
        side=tk.LEFT, padx=(0, 6)
    )
    ttk.Button(btns, text="Abbrechen", command=lambda: choose("cancel")).pack(side=tk.RIGHT)

    dlg.protocol("WM_DELETE_WINDOW", lambda: choose("cancel"))
    dlg.wait_window()
    return result["choice"]


def confirm_disconnect_db(parent: tk.Misc, db_name: str) -> bool:
    """Standard-Sicherheitsdialog vor dem Trennen einer Datenbank."""
    return messagebox.askyesno(
        "Datenbank trennen",
        f"Möchtest du die Verbindung zu „{db_name}“ wirklich trennen?",
        parent=parent,
    )