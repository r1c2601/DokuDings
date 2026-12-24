from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, ttk

from db_core import APP_NAME

FOOTER_TEXT = "Designed by 🔨"


def add_footer(parent: tk.Widget) -> ttk.Frame:
    bar = ttk.Frame(parent)
    bar.pack(side=tk.BOTTOM, fill=tk.X, padx=8, pady=(2, 6))
    ttk.Separator(bar, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 4))
    ttk.Label(bar, text=FOOTER_TEXT, foreground="#555555").pack(side=tk.RIGHT)
    return bar


def confirm_disconnect_db(parent: tk.Misc, db_name: str) -> bool:
    return messagebox.askyesno(
        "Datenbank trennen",
        f"Möchtest du die Verbindung zu „{db_name}“ wirklich trennen?",
        parent=parent,
    )
