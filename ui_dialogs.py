from __future__ import annotations

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from db_core import (
    APP_NAME,
    enable_portable_mode,
    get_app_root,
    is_dir_writable,
    save_bootstrap,
)

FOOTER_TEXT = "Designed by 🔨"


def add_footer(parent: tk.Widget) -> ttk.Frame:
    """Einheitliche Fußzeile analog CopyDings."""
    bar = ttk.Frame(parent)
    bar.pack(side=tk.BOTTOM, fill=tk.X, padx=8, pady=(2, 6))
    ttk.Separator(bar, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 4))
    ttk.Label(bar, text=FOOTER_TEXT, foreground="#555555").pack(side=tk.RIGHT)
    return bar


def confirm_unsaved_changes(parent: tk.Misc, action_label: str = "Fortfahren") -> str:
    result = {"choice": "cancel"}

    dlg = tk.Toplevel(parent)
    dlg.title("Sicherheitsabfrage – Ungespeicherte Änderungen")
    dlg.transient(parent)
    dlg.grab_set()
    dlg.resizable(False, False)

    frame = ttk.Frame(dlg, padding=16)
    frame.pack(fill=tk.BOTH, expand=True)

    msg = f"Es liegen ungespeicherte Änderungen vor.\n\nWie möchtest du vor „{action_label}“ verfahren?"
    ttk.Label(frame, text=msg, justify=tk.LEFT, wraplength=380).pack(anchor=tk.W, pady=(0, 14))

    btns = ttk.Frame(frame)
    btns.pack(fill=tk.X)

    def choose(val: str) -> None:
        result["choice"] = val
        dlg.destroy()

    ttk.Button(btns, text="Speichern & weiter", command=lambda: choose("save")).pack(side=tk.LEFT, padx=(0, 6))
    ttk.Button(btns, text="Verwerfen", command=lambda: choose("discard")).pack(side=tk.LEFT, padx=(0, 6))
    ttk.Button(btns, text="Abbrechen", command=lambda: choose("cancel")).pack(side=tk.RIGHT)

    dlg.protocol("WM_DELETE_WINDOW", lambda: choose("cancel"))
    dlg.wait_window()
    return result["choice"]


def confirm_disconnect_db(parent: tk.Misc, db_name: str) -> bool:
    return messagebox.askyesno(
        "Datenbank trennen",
        f"Möchtest du die Verbindung zu „{db_name}“ wirklich trennen?",
        parent=parent,
    )


def run_first_start_wizard(parent: tk.Tk) -> bool:
    """
    Selbsterklärender Erststart-Dialog ohne Fachbegriffe:
    - Standard (empfohlen – für diesen PC / Team)
    - Eigenständiger Ordner (USB-Stick / Alles an einem Ort)
    """
    app_root = get_app_root()
    app_writable = is_dir_writable(app_root)
    result = {"ok": False}

    dlg = tk.Toplevel(parent)
    dlg.title(f"Willkommen bei {APP_NAME} – Ersteinrichtung")
    dlg.transient(parent)
    dlg.grab_set()
    dlg.geometry("560x380")
    dlg.resizable(False, False)

    frm = ttk.Frame(dlg, padding=16)
    frm.pack(fill=tk.BOTH, expand=True)

    ttk.Label(
        frm,
        text="Wo soll DokuDings deine Einstellungen speichern?",
        font=("Segoe UI", 11, "bold"),
    ).pack(anchor=tk.W, pady=(0, 4))
    ttk.Label(
        frm,
        text="Du kannst deine Team-Datenbank (data.db) jederzeit später oder unten direkt verbinden.",
        foreground="#555555",
    ).pack(anchor=tk.W, pady=(0, 12))

    mode_var = tk.StringVar(value="standard")

    box_std = ttk.LabelFrame(frm, text=" Empfohlen ", padding=10)
    box_std.pack(fill=tk.X, pady=(0, 8))
    ttk.Radiobutton(
        box_std,
        text="Standard (für diesen PC / Team)",
        variable=mode_var,
        value="standard",
    ).pack(anchor=tk.W)
    ttk.Label(
        box_std,
        text="Persönliche Einstellungen & Logs liegen sicher in deinem Windows-Benutzerprofil.\n"
        "Funktioniert auch dann, wenn das Programm in einem geschützten Ordner liegt.",
        foreground="#444444",
    ).pack(anchor=tk.W, padx=(22, 0), pady=(2, 0))

    box_port = ttk.LabelFrame(frm, text=" Mobil / USB-Stick ", padding=10)
    box_port.pack(fill=tk.X, pady=(0, 10))
    rb_port = ttk.Radiobutton(
        box_port,
        text="Eigenständiger Ordner (alles an einem Ort)",
        variable=mode_var,
        value="portable",
        state=tk.NORMAL if app_writable else tk.DISABLED,
    )
    rb_port.pack(anchor=tk.W)
    port_desc = (
        "Alle Daten & Einstellungen bleiben direkt im Programmordner.\n"
        "Ideal für USB-Stick oder Einzel-Nutzung ohne Spuren auf dem PC."
        if app_writable
        else "Nicht verfügbar: Der Programmordner ist schreibgeschützt (z. B. C:\\Programme)."
    )
    ttk.Label(box_port, text=port_desc, foreground="#444444" if app_writable else "#aa3300").pack(
        anchor=tk.W, padx=(22, 0), pady=(2, 0)
    )

    data_db_var = tk.StringVar()
    db_row = ttk.Frame(frm)
    db_row.pack(fill=tk.X, pady=(4, 12))
    ttk.Label(db_row, text="Optional – vorhandene data.db:").pack(side=tk.LEFT, padx=(0, 6))
    ttk.Entry(db_row, textvariable=data_db_var).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))

    def pick_db() -> None:
        p = filedialog.askopenfilename(
            parent=dlg,
            title="Vorhandene data.db wählen (optional)",
            filetypes=[("SQLite Datenbank", "*.db"), ("Alle Dateien", "*.*")],
        )
        if p:
            data_db_var.set(p)

    ttk.Button(db_row, text="Wählen…", command=pick_db).pack(side=tk.RIGHT)

    btns = ttk.Frame(frm)
    btns.pack(fill=tk.X, side=tk.BOTTOM)

    def confirm() -> None:
        chosen_mode = mode_var.get()
        if chosen_mode == "portable" and app_writable:
            enable_portable_mode(app_root)
        cfg = {
            "mode": chosen_mode,
            "data_db_readonly": True,
        }
        db_val = data_db_var.get().strip()
        if db_val and Path(db_val).exists():
            cfg["data_db_path"] = db_val
        save_bootstrap(cfg)
        result["ok"] = True
        dlg.destroy()

    ttk.Button(btns, text="Abbrechen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
    ttk.Button(btns, text="Weiter starten", command=confirm).pack(side=tk.RIGHT)

    dlg.protocol("WM_DELETE_WINDOW", dlg.destroy)
    dlg.wait_window()
    return result["ok"]
