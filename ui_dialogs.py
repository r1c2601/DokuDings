from __future__ import annotations

from datetime import datetime
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from db_core import (
    APP_NAME,
    APP_VERSION,
    init_data_db,
    init_me_db,
    load_bootstrap,
    resolve_default_dirs,
    resolve_me_db_path,
    save_bootstrap,
)

FOOTER_TEXT = "Designed by 🔨"


def add_footer(parent: tk.Widget) -> ttk.Frame:
    bar = ttk.Frame(parent)
    bar.pack(side=tk.BOTTOM, fill=tk.X, padx=8, pady=(2, 6))
    ttk.Separator(bar, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(0, 4))
    ttk.Label(bar, text=FOOTER_TEXT, foreground="#555555").pack(side=tk.RIGHT)
    return bar


def confirm_unsaved_changes(parent: tk.Misc, action_label: str = "Fortfahren") -> str:
    result = {"choice": "cancel"}
    dlg = tk.Toplevel(parent)
    dlg.title(f"{APP_NAME} – Ungespeicherte Änderungen")
    dlg.transient(parent)
    dlg.grab_set()
    dlg.resizable(False, False)

    frame = ttk.Frame(dlg, padding=16)
    frame.pack(fill=tk.BOTH, expand=True)
    msg = (
        f"Es liegen ungespeicherte Änderungen vor.\n\n"
        f"Wie möchtest du vor „{action_label}“ verfahren?"
    )
    ttk.Label(frame, text=msg, justify=tk.LEFT, wraplength=380).pack(
        anchor=tk.W, pady=(0, 14)
    )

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
    ttk.Button(btns, text="Abbrechen", command=lambda: choose("cancel")).pack(
        side=tk.RIGHT
    )
    dlg.protocol("WM_DELETE_WINDOW", lambda: choose("cancel"))
    dlg.wait_window()
    return result["choice"]


def confirm_disconnect_db(parent: tk.Misc, db_name: str) -> bool:
    return messagebox.askyesno(
        "Datenbank trennen",
        f"Möchtest du die Verbindung zu „{db_name}“ wirklich trennen?",
        parent=parent,
    )


def run_first_start_wizard(parent: tk.Misc) -> bool:
    """Ersteinrichtung für me.db, optional data.db und Word-Vorlage."""
    cfg = load_bootstrap()
    default_data_dir, default_images_dir = resolve_default_dirs()
    default_me_db = resolve_me_db_path()

    dlg = tk.Toplevel(parent)
    dlg.title(f"{APP_NAME} {APP_VERSION} – Ersteinrichtung")
    dlg.resizable(False, False)
    dlg.geometry("680x360")
    dlg.deiconify()
    dlg.lift()
    dlg.update_idletasks()
    try:
        dlg.focus_force()
        dlg.grab_set()
    except tk.TclError:
        pass

    result = {"ok": False}

    frm = ttk.Frame(dlg, padding=16)
    frm.pack(fill=tk.BOTH, expand=True)
    frm.columnconfigure(1, weight=1)

    ttk.Label(
        frm,
        text="Willkommen bei DokuDings – bitte Pfade für den ersten Start festlegen:",
        font=("Segoe UI", 10, "bold"),
    ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 12))

    v_me_db = tk.StringVar(value=str(cfg.get("me_db_path") or default_me_db))
    v_data_db = tk.StringVar(value=str(cfg.get("data_db_path") or ""))
    v_tpl = tk.StringVar(value=str(cfg.get("vorlage_path") or ""))
    v_readonly = tk.BooleanVar(value=True)

    def browse_me_db() -> None:
        p = filedialog.asksaveasfilename(
            parent=dlg,
            title="Persönliche Datenbank (me.db) festlegen",
            initialdir=str(Path(v_me_db.get() or default_me_db).parent),
            initialfile=Path(v_me_db.get() or default_me_db).name,
            defaultextension=".db",
            confirmoverwrite=False,
            filetypes=[("SQLite Datenbank", "*.db"), ("Alle Dateien", "*.*")],
        )
        if p:
            v_me_db.set(p)

    def browse_data_db() -> None:
        p = filedialog.askopenfilename(
            parent=dlg,
            title="Gemeinsame Team-Datenbank (data.db) wählen",
            initialdir=str(default_data_dir),
            filetypes=[("SQLite Datenbank", "*.db"), ("Alle Dateien", "*.*")],
        )
        if p:
            v_data_db.set(p)

    def browse_tpl() -> None:
        p = filedialog.askopenfilename(
            parent=dlg,
            title="Word-Vorlage (vorlage.docm) wählen",
            filetypes=[("Word-Vorlage mit Makros", "*.docm"), ("Word-Dokument", "*.docx")],
        )
        if p:
            v_tpl.set(p)

    ttk.Label(frm, text="me.db (lokal):").grid(row=1, column=0, sticky="w", pady=6, padx=(0, 8))
    ttk.Entry(frm, textvariable=v_me_db).grid(row=1, column=1, sticky="ew", pady=6)
    ttk.Button(frm, text="Wählen…", command=browse_me_db).grid(row=1, column=2, padx=(8, 0), pady=6)

    ttk.Label(frm, text="data.db (optional):").grid(row=2, column=0, sticky="w", pady=6, padx=(0, 8))
    ttk.Entry(frm, textvariable=v_data_db).grid(row=2, column=1, sticky="ew", pady=6)
    ttk.Button(frm, text="Wählen…", command=browse_data_db).grid(row=2, column=2, padx=(8, 0), pady=6)

    ttk.Checkbutton(
        frm,
        text="data.db standardmäßig nur lesend (Read-only) öffnen",
        variable=v_readonly,
    ).grid(row=3, column=1, columnspan=2, sticky="w", pady=(0, 8))

    ttk.Label(frm, text="Vorlage (.docm):").grid(row=4, column=0, sticky="w", pady=6, padx=(0, 8))
    ttk.Entry(frm, textvariable=v_tpl).grid(row=4, column=1, sticky="ew", pady=6)
    ttk.Button(frm, text="Wählen…", command=browse_tpl).grid(row=4, column=2, padx=(8, 0), pady=6)

    hint = (
        f"Hinweis zu data.db: Optional für reinen CSV-/Excel-Briefversand & lokale me.db; "
        f"für Stammdaten, Katalog, Rabattgruppen und Preisberechnung erforderlich.\n"
        f"Standard-Ordner: {default_data_dir}\n"
        f"Bilder-Ordner:   {default_images_dir}"
    )
    ttk.Label(frm, text=hint, foreground="#486581", justify=tk.LEFT).grid(
        row=5, column=0, columnspan=3, sticky="w", pady=(12, 0)
    )

    btns = ttk.Frame(frm)
    btns.grid(row=6, column=0, columnspan=3, sticky="e", pady=(20, 0))

    def on_cancel() -> None:
        result["ok"] = False
        dlg.destroy()

    def on_finish() -> None:
        me_path = Path((v_me_db.get() or "").strip() or str(default_me_db))
        data_raw = (v_data_db.get() or "").strip()
        tpl_raw = (v_tpl.get() or "").strip()

        try:
            me_path.parent.mkdir(parents=True, exist_ok=True)
            init_me_db(me_path)
        except Exception as exc:
            messagebox.showerror("Fehler bei me.db", str(exc), parent=dlg)
            return

        data_path: Path | None = None
        if data_raw:
            data_path = Path(data_raw)
            if data_path.exists() and not v_readonly.get():
                try:
                    init_data_db(data_path)
                except Exception as exc:
                    messagebox.showwarning(
                        "data.db Hinweis",
                        f"data.db konnte nicht initialisiert werden (wird ggf. Read-only genutzt):\n{exc}",
                        parent=dlg,
                    )

        updated = dict(cfg)
        updated["me_db_path"] = str(me_path)
        updated["data_db_path"] = str(data_path) if data_path else ""
        updated["data_db_readonly"] = bool(v_readonly.get())
        if tpl_raw:
            updated["vorlage_path"] = tpl_raw
        updated["first_run_done"] = True
        save_bootstrap(updated)

        result["ok"] = True
        dlg.destroy()

    ttk.Button(btns, text="Abbrechen", command=on_cancel).pack(side=tk.RIGHT, padx=(8, 0))
    ttk.Button(btns, text="Speichern & starten", command=on_finish).pack(side=tk.RIGHT)

    dlg.protocol("WM_DELETE_WINDOW", on_cancel)
    dlg.wait_window()
    return bool(result["ok"])


def ask_unlock_data_db_pin(
    parent: tk.Misc,
    action_label: str = "data.db Schreibmodus entsperren",
) -> bool:
    """Fragt die Tages-PIN (TTMMJJ) zum Entsperren der data.db ab."""
    expected_pin = datetime.now().strftime("%d%m%y")

    dlg = tk.Toplevel(parent)
    dlg.title(f"{APP_NAME} – PIN erforderlich")
    dlg.transient(parent)
    dlg.grab_set()
    dlg.resizable(False, False)

    frame = ttk.Frame(dlg, padding=16)
    frame.pack(fill=tk.BOTH, expand=True)

    ttk.Label(
        frame,
        text=f"{action_label}\nBitte Tages-PIN (TTMMJJ) eingeben:",
        justify=tk.LEFT,
    ).pack(anchor=tk.W, pady=(0, 8))

    v_pin = tk.StringVar()
    entry = ttk.Entry(frame, textvariable=v_pin, show="*", width=18)
    entry.pack(anchor=tk.W, pady=(0, 12))
    entry.focus_set()

    approved = {"ok": False}

    def check_pin(_event: tk.Event | None = None) -> None:
        if v_pin.get().strip() == expected_pin:
            approved["ok"] = True
            dlg.destroy()
        else:
            messagebox.showerror(
                "Ungültige PIN",
                "Die eingegebene Tages-PIN (TTMMJJ) stimmt nicht.",
                parent=dlg,
            )
            entry.select_range(0, tk.END)
            entry.focus_set()

    def cancel() -> None:
        approved["ok"] = False
        dlg.destroy()

    btns = ttk.Frame(frame)
    btns.pack(fill=tk.X)
    ttk.Button(btns, text="Abbrechen", command=cancel).pack(side=tk.RIGHT, padx=(6, 0))
    ttk.Button(btns, text="Entsperren", command=check_pin).pack(side=tk.RIGHT)

    entry.bind("<Return>", check_pin)
    dlg.protocol("WM_DELETE_WINDOW", cancel)
    dlg.wait_window()
    return bool(approved["ok"])
