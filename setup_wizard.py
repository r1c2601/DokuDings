from __future__ import annotations

import csv
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable, Optional

from db_core import (
    APP_NAME,
    DEFAULT_DATA_DB_NAME,
    DEFAULT_DB_NAME,
    connect_sqlite,
    detect_repair_reasons,
    enable_portable_mode,
    ensure_runtime_dirs,
    get_app_root,
    get_local_state_dir,
    init_data_db,
    init_me_db,
    is_dir_writable,
    load_bootstrap,
    needs_first_run,
    resolve_company_images_dir,
    resolve_me_db_path,
    save_bootstrap,
)


def should_run_setup_wizard() -> tuple[bool, list[str]]:
    ensure_runtime_dirs()
    if needs_first_run():
        return True, ["Erststart: noch keine bootstrap.json vorhanden."]
    cfg = load_bootstrap()
    reasons = detect_repair_reasons(cfg)
    return (len(reasons) > 0), reasons


def import_csv_into_data_db(csv_path: Path, data_db_path: Path) -> int:
    init_data_db(data_db_path)
    imported = 0
    with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        sample = f.read(2048)
        f.seek(0)
        delim = ";" if sample.count(";") >= sample.count(",") else ","
        reader = csv.DictReader(f, delimiter=delim)
        rows = list(reader)

    def _flt(val: Any) -> float:
        s = str(val or "").strip().replace("€", "").replace(" ", "").replace(",", ".")
        try:
            return float(s) if s else 0.0
        except ValueError:
            return 0.0

    def _int(val: Any, default: int = 1) -> int:
        s = str(val or "").strip()
        try:
            return int(float(s.replace(",", "."))) if s else default
        except ValueError:
            return default

    conn = connect_sqlite(data_db_path, read_only=False)
    try:
        with conn:
            for rec in rows:
                firma = str(rec.get("firma") or rec.get("Firma") or "").strip()
                ort = str(rec.get("ort") or rec.get("Ort") or "").strip()
                ext_key = str(rec.get("extern_key") or "").strip() or f"{firma}|{ort}".strip("|")
                if not ext_key and not firma:
                    continue
                klasse = _int(rec.get("klasse_code") or rec.get("Klasse"), 1)
                if klasse not in (1, 2, 3, 4, 5):
                    klasse = 1
                alt_p = _flt(rec.get("alter_preis") or rec.get("AlterPreis"))
                neu_p = _flt(rec.get("neuer_preis") or rec.get("NeuerPreis"))
                diff_p = round(neu_p - alt_p, 2)
                conn.execute(
                    """
                    INSERT INTO kunden(
                        extern_key, firma, person, abteilung, strasse, plz, ort, region,
                        telefon, mail, klasse_code, kategorie, sendung_aktiv,
                        alter_preis, neuer_preis, differenz, hinweis
                    ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                    ON CONFLICT(extern_key) DO UPDATE SET
                        firma=COALESCE(NULLIF(excluded.firma, ''), kunden.firma),
                        person=COALESCE(NULLIF(excluded.person, ''), kunden.person),
                        abteilung=COALESCE(NULLIF(excluded.abteilung, ''), kunden.abteilung),
                        strasse=COALESCE(NULLIF(excluded.strasse, ''), kunden.strasse),
                        plz=COALESCE(NULLIF(excluded.plz, ''), kunden.plz),
                        ort=COALESCE(NULLIF(excluded.ort, ''), kunden.ort),
                        mail=COALESCE(NULLIF(excluded.mail, ''), kunden.mail),
                        klasse_code=excluded.klasse_code,
                        alter_preis=excluded.alter_preis,
                        neuer_preis=excluded.neuer_preis,
                        differenz=excluded.differenz
                    """,
                    (
                        ext_key,
                        firma,
                        str(rec.get("person") or rec.get("Person") or "").strip(),
                        str(rec.get("abteilung") or "").strip(),
                        str(rec.get("strasse") or rec.get("Strasse") or "").strip(),
                        str(rec.get("plz") or rec.get("PLZ") or "").strip(),
                        ort,
                        str(rec.get("region") or "").strip(),
                        str(rec.get("telefon") or "").strip(),
                        str(rec.get("mail") or rec.get("Mail") or "").strip(),
                        klasse,
                        str(rec.get("kategorie") or "").strip(),
                        1,
                        alt_p,
                        neu_p,
                        diff_p,
                        str(rec.get("hinweis") or "").strip(),
                    ),
                )
                imported += 1
    finally:
        conn.close()
    return imported


class ProfileFormFrame(ttk.LabelFrame):
    """Wiederverwendbare Profil-/Kontaktdaten-Maske (ohne Druck-/Start-Leiste)."""

    def __init__(self, parent: tk.Misc, initial: Optional[dict[str, str]] = None) -> None:
        super().__init__(parent, text="Profil- & Kontaktdaten", padding=10)
        init = initial or {}
        self.columnconfigure(1, weight=1)

        self.v_name = tk.StringVar(value=init.get("me_name", ""))
        self.v_pos = tk.StringVar(value=init.get("me_pos", ""))
        self.v_abt = tk.StringVar(value=init.get("me_abt", ""))
        self.v_tel = tk.StringVar(value=init.get("me_tel", ""))
        self.v_fax = tk.StringVar(value=init.get("me_fax", "--"))
        self.v_mail = tk.StringVar(value=init.get("me_mail", ""))

        rows = [
            ("Name:", self.v_name),
            ("Position / Funktion:", self.v_pos),
            ("Abteilung:", self.v_abt),
            ("Telefon:", self.v_tel),
            ("Fax:", self.v_fax),
            ("E-Mail:", self.v_mail),
        ]
        for i, (lbl, var) in enumerate(rows):
            ttk.Label(self, text=lbl).grid(row=i, column=0, sticky="w", pady=3, padx=(0, 8))
            ttk.Entry(self, textvariable=var).grid(row=i, column=1, sticky="ew", pady=3)

    def values(self) -> dict[str, str]:
        return {
            "me_name": self.v_name.get().strip(),
            "me_pos": self.v_pos.get().strip(),
            "me_abt": self.v_abt.get().strip(),
            "me_tel": self.v_tel.get().strip(),
            "me_fax": self.v_fax.get().strip() or "--",
            "me_mail": self.v_mail.get().strip(),
        }


def run_setup_wizard(
    parent: tk.Tk,
    reasons: Optional[list[str]] = None,
    initial_profile: Optional[dict[str, str]] = None,
    on_apply_profile: Optional[Callable[..., None]] = None,
) -> bool:
    ensure_runtime_dirs()
    cfg = load_bootstrap()
    app_root = get_app_root()
    app_writable = is_dir_writable(app_root)
    state_dir = get_local_state_dir()
    result = {"ok": False}

    dlg = tk.Toplevel(parent)
    dlg.title(f"{APP_NAME} – Einrichtungsassistent")
    dlg.transient(parent)
    dlg.grab_set()
    dlg.geometry("700x520")
    dlg.resizable(False, False)

    header = ttk.Frame(dlg, padding=(14, 10, 14, 6))
    header.pack(fill=tk.X)
    lbl_step = ttk.Label(header, text="", font=("Segoe UI", 11, "bold"))
    lbl_step.pack(anchor="w")
    if reasons:
        ttk.Label(header, text="Hinweis: " + " | ".join(reasons), foreground="#9a3412", wraplength=660).pack(
            anchor="w", pady=(2, 0)
        )

    pages = [ttk.Frame(dlg, padding=14) for _ in range(3)]
    container = ttk.Frame(dlg)
    container.pack(fill=tk.BOTH, expand=True)
    for p in pages:
        p.place(in_=container, relx=0, rely=0, relwidth=1, relheight=1)

    p1 = pages[0]
    p1.columnconfigure(1, weight=1)
    mode_var = tk.StringVar(value=cfg.get("mode", "standard"))
    ttk.Label(p1, text="Betriebsmodus:").grid(row=0, column=0, sticky="w", pady=(0, 8))
    mode_row = ttk.Frame(p1)
    mode_row.grid(row=0, column=1, columnspan=2, sticky="w", pady=(0, 8))
    ttk.Radiobutton(mode_row, text="Standard (Benutzerprofil)", variable=mode_var, value="standard").pack(side="left", padx=(0, 14))
    ttk.Radiobutton(
        mode_row,
        text="Portable (Ordner)",
        variable=mode_var,
        value="portable",
        state=tk.NORMAL if app_writable else tk.DISABLED,
    ).pack(side="left")

    me_db_var = tk.StringVar(value=cfg.get("me_db_path") or str(resolve_me_db_path()))
    data_db_var = tk.StringVar(value=cfg.get("data_db_path") or "")
    csv_imp_var = tk.StringVar(value="")

    ttk.Label(p1, text="me.db:").grid(row=1, column=0, sticky="w", pady=4)
    ttk.Entry(p1, textvariable=me_db_var).grid(row=1, column=1, sticky="ew", padx=(0, 6), pady=4)
    ttk.Button(
        p1,
        text="Wählen…",
        command=lambda: (
            (lambda s: s and me_db_var.set(s))(
                filedialog.askopenfilename(parent=dlg, filetypes=[("SQLite DB", "*.db"), ("Alle", "*.*")])
            )
        ),
    ).grid(row=1, column=2, pady=4)

    ttk.Label(p1, text="data.db:").grid(row=2, column=0, sticky="w", pady=4)
    ttk.Entry(p1, textvariable=data_db_var).grid(row=2, column=1, sticky="ew", padx=(0, 6), pady=4)
    db_btns = ttk.Frame(p1)
    db_btns.grid(row=2, column=2, pady=4)

    def pick_data_db() -> None:
        s = filedialog.askopenfilename(parent=dlg, filetypes=[("SQLite DB", "*.db"), ("Alle", "*.*")])
        if s:
            data_db_var.set(s)

    def create_new_data_db() -> None:
        target = Path(data_db_var.get().strip()) if data_db_var.get().strip() else (state_dir / "data" / DEFAULT_DATA_DB_NAME)
        s = filedialog.asksaveasfilename(
            parent=dlg,
            initialdir=str(target.parent),
            initialfile=target.name,
            defaultextension=".db",
            filetypes=[("SQLite DB", "*.db")],
        )
        if s:
            init_data_db(Path(s))
            data_db_var.set(s)
            messagebox.showinfo("Neu angelegt", f"Datenbank erstellt: {s}", parent=dlg)

    ttk.Button(db_btns, text="Wählen…", command=pick_data_db).pack(side="left", padx=(0, 4))
    ttk.Button(db_btns, text="Neu anlegen", command=create_new_data_db).pack(side="left")

    ttk.Label(p1, text="CSV -> data.db:").grid(row=3, column=0, sticky="w", pady=4)
    ttk.Entry(p1, textvariable=csv_imp_var).grid(row=3, column=1, sticky="ew", padx=(0, 6), pady=4)
    ttk.Button(
        p1,
        text="CSV wählen…",
        command=lambda: (
            (lambda s: s and csv_imp_var.set(s))(
                filedialog.askopenfilename(parent=dlg, filetypes=[("CSV", "*.csv"), ("Alle", "*.*")])
            )
        ),
    ).grid(row=3, column=2, pady=4)

    p2 = pages[1]
    p2.columnconfigure(1, weight=1)
    tpl_var = tk.StringVar(value=cfg.get("vorlage_path") or "")
    oft_var = tk.StringVar(value=cfg.get("mail_template_path") or "")
    logo_dir_var = tk.StringVar(value=str(resolve_company_images_dir(Path(data_db_var.get()) if data_db_var.get().strip() else None)))
    sign_var = tk.StringVar(value=cfg.get("unterschrift_relpath") or "")

    for idx, (lbl, var, filetypes) in enumerate(
        [
            ("Word-Vorlage (.docm):", tpl_var, [("Word Makro", "*.docm *.docx"), ("Alle", "*.*")]),
            ("Mailvorlage (.oft):", oft_var, [("Outlook Vorlage", "*.oft"), ("Alle", "*.*")]),
            ("Unterschrift (PNG/JPG):", sign_var, [("Bilder", "*.png *.jpg *.jpeg"), ("Alle", "*.*")]),
        ]
    ):
        ttk.Label(p2, text=lbl).grid(row=idx, column=0, sticky="w", pady=5)
        ttk.Entry(p2, textvariable=var).grid(row=idx, column=1, sticky="ew", padx=(0, 6), pady=5)
        ttk.Button(
            p2,
            text="Wählen…",
            command=lambda v=var, ft=filetypes: (
                (lambda s: s and v.set(s))(filedialog.askopenfilename(parent=dlg, filetypes=ft))
            ),
        ).grid(row=idx, column=2, pady=5)

    ttk.Label(p2, text="Logo-Ordner:").grid(row=3, column=0, sticky="w", pady=5)
    ttk.Entry(p2, textvariable=logo_dir_var).grid(row=3, column=1, sticky="ew", padx=(0, 6), pady=5)
    ttk.Button(
        p2,
        text="Ordner…",
        command=lambda: ((lambda d: d and logo_dir_var.set(d))(filedialog.askdirectory(parent=dlg))),
    ).grid(row=3, column=2, pady=5)

    p3 = pages[2]
    p3.columnconfigure(0, weight=1)
    profile_frame = ProfileFormFrame(p3, initial=initial_profile)
    profile_frame.grid(row=0, column=0, sticky="ew")

    titles = [
        "Schritt 1/3: Datenbanken & optionaler CSV-Import",
        "Schritt 2/3: Vorlagen, Logos & Unterschrift",
        "Schritt 3/3: Persönliche Profil- & Kontaktdaten",
    ]
    current = {"idx": 0}

    def show_page(idx: int) -> None:
        current["idx"] = max(0, min(2, idx))
        lbl_step.configure(text=titles[current["idx"]])
        pages[current["idx"]].tkraise()
        btn_back.configure(state=tk.NORMAL if current["idx"] > 0 else tk.DISABLED)
        btn_next.configure(text="Fertigstellen" if current["idx"] == 2 else "Weiter →")

    def finish() -> None:
        chosen_mode = mode_var.get()
        if chosen_mode == "portable" and app_writable:
            enable_portable_mode(app_root)

        me_path = Path(me_db_var.get().strip() or str(state_dir / DEFAULT_DB_NAME))
        init_me_db(me_path)

        data_raw = data_db_var.get().strip()
        data_path: Optional[Path] = Path(data_raw) if data_raw else None
        csv_raw = csv_imp_var.get().strip()
        if csv_raw and Path(csv_raw).exists():
            if data_path is None:
                data_path = state_dir / "data" / DEFAULT_DATA_DB_NAME
            cnt = import_csv_into_data_db(Path(csv_raw), data_path)
            messagebox.showinfo("CSV-Import", f"{cnt} Datensätze in {data_path.name} importiert.", parent=dlg)

        if data_path and data_path.exists():
            init_data_db(data_path)

        new_cfg = dict(cfg)
        new_cfg["mode"] = chosen_mode
        new_cfg["me_db_path"] = str(me_path)
        new_cfg["data_db_readonly"] = True
        if data_path:
            new_cfg["data_db_path"] = str(data_path)
        if tpl_var.get().strip():
            new_cfg["vorlage_path"] = tpl_var.get().strip()
        save_bootstrap(new_cfg)

        prof_vals = profile_frame.values()
        if callable(on_apply_profile):
            on_apply_profile(
                me_path=me_path,
                profile=prof_vals,
                mail_template_path=oft_var.get().strip(),
                signature_relpath=sign_var.get().strip(),
            )

        ensure_runtime_dirs(data_path)
        result["ok"] = True
        dlg.destroy()

    footer = ttk.Frame(dlg, padding=(14, 8, 14, 12))
    footer.pack(fill=tk.X, side=tk.BOTTOM)
    ttk.Button(footer, text="Abbrechen", command=dlg.destroy).pack(side=tk.LEFT)
    btn_next = ttk.Button(footer, text="Weiter →", command=lambda: finish() if current["idx"] == 2 else show_page(current["idx"] + 1))
    btn_next.pack(side=tk.RIGHT)
    btn_back = ttk.Button(footer, text="← Zurück", command=lambda: show_page(current["idx"] - 1))
    btn_back.pack(side=tk.RIGHT, padx=(0, 6))

    show_page(0)
    dlg.protocol("WM_DELETE_WINDOW", dlg.destroy)
    dlg.wait_window()
    return result["ok"]
