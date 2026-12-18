from __future__ import annotations

import datetime
import queue
import threading
import tkinter as tk
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any

from PIL import Image, ImageTk

from brief_engine import (
    DEFAULT_LOG_PATH,
    ICO_ICON_FILENAME,
    MAIL_TEMPLATE_FILENAME,
    WordEngine,
    build_address_block,
    build_salutation,
    format_eur,
    format_percent,
    pick_value,
    read_records,
    read_text_from_file,
    resource_path,
    sanitize_filename,
    send_outlook_template_mail,
    write_log,
)
from db_core import (
    APP_VERSION,
    connect_sqlite,
    init_data_db,
    init_me_db,
    is_in_app_tree,
    load_bootstrap,
    resolve_default_dirs,
    resolve_me_db_path,
    save_bootstrap,
)
from image_utils import remove_white_background
from stammdaten_view import StammdatenView
from ui_dialogs import add_footer, confirm_disconnect_db, confirm_unsaved_changes


class DokuDingsApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"DokuDings {APP_VERSION}")
        self.geometry("1200x780")
        self.minsize(960, 660)

        self.ico_file = resource_path(ICO_ICON_FILENAME)
        if self.ico_file.exists():
            try:
                self.iconbitmap(default=str(self.ico_file))
            except Exception as exc:
                write_log("WARN", f"ICO-Icon konnte nicht geladen werden ({self.ico_file}): {exc}")

        self.data_dir, self.images_dir = resolve_default_dirs()

        # Bootstrap zuerst laden, damit eine manuell gewählte me.db Vorrang hat
        cfg = load_bootstrap()
        saved_me_db = cfg.get("me_db_path")
        if saved_me_db and Path(saved_me_db).parent.exists():
            self.me_db_path: Path = Path(saved_me_db)
        else:
            self.me_db_path = resolve_me_db_path()

        init_me_db(self.me_db_path)
        self._ensure_settings_table()

        saved_data_db = cfg.get("data_db_path")
        self.data_db_path: Path | None = Path(saved_data_db) if saved_data_db else None
        self.data_db_readonly: bool = bool(cfg.get("data_db_readonly", False))
        if self.data_db_path and self.data_db_path.exists() and not self.data_db_readonly:
            init_data_db(self.data_db_path)

        saved_tpl = cfg.get("vorlage_path")
        self.tpl_path: Path | None = Path(saved_tpl) if saved_tpl else None

        # Serienbrief-Zustand
        self.records: list[dict[str, Any]] = []
        self.visible_indices: list[int] = []
        self.selected_indices: set[int] = set()
        self.attachments: list[Path] = []

        # Status & Worker
        self.dirty = False
        self.sign_preview_img: ImageTk.PhotoImage | None = None
        self._is_running = False
        self._stop_event = threading.Event()
        self._job_queue: queue.Queue[tuple[str, Any]] = queue.Queue()

        self._build_ui()
        self._load_settings_into_ui()
        self._update_db_path_ui()

        self.after(100, self._poll_job_queue)
        self.bind("<F4>", lambda _e: self._on_exit())
        self.protocol("WM_DELETE_WINDOW", self._on_exit)
        write_log(
            "INFO",
            f"DokuDings {APP_VERSION} gestartet | me.db={self.me_db_path} | data.db={self.data_db_path} (ro={self.data_db_readonly})",
        )

    # ------------------------------------------------- me.db (settings)
    def _ensure_settings_table(self) -> None:
        conn = connect_sqlite(self.me_db_path)
        try:
            with conn:
                conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS settings (
                        key TEXT PRIMARY KEY,
                        value TEXT
                    )
                    """
                )
        finally:
            conn.close()

    def _get_me_settings(self) -> dict[str, str]:
        conn = connect_sqlite(self.me_db_path)
        try:
            rows = conn.execute("SELECT key, value FROM settings").fetchall()
            return {r["key"]: r["value"] for r in rows}
        finally:
            conn.close()

    def _save_me_settings(self, values: dict[str, str]) -> None:
        conn = connect_sqlite(self.me_db_path)
        try:
            with conn:
                conn.executemany(
                    "INSERT INTO settings(key, value) VALUES(?, ?) "
                    "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                    [(k, "" if v is None else str(v)) for k, v in values.items()],
                )
        finally:
            conn.close()

    # --------------------------------------------------------------- UI
    def _build_ui(self) -> None:
        # Notebook mit allen 5 Modulen in EINER EXE (ohne obere DB-Leiste)
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=(10, 4))

        self.tab_einzel = ttk.Frame(self.notebook, padding=10)
        self.tab_serie = ttk.Frame(self.notebook, padding=10)
        self.tab_stamm = ttk.Frame(self.notebook, padding=4)
        self.tab_anhang = ttk.Frame(self.notebook, padding=10)
        self.tab_cfg = ttk.Frame(self.notebook, padding=10)

        self.notebook.add(self.tab_einzel, text="Einzelbrief")
        self.notebook.add(self.tab_serie, text="Serienbrief (CSV/Excel)")
        self.notebook.add(self.tab_stamm, text="Stammdaten & Preise")
        self.notebook.add(self.tab_anhang, text="Anlagen & Ausgabe")
        self.notebook.add(self.tab_cfg, text="Profil, Pfade & Unterschrift")

        self._build_tab_einzel()
        self._build_tab_serie()
        self.stamm_view = StammdatenView(
            self.tab_stamm,
            get_db_path=lambda: self.data_db_path,
            on_status=self.status_var_set,
            get_read_only=lambda: self.data_db_readonly,
        )
        self.stamm_view.pack(fill=tk.BOTH, expand=True)
        self._build_tab_anhang()
        self._build_tab_cfg()

        # Status- & Aktionsleiste unten
        bottom = ttk.Frame(self, padding=(10, 4, 10, 2))
        bottom.pack(fill=tk.X)

        status_box = ttk.Frame(bottom)
        status_box.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 12))

        self.status_var = tk.StringVar(value=f"Bereit | {APP_VERSION} | me.db: {self.me_db_path.name}")
        ttk.Label(status_box, textvariable=self.status_var, foreground="#444444").pack(anchor=tk.W)

        self.progress = ttk.Progressbar(status_box, mode="determinate", length=300)
        self.progress.pack(anchor=tk.W, pady=(2, 0))

        self.btn_exit = ttk.Button(bottom, text="Beenden (F4)", command=self._on_exit)
        self.btn_exit.pack(side=tk.RIGHT, padx=(6, 0))

        self.btn_stop = ttk.Button(bottom, text="Stopp", command=self._request_stop, state=tk.DISABLED)
        self.btn_stop.pack(side=tk.RIGHT, padx=(6, 0))

        self.btn_save = ttk.Button(bottom, text="Einstellungen speichern", command=self._save_settings_from_ui)
        self.btn_save.pack(side=tk.RIGHT, padx=(6, 0))

        self.btn_run = ttk.Button(bottom, text="PDF / Druck / Mail starten", command=self._run_generation)
        self.btn_run.pack(side=tk.RIGHT)

        # Einheitliche CopyDings-Fußzeile
        add_footer(self)

    def status_var_set(self, msg: str) -> None:
        if hasattr(self, "status_var"):
            self.status_var.set(msg)

    # ------------------------------------------------------ Tab 1: Einzelbrief
    def _build_tab_einzel(self) -> None:
        f = self.tab_einzel
        f.columnconfigure(1, weight=1)

        self.v_firma = tk.StringVar()
        self.v_person = tk.StringVar()
        self.v_abteilung_e = tk.StringVar()
        self.v_strasse = tk.StringVar()
        self.v_plz_ort = tk.StringVar()
        self.v_anrede = tk.StringVar(value="Sehr geehrte Damen und Herren,")
        self.v_datum = tk.StringVar(value=datetime.date.today().strftime("%d. %B %Y"))
        self.v_betreff = tk.StringVar()
        self.v_mail_to = tk.StringVar()

        fields = [
            ("Firma / Institution:", self.v_firma),
            ("Person / Name:", self.v_person),
            ("Position / Zusatz:", self.v_abteilung_e),
            ("Straße / Hausnr.:", self.v_strasse),
            ("PLZ Ort:", self.v_plz_ort),
            ("Anrede:", self.v_anrede),
            ("Datum:", self.v_datum),
            ("Betreff:", self.v_betreff),
            ("E-Mail (optional):", self.v_mail_to),
        ]
        for row_idx, (label, var) in enumerate(fields):
            ttk.Label(f, text=label).grid(row=row_idx, column=0, sticky="w", pady=3, padx=(0, 8))
            ttk.Entry(f, textvariable=var).grid(row=row_idx, column=1, sticky="ew", pady=3)

        body_hdr = ttk.Frame(f)
        body_hdr.grid(row=len(fields), column=0, columnspan=2, sticky="ew", pady=(6, 2))
        ttk.Label(body_hdr, text="Brieftext / Mailtext (Platzhalter wie [bm_neuerPreis] nutzbar):").pack(side="left")
        ttk.Button(body_hdr, text="Text aus .docx / .txt laden…", command=self._import_body_text).pack(side="right")

        self.txt_body = scrolledtext.ScrolledText(f, height=11, wrap="word")
        self.txt_body.grid(row=len(fields) + 1, column=0, columnspan=2, sticky="nsew", pady=(2, 3))
        f.rowconfigure(len(fields) + 1, weight=1)

    def _import_body_text(self) -> None:
        init_dir = self.v_dir_import.get() or str(Path.home())
        p = filedialog.askopenfilename(
            parent=self,
            initialdir=init_dir,
            title="Textvorlage (.docx / .txt) laden",
            filetypes=[("Word / Text", "*.docx *.txt"), ("Alle Dateien", "*.*")],
        )
        if not p:
            return
        try:
            content = read_text_from_file(Path(p))
            self.txt_body.delete("1.0", "end")
            self.txt_body.insert("1.0", content)
            self.status_var_set(f"Text geladen aus: {Path(p).name}")
            write_log("INFO", f"Brieftext importiert aus {p}")
        except Exception as exc:
            messagebox.showerror("Import-Fehler", str(exc), parent=self)
            write_log("ERROR", f"Textimport fehlgeschlagen ({p}): {exc}")

    # ------------------------------------------------------ Tab 2: Serienbrief
    def _build_tab_serie(self) -> None:
        f = self.tab_serie
        f.columnconfigure(1, weight=1)
        f.rowconfigure(4, weight=1)

        self.v_use_serie = tk.BooleanVar(value=False)
        self.v_import_file = tk.StringVar()
        self.v_filter_col = tk.StringVar(value="Alle Spalten")
        self.v_filter_text = tk.StringVar()

        ttk.Checkbutton(
            f,
            text="Serienbrief-Modus aktiv (nutzt CSV/Excel statt Einzelbrief-Empfänger)",
            variable=self.v_use_serie,
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 6))

        ttk.Label(f, text="CSV/Excel-Datei:").grid(row=1, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(f, textvariable=self.v_import_file).grid(row=1, column=1, sticky="ew")
        ttk.Button(f, text="Importieren…", command=self._browse_import_file).grid(row=1, column=2, padx=(6, 0))

        flt_bar = ttk.Frame(f)
        flt_bar.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(8, 2))
        ttk.Label(flt_bar, text="Filter:").pack(side="left", padx=(0, 6))
        self.cmb_filter_col = ttk.Combobox(
            flt_bar, textvariable=self.v_filter_col, state="readonly", width=18, values=["Alle Spalten"]
        )
        self.cmb_filter_col.pack(side="left", padx=(0, 6))
        self.cmb_filter_col.bind("<<ComboboxSelected>>", lambda _e: self._apply_filter())

        ent_flt = ttk.Entry(flt_bar, textvariable=self.v_filter_text, width=28)
        ent_flt.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ent_flt.bind("<KeyRelease>", lambda _e: self._apply_filter())
        ttk.Button(flt_bar, text="Filter löschen", command=self._clear_filter).pack(side="left")

        sel_bar = ttk.Frame(f)
        sel_bar.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(4, 4))
        ttk.Button(sel_bar, text="Alle an", command=self._select_all_records).pack(side="left", padx=(0, 4))
        ttk.Button(sel_bar, text="Alle aus", command=self._deselect_all_records).pack(side="left", padx=(0, 10))
        ttk.Button(sel_bar, text="Gefilterte an", command=self._select_visible_records).pack(side="left", padx=(0, 4))
        ttk.Button(sel_bar, text="Gefilterte aus", command=self._deselect_visible_records).pack(side="left", padx=(0, 10))
        ttk.Label(sel_bar, text="Klick auf Zeile schaltet ☑ / ☐ um.").pack(side="left")

        tree_wrap = ttk.Frame(f)
        tree_wrap.grid(row=4, column=0, columnspan=3, sticky="nsew")
        tree_wrap.columnconfigure(0, weight=1)
        tree_wrap.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(tree_wrap, show="tree headings", height=12)
        self.tree.heading("#0", text="Aktiv")
        self.tree.column("#0", width=56, minwidth=56, stretch=False, anchor="center")
        self.tree.grid(row=0, column=0, sticky="nsew")

        ysb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        xsb = ttk.Scrollbar(tree_wrap, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")

        self.tree.bind("<ButtonRelease-1>", self._on_tree_click)

        self.var_rec_count = tk.StringVar(value="Keine Datensätze geladen.")
        ttk.Label(f, textvariable=self.var_rec_count).grid(row=5, column=0, columnspan=3, sticky="w", pady=(4, 0))

    def _update_rec_count_label(self) -> None:
        if not self.records:
            self.var_rec_count.set("Keine Datensätze geladen.")
            return
        self.var_rec_count.set(
            f"{len(self.selected_indices)} von {len(self.records)} ausgewählt | "
            f"Angezeigt (Filter): {len(self.visible_indices)}"
        )

    def _clear_filter(self) -> None:
        self.v_filter_col.set("Alle Spalten")
        self.v_filter_text.set("")
        self._apply_filter()

    def _apply_filter(self) -> None:
        if not self.records:
            self.visible_indices = []
            self._populate_tree()
            self._update_rec_count_label()
            return
        col = self.v_filter_col.get()
        needle = self.v_filter_text.get().strip().lower()
        if not needle:
            self.visible_indices = list(range(len(self.records)))
        elif col == "Alle Spalten":
            self.visible_indices = [
                idx for idx, rec in enumerate(self.records) if any(needle in str(v).lower() for v in rec.values())
            ]
        else:
            self.visible_indices = [
                idx for idx, rec in enumerate(self.records) if needle in str(rec.get(col, "")).lower()
            ]
        self._populate_tree()
        self._update_rec_count_label()

    def _on_tree_click(self, event) -> None:
        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return
        try:
            idx = int(row_id)
        except ValueError:
            return
        if idx in self.selected_indices:
            self.selected_indices.remove(idx)
            self.tree.item(row_id, text="☐")
        else:
            self.selected_indices.add(idx)
            self.tree.item(row_id, text="☑")
        self._update_rec_count_label()

    def _select_all_records(self) -> None:
        if not self.records:
            return
        self.selected_indices = set(range(len(self.records)))
        for idx in self.visible_indices:
            if self.tree.exists(str(idx)):
                self.tree.item(str(idx), text="☑")
        self._update_rec_count_label()

    def _deselect_all_records(self) -> None:
        if not self.records:
            return
        self.selected_indices.clear()
        for idx in self.visible_indices:
            if self.tree.exists(str(idx)):
                self.tree.item(str(idx), text="☐")
        self._update_rec_count_label()

    def _select_visible_records(self) -> None:
        for idx in self.visible_indices:
            self.selected_indices.add(idx)
            if self.tree.exists(str(idx)):
                self.tree.item(str(idx), text="☑")
        self._update_rec_count_label()

    def _deselect_visible_records(self) -> None:
        for idx in self.visible_indices:
            self.selected_indices.discard(idx)
            if self.tree.exists(str(idx)):
                self.tree.item(str(idx), text="☐")
        self._update_rec_count_label()

    def _load_records_from_path(self, file_path: Path, activate_serie: bool = True) -> None:
        self.records = read_records(file_path)
        self.selected_indices = set(range(len(self.records)))
        self.visible_indices = list(range(len(self.records)))
        cols = list(self.records[0].keys()) if self.records else []
        self.cmb_filter_col["values"] = ["Alle Spalten"] + cols
        self.v_filter_col.set("Alle Spalten")
        self.v_filter_text.set("")
        self._populate_tree()
        if activate_serie:
            self.v_use_serie.set(True)
        self._update_rec_count_label()
        write_log("INFO", f"{len(self.records)} Datensätze importiert aus {file_path}")

    def _browse_import_file(self) -> None:
        init_dir = self.v_dir_import.get() or str(Path.home())
        p = filedialog.askopenfilename(
            parent=self,
            initialdir=init_dir,
            filetypes=[("Tabellen (CSV/Excel)", "*.csv *.xlsx *.xlsm"), ("Alle Dateien", "*.*")],
        )
        if not p:
            return
        self.v_import_file.set(p)
        try:
            self._load_records_from_path(Path(p), activate_serie=True)
        except Exception as exc:
            messagebox.showerror("Import-Fehler", str(exc), parent=self)
            write_log("ERROR", f"Import-Fehler bei {p}: {exc}")

    def _populate_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        if not self.records:
            self.tree["columns"] = []
            return
        cols = list(self.records[0].keys())
        self.tree["columns"] = cols
        self.tree.heading("#0", text="Aktiv")
        self.tree.column("#0", width=56, minwidth=56, stretch=False, anchor="center")
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=125, anchor="w")
        for idx in self.visible_indices:
            rec = self.records[idx]
            mark = "☑" if idx in self.selected_indices else "☐"
            self.tree.insert("", "end", iid=str(idx), text=mark, values=[rec.get(c, "") for c in cols])

    # ------------------------------------------------------ Tab 4: Anlagen
    def _build_tab_anhang(self) -> None:
        f = self.tab_anhang
        f.columnconfigure(1, weight=1)
        f.rowconfigure(1, weight=1)

        ttk.Label(f, text="Anlagen (werden ohne Kopf-/Fußzeile & Seitenzahl angehängt):").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 6)
        )
        self.lst_anhang = tk.Listbox(f, height=8)
        self.lst_anhang.grid(row=1, column=0, columnspan=2, sticky="nsew")
        ab = ttk.Frame(f)
        ab.grid(row=1, column=2, sticky="n", padx=(8, 0))
        ttk.Button(ab, text="Hinzufügen…", command=self._add_attachment).pack(fill="x", pady=(0, 4))
        ttk.Button(ab, text="Entfernen", command=self._remove_attachment).pack(fill="x")

        self.v_num_anhang = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            f, text="Anlagen mitnummerieren (Kopf-/Fußzeile behalten)", variable=self.v_num_anhang
        ).grid(row=2, column=0, columnspan=3, sticky="w", pady=(6, 2))

        self.v_center_anhang = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            f,
            text="Anlagen vertikal mittig ausrichten (PageSetup.VerticalAlignment)",
            variable=self.v_center_anhang,
        ).grid(row=3, column=0, columnspan=3, sticky="w", pady=(0, 12))

        self.v_out_pdf = tk.BooleanVar(value=True)
        self.v_out_print = tk.BooleanVar(value=False)
        self.v_out_mail = tk.BooleanVar(value=False)
        self.v_pdf_dir = tk.StringVar()

        ttk.Label(f, text="PDF-Exportordner:").grid(row=4, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(f, textvariable=self.v_pdf_dir).grid(row=4, column=1, sticky="ew")
        ttk.Button(f, text="Wählen…", command=lambda: self._browse_dir_into(self.v_pdf_dir)).grid(
            row=4, column=2, padx=(6, 0)
        )

        opts = ttk.Frame(f)
        opts.grid(row=5, column=0, columnspan=3, sticky="w", pady=(10, 0))
        ttk.Checkbutton(opts, text="Als PDF speichern", variable=self.v_out_pdf).pack(side="left", padx=(0, 16))
        ttk.Checkbutton(opts, text="Direkt drucken", variable=self.v_out_print).pack(side="left", padx=(0, 16))
        ttk.Checkbutton(
            opts, text="Direkt per Outlook senden (aus mailvorlage.oft)", variable=self.v_out_mail
        ).pack(side="left")

        self.v_mail_tpl_info = tk.StringVar(
            value=f"Mailvorlage erwartet unter: {self.me_db_path.parent / MAIL_TEMPLATE_FILENAME}"
        )
        ttk.Label(f, textvariable=self.v_mail_tpl_info, foreground="#555555").grid(
            row=6, column=0, columnspan=3, sticky="w", pady=(8, 0)
        )

    def _add_attachment(self) -> None:
        init_dir = self.v_dir_anhang.get() or str(Path.home())
        paths = filedialog.askopenfilenames(
            parent=self,
            initialdir=init_dir,
            filetypes=[("Anlagen", "*.pdf *.docx *.doc *.jpg *.jpeg *.png *.bmp"), ("Alle Dateien", "*.*")],
        )
        for p in paths:
            path_obj = Path(p)
            self.attachments.append(path_obj)
            self.lst_anhang.insert("end", path_obj.name)

    def _remove_attachment(self) -> None:
        sel = self.lst_anhang.curselection()
        if not sel:
            return
        idx = sel[0]
        self.lst_anhang.delete(idx)
        del self.attachments[idx]

    # --------------------------------------- Tab 5: Profil, Pfade & Signatur
    def _build_tab_cfg(self) -> None:
        f = self.tab_cfg
        f.columnconfigure(1, weight=1)

        # Getrennte Datenbank-Konfiguration (data.db & me.db)
        db_box = ttk.LabelFrame(f, text="Datenbanken (data.db & me.db sauber getrennt)", padding=8)
        db_box.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, 10))
        db_box.columnconfigure(1, weight=1)

        self.db_path_var = tk.StringVar(value=str(self.data_db_path) if self.data_db_path else "")
        ttk.Label(db_box, text="data.db:").grid(row=0, column=0, sticky="w", padx=(0, 6))
        ttk.Entry(db_box, textvariable=self.db_path_var, state="readonly").grid(
            row=0, column=1, sticky="ew", padx=(0, 6)
        )
        ttk.Button(db_box, text="data.db wählen…", command=self._choose_data_db).grid(row=0, column=2)

        self.readonly_var = tk.BooleanVar(value=self.data_db_readonly)
        ttk.Checkbutton(
            db_box,
            text="Nur lesend öffnen (Abteilungs-Share)",
            variable=self.readonly_var,
            command=self._on_readonly_toggle,
        ).grid(row=1, column=1, sticky="w", pady=(6, 0))

        self.local_link_var = tk.BooleanVar(value=False)
        self.local_link_chk = ttk.Checkbutton(
            db_box,
            text="Im Programmverzeichnis verknüpft",
            variable=self.local_link_var,
            command=self._on_local_link_toggle,
        )
        self.local_link_chk.grid(row=1, column=2, sticky="w", pady=(6, 0))
        self.local_link_chk.grid_remove()

        # Neue Zeile für den Speicherort der persönlichen me.db
        self.me_db_path_var = tk.StringVar(value=str(self.me_db_path))
        ttk.Label(db_box, text="me.db:").grid(row=2, column=0, sticky="w", padx=(0, 6), pady=(8, 0))
        ttk.Entry(db_box, textvariable=self.me_db_path_var, state="readonly").grid(
            row=2, column=1, sticky="ew", padx=(0, 6), pady=(8, 0)
        )
        ttk.Button(db_box, text="me.db wählen…", command=self._choose_me_db).grid(
            row=2, column=2, pady=(8, 0)
        )

        self.v_me_name = tk.StringVar()
        self.v_me_pos = tk.StringVar()
        self.v_me_abt = tk.StringVar()
        self.v_me_tel = tk.StringVar()
        self.v_me_fax = tk.StringVar()
        self.v_me_mail = tk.StringVar()
        self.v_dir_import = tk.StringVar()
        self.v_dir_anhang = tk.StringVar()
        self.v_tpl_path = tk.StringVar(value=str(self.tpl_path) if self.tpl_path else "")
        self.v_sign_rel = tk.StringVar()

        ttk.Label(f, text="Persönlicher Briefkopf-Block (me.db)", font=("Segoe UI", 9, "bold")).grid(
            row=1, column=0, columnspan=3, sticky="w", pady=(0, 6)
        )
        rows = [
            ("Name (Ansprechpartner):", self.v_me_name),
            ("Position / Funktion:", self.v_me_pos),
            ("Abteilung:", self.v_me_abt),
            ("Telefonnummer:", self.v_me_tel),
            ("Faxnummer:", self.v_me_fax),
            ("E-Mail-Adresse:", self.v_me_mail),
            ("Standardordner CSV/Excel:", self.v_dir_import),
            ("Standardordner Anlagen:", self.v_dir_anhang),
            ("Word-Vorlage (vorlage.docm):", self.v_tpl_path),
        ]
        for idx, (label, var) in enumerate(rows, start=2):
            ttk.Label(f, text=label).grid(row=idx, column=0, sticky="w", pady=3, padx=(0, 8))
            entry = ttk.Entry(f, textvariable=var)
            entry.grid(row=idx, column=1, sticky="ew", pady=3)
            entry.bind("<KeyRelease>", lambda _e: self._mark_dirty())
            if "Standardordner" in label:
                ttk.Button(f, text="…", width=4, command=lambda v=var: self._browse_dir_into(v)).grid(
                    row=idx, column=2, padx=(6, 0)
                )
            elif "Word-Vorlage" in label:
                ttk.Button(f, text="…", width=4, command=self._choose_template).grid(
                    row=idx, column=2, padx=(6, 0)
                )

        # Unterschrift-Upload mit automatischer Weiß-Freistellung
        ttk.Separator(f, orient="horizontal").grid(row=12, column=0, columnspan=3, sticky="ew", pady=10)
        ttk.Label(f, text="Unterschrift (images/):").grid(row=13, column=0, sticky="w", pady=4, padx=(0, 8))
        sign_row = ttk.Frame(f)
        sign_row.grid(row=13, column=1, columnspan=2, sticky="w", pady=4)
        ttk.Entry(sign_row, textvariable=self.v_sign_rel, width=36, state="readonly").pack(
            side="left", padx=(0, 8)
        )
        ttk.Button(sign_row, text="Bild hochladen (PNG/JPG)…", command=self._upload_signature).pack(side="left")

        self.sign_preview_lbl = ttk.Label(f, text="(Keine Vorschau)", relief=tk.GROOVE)
        self.sign_preview_lbl.grid(row=14, column=1, sticky="w", pady=6, ipadx=8, ipady=8)

        self.v_active_me_info = tk.StringVar(value=f"Aktive me.db: {self.me_db_path}")
        ttk.Label(f, textvariable=self.v_active_me_info, foreground="#555555").grid(
            row=15, column=0, columnspan=3, sticky="w", pady=(6, 0)
        )
        ttk.Label(f, text=f"Lokales Log (PC): {DEFAULT_LOG_PATH}", foreground="#555555").grid(
            row=16, column=0, columnspan=3, sticky="w"
        )

    def _browse_dir_into(self, var: tk.StringVar) -> None:
        d = filedialog.askdirectory(parent=self, initialdir=var.get() or str(Path.home()))
        if d:
            var.set(d)
            self._mark_dirty()

    def _choose_template(self) -> None:
        p = filedialog.askopenfilename(
            parent=self,
            title="vorlage.docm auswählen",
            filetypes=[("Word-Vorlage mit Makros", "*.docm"), ("Word-Dokument", "*.docx")],
        )
        if not p:
            return
        self.tpl_path = Path(p)
        self.v_tpl_path.set(p)
        cfg = load_bootstrap()
        cfg["vorlage_path"] = p
        save_bootstrap(cfg)
        self._mark_dirty()
        self.status_var_set(f"Word-Vorlage gesetzt: {self.tpl_path.name}")

    def _upload_signature(self) -> None:
        src = filedialog.askopenfilename(
            parent=self,
            title="Unterschriftenbild wählen (PNG oder JPG)",
            filetypes=[("Bilder", "*.png *.jpg *.jpeg"), ("Alle Dateien", "*.*")],
        )
        if not src:
            return
        try:
            out_png = remove_white_background(
                source_path=src,
                output_dir=self.images_dir,
                output_name="unterschrift.png",
                threshold=240,
                soft_band=20,
            )
            rel_path = f"images/{out_png.name}"
            self.v_sign_rel.set(rel_path)
            self._show_signature_preview(out_png)
            self._mark_dirty()
            self.status_var_set(f"Unterschrift freigestellt & gespeichert: {rel_path}")
        except Exception as exc:
            messagebox.showerror("Fehler beim Bild-Upload", str(exc), parent=self)

    def _show_signature_preview(self, img_path: Path) -> None:
        if not img_path.exists():
            self.sign_preview_lbl.configure(text="(Datei nicht gefunden)", image="")
            return
        img = Image.open(img_path).convert("RGBA")
        img.thumbnail((280, 90))
        self.sign_preview_img = ImageTk.PhotoImage(img)
        self.sign_preview_lbl.configure(image=self.sign_preview_img, text="")

    # ------------------------------------------------------- DB-Pfad-UI
    def _update_db_path_ui(self) -> None:
        self.me_db_path_var.set(str(self.me_db_path))
        self.v_active_me_info.set(f"Aktive me.db: {self.me_db_path}")
        self.v_mail_tpl_info.set(
            f"Mailvorlage erwartet unter: {self.me_db_path.parent / MAIL_TEMPLATE_FILENAME}"
        )

        if self.data_db_path:
            self.db_path_var.set(str(self.data_db_path))
            if is_in_app_tree(self.data_db_path):
                self.local_link_var.set(True)
                self.local_link_chk.grid()
            else:
                self.local_link_var.set(False)
                self.local_link_chk.grid_remove()
        else:
            self.db_path_var.set("(keine data.db verbunden)")
            self.local_link_var.set(False)
            self.local_link_chk.grid_remove()

    def _choose_data_db(self) -> None:
        path_str = filedialog.askopenfilename(
            parent=self,
            title="data.db auswählen",
            initialdir=str(self.data_dir),
            filetypes=[("SQLite Datenbank", "*.db"), ("Alle Dateien", "*.*")],
        )
        if not path_str:
            return
        chosen = Path(path_str)
        if not self.data_db_readonly:
            init_data_db(chosen)
        self.data_db_path = chosen
        cfg = load_bootstrap()
        cfg["data_db_path"] = str(chosen)
        save_bootstrap(cfg)
        self._update_db_path_ui()
        self.stamm_view.reload_data()
        self.status_var_set(f"Verbunden mit {chosen.name} | {APP_VERSION}")

    def _choose_me_db(self) -> None:
        if self.dirty:
            choice = confirm_unsaved_changes(self, action_label="me.db wechseln")
            if choice == "cancel":
                return
            if choice == "save":
                self._save_settings_from_ui()

        path_str = filedialog.asksaveasfilename(
            parent=self,
            title="me.db auswählen oder neu anlegen",
            initialdir=str(self.me_db_path.parent),
            initialfile=self.me_db_path.name,
            defaultextension=".db",
            confirmoverwrite=False,
            filetypes=[("SQLite Datenbank", "*.db"), ("Alle Dateien", "*.*")],
        )
        if not path_str:
            return

        chosen = Path(path_str)
        init_me_db(chosen)
        self.me_db_path = chosen
        self._ensure_settings_table()

        cfg = load_bootstrap()
        cfg["me_db_path"] = str(chosen)
        save_bootstrap(cfg)

        self._load_settings_into_ui()
        self._update_db_path_ui()
        self.dirty = False
        self.status_var_set(f"me.db gewechselt zu {chosen.name} | {APP_VERSION}")
        write_log("INFO", f"me.db gewechselt zu {chosen}")

    def _on_readonly_toggle(self) -> None:
        self.data_db_readonly = bool(self.readonly_var.get())
        cfg = load_bootstrap()
        cfg["data_db_readonly"] = self.data_db_readonly
        save_bootstrap(cfg)
        self.stamm_view.reload_data()

    def _on_local_link_toggle(self) -> None:
        if not self.local_link_var.get() and self.data_db_path:
            if confirm_disconnect_db(self, self.data_db_path.name):
                self.data_db_path = None
                cfg = load_bootstrap()
                cfg.pop("data_db_path", None)
                save_bootstrap(cfg)
                self._update_db_path_ui()
                self.stamm_view.reload_data()
                self.status_var_set(f"data.db getrennt | {APP_VERSION}")
            else:
                self.local_link_var.set(True)

    # ---------------------------------------------------- Laden/Speichern
    def _mark_dirty(self) -> None:
        self.dirty = True

    def _load_settings_into_ui(self) -> None:
        cfg = self._get_me_settings()
        self.v_me_name.set(cfg.get("me_name", ""))
        self.v_me_pos.set(cfg.get("me_pos", ""))
        self.v_me_abt.set(cfg.get("me_abt", ""))
        self.v_me_tel.set(cfg.get("me_tel", ""))
        self.v_me_fax.set(cfg.get("me_fax", "--"))
        self.v_me_mail.set(cfg.get("me_mail", ""))
        self.v_dir_import.set(cfg.get("dir_import", ""))
        self.v_dir_anhang.set(cfg.get("dir_anhang", ""))
        self.v_pdf_dir.set(cfg.get("dir_pdf", ""))
        self.v_num_anhang.set(cfg.get("num_anhang", "0") == "1")
        self.v_center_anhang.set(cfg.get("center_anhang", "0") == "1")

        rel_sign = cfg.get("unterschrift_relpath", "")
        self.v_sign_rel.set(rel_sign)
        if rel_sign:
            self._show_signature_preview(self.images_dir / Path(rel_sign).name)
        else:
            self.sign_preview_lbl.configure(text="(Keine Vorschau)", image="")

        last_imp = cfg.get("last_import_file", "")
        if last_imp:
            self.v_import_file.set(last_imp)
            imp_path = Path(last_imp)
            if imp_path.exists():
                try:
                    self._load_records_from_path(imp_path, activate_serie=False)
                except Exception as exc:
                    write_log("WARN", f"Letzte Tabelle konnte nicht automatisch geladen werden ({imp_path}): {exc}")

    def _save_settings_from_ui(self) -> None:
        self._save_me_settings(
            {
                "me_name": self.v_me_name.get().strip(),
                "me_pos": self.v_me_pos.get().strip(),
                "me_abt": self.v_me_abt.get().strip(),
                "me_tel": self.v_me_tel.get().strip(),
                "me_fax": self.v_me_fax.get().strip(),
                "me_mail": self.v_me_mail.get().strip(),
                "dir_import": self.v_dir_import.get().strip(),
                "dir_anhang": self.v_dir_anhang.get().strip(),
                "dir_pdf": self.v_pdf_dir.get().strip(),
                "num_anhang": "1" if self.v_num_anhang.get() else "0",
                "center_anhang": "1" if self.v_center_anhang.get() else "0",
                "last_import_file": self.v_import_file.get().strip(),
                "unterschrift_relpath": self.v_sign_rel.get().strip(),
            }
        )
        if self.v_tpl_path.get().strip():
            self.tpl_path = Path(self.v_tpl_path.get().strip())
            boot = load_bootstrap()
            boot["vorlage_path"] = str(self.tpl_path)
            save_bootstrap(boot)
        self.dirty = False
        self.status_var_set("Einstellungen in me.db gespeichert.")
        write_log("INFO", "Persönliche Einstellungen in me.db gespeichert.")

    # ------------------------------------ Hintergrund-Worker (Word/Mail)
    def _set_running(self, running: bool) -> None:
        self._is_running = running
        state = tk.DISABLED if running else tk.NORMAL
        self.btn_run.configure(state=state)
        self.btn_save.configure(state=state)
        self.btn_stop.configure(state=tk.NORMAL if running else tk.DISABLED)

    def _request_stop(self) -> None:
        if self._is_running:
            self._stop_event.set()
            self.btn_stop.configure(state=tk.DISABLED)
            self.status_var_set("Stopp angefordert – breche nach aktuellem Durchlauf ab…")
            write_log("INFO", "Abbruch durch Benutzer angefordert.")

    def _run_generation(self) -> None:
        if self._is_running:
            return

        need_word = self.v_out_pdf.get() or self.v_out_print.get()
        need_mail = self.v_out_mail.get()
        if not need_word and not need_mail:
            messagebox.showwarning("Keine Ausgabe", "Bitte PDF, Druck oder Outlook-Versand auswählen.", parent=self)
            return

        if need_word and (not self.tpl_path or not self.tpl_path.exists()):
            messagebox.showwarning(
                "Vorlage fehlt",
                "Bitte im Tab „Profil, Pfade & Unterschrift“ eine gültige vorlage.docm wählen.",
                parent=self,
            )
            return

        pdf_dir = Path(self.v_pdf_dir.get().strip()) if self.v_pdf_dir.get().strip() else None
        if self.v_out_pdf.get() and pdf_dir is None:
            messagebox.showwarning("Kein Zielordner", "Bitte einen PDF-Exportordner auswählen.", parent=self)
            return

        mail_tpl_path = self.me_db_path.parent / MAIL_TEMPLATE_FILENAME
        if need_mail and not mail_tpl_path.exists():
            messagebox.showwarning(
                "Mailvorlage fehlt",
                f"'{MAIL_TEMPLATE_FILENAME}' wurde im Ordner von me.db nicht gefunden:\n{mail_tpl_path}",
                parent=self,
            )
            return

        self._save_settings_from_ui()
        body_text = self.txt_body.get("1.0", "end-1c").strip()
        betreff = self.v_betreff.get().strip()
        datum = self.v_datum.get().strip()
        anlage_names = ", ".join(p.stem for p in self.attachments)

        base_data = {
            "bm_Bearbeiter": self.v_me_name.get().strip(),
            "bm_GrussName": self.v_me_name.get().strip(),
            "bm_Position": self.v_me_pos.get().strip(),
            "bm_Abteilung": self.v_me_abt.get().strip(),
            "bm_Telefon": self.v_me_tel.get().strip(),
            "bm_Fax": self.v_me_fax.get().strip() or "--",
            "bm_EMail": self.v_me_mail.get().strip(),
            "bm_Datum": datum,
            "bm_Betreff": betreff,
            "bm_Text": body_text,
            "bm_Anlage": f"Anlage: {anlage_names}" if anlage_names else "",
            "bm_Anlagen": f"Anlage: {anlage_names}" if anlage_names else "",
            "bm_neuerPreis": "",
            "bm_AlterPreis": "",
            "bm_Steigerung_Prozent": "",
        }

        jobs: list[tuple[str, dict[str, str], str]] = []
        if self.v_use_serie.get():
            if not self.records:
                messagebox.showwarning(
                    "Keine Daten", "Im Serienbrief-Modus bitte zuerst eine CSV/Excel-Datei laden.", parent=self
                )
                return
            chosen = [rec for i, rec in enumerate(self.records) if i in self.selected_indices]
            if not chosen:
                messagebox.showwarning("Keine Auswahl", "Bitte mindestens einen Datensatz ankreuzen (☑).", parent=self)
                return
            for rec in chosen:
                d = dict(base_data)
                d["bm_Anschrift"] = build_address_block(rec)
                d["bm_Anrede"] = build_salutation(rec)
                d["bm_neuerPreis"] = format_eur(pick_value(rec, "NeuerPreis", "Neuer Preis", "bm_neuerPreis"))
                d["bm_AlterPreis"] = format_eur(pick_value(rec, "AlterPreis", "Alter Preis", "bm_AlterPreis"))
                d["bm_Steigerung_Prozent"] = format_percent(
                    pick_value(rec, "Steigerung_Prozent", "Steigerung", "Erhoehung", "bm_Steigerung_Prozent")
                )
                label = pick_value(rec, "Firma", "Person", "Name", "Nachname", "Vorname") or "Empfaenger"
                mail_to = pick_value(rec, "Mail", "EMail", "E-Mail")
                d["bm_Mail"] = mail_to
                jobs.append((label, d, mail_to))
        else:
            d = dict(base_data)
            lines = [
                self.v_firma.get().strip(),
                self.v_person.get().strip(),
                self.v_abteilung_e.get().strip(),
                self.v_strasse.get().strip(),
                self.v_plz_ort.get().strip(),
            ]
            d["bm_Anschrift"] = "\r".join([ln for ln in lines if ln])
            d["bm_Anrede"] = self.v_anrede.get().strip()
            mail_to = self.v_mail_to.get().strip()
            d["bm_Mail"] = mail_to
            label = self.v_firma.get().strip() or self.v_person.get().strip() or "Einzelbrief"
            jobs.append((label, d, mail_to))

        self._stop_event.clear()
        self.progress.configure(maximum=len(jobs), value=0)
        self._set_running(True)

        worker = threading.Thread(
            target=self._generation_worker,
            args=(
                jobs,
                self.tpl_path,
                pdf_dir,
                self.v_out_pdf.get(),
                self.v_out_print.get(),
                need_mail,
                mail_tpl_path,
                list(self.attachments),
                self.v_num_anhang.get(),
                self.v_center_anhang.get(),
                self.v_use_serie.get(),
                betreff,
                datum,
                self._stop_event,
                self._job_queue,
            ),
            daemon=True,
        )
        worker.start()

    @staticmethod
    def _generation_worker(
        jobs: list[tuple[str, dict[str, str], str]],
        tpl_path: Path | None,
        pdf_dir: Path | None,
        out_pdf: bool,
        out_print: bool,
        need_mail: bool,
        mail_tpl_path: Path,
        attachments: list[Path],
        number_attachments: bool,
        center_attachments: bool,
        is_serie: bool,
        betreff: str,
        datum: str,
        stop_evt: threading.Event,
        out_q: queue.Queue[tuple[str, Any]],
    ) -> None:
        done_count = 0
        try:
            need_word = out_pdf or out_print
            word_ctx = WordEngine(tpl_path) if (need_word and tpl_path) else None
            if word_ctx is not None:
                word_ctx.__enter__()
            try:
                for idx, (label, d, mail_to) in enumerate(jobs, start=1):
                    if stop_evt.is_set():
                        out_q.put(("stopped", (done_count, len(jobs))))
                        return

                    out_q.put(("status", f"Verarbeite {idx}/{len(jobs)}: {label} …"))
                    prefix = f"{idx:03d}_" if is_serie else ""
                    fname = sanitize_filename(f"{prefix}{betreff}_{label}_{datum}") + ".pdf"
                    pdf_path = (pdf_dir / fname) if (pdf_dir and out_pdf) else None

                    if word_ctx is not None:
                        word_ctx.generate_letter(
                            data=d,
                            attachments=attachments,
                            number_attachments=number_attachments,
                            center_attachments=center_attachments,
                            pdf_output=pdf_path,
                            print_job=out_print,
                        )

                    if need_mail:
                        send_outlook_template_mail(
                            template_oft=mail_tpl_path,
                            mail_to=mail_to,
                            subject=betreff,
                            placeholders=d,
                            attachments=attachments,
                        )

                    done_count += 1
                    out_q.put(("progress", done_count))
                    write_log("INFO", f"Verarbeitet ({idx}/{len(jobs)}): {pdf_path or label} | Mail={need_mail}")
            finally:
                if word_ctx is not None:
                    word_ctx.__exit__(None, None, None)

            out_q.put(("done", done_count))
        except Exception as exc:
            write_log("ERROR", f"Ausführung fehlgeschlagen: {exc}")
            out_q.put(("error", str(exc)))

    def _poll_job_queue(self) -> None:
        try:
            while True:
                kind, payload = self._job_queue.get_nowait()
                if kind == "status":
                    self.status_var_set(payload)
                elif kind == "progress":
                    self.progress.configure(value=payload)
                elif kind == "stopped":
                    done_n, total_n = payload
                    self._set_running(False)
                    self.status_var_set(f"Gestoppt: {done_n} von {total_n} erledigt.")
                    messagebox.showinfo("Gestoppt", f"Vorgang gestoppt ({done_n} von {total_n} erledigt).", parent=self)
                elif kind == "done":
                    self._set_running(False)
                    self.status_var_set(f"Fertig: {payload} Eintrag/Einträge verarbeitet.")
                    messagebox.showinfo("Fertig", f"{payload} Eintrag/Einträge erfolgreich verarbeitet.", parent=self)
                elif kind == "error":
                    self._set_running(False)
                    self.status_var_set("Fehler aufgetreten (Details in pc.log).")
                    messagebox.showerror("Fehler", payload, parent=self)
        except queue.Empty:
            pass
        self.after(100, self._poll_job_queue)

    # ------------------------------------------------------------ Beenden
    def _on_exit(self) -> None:
        if self._is_running:
            self._stop_event.set()
        if self.dirty:
            choice = confirm_unsaved_changes(self, action_label="Beenden")
            if choice == "cancel":
                return
            if choice == "save":
                self._save_settings_from_ui()
        self.destroy()


if __name__ == "__main__":
    try:
        app = DokuDingsApp()
        app.mainloop()
    except Exception as exc:
        tb = traceback.format_exc()
        write_log("FATAL", f"{exc}\n{tb}")
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Startfehler", f"{exc}\n\nDetails in:\n{DEFAULT_LOG_PATH}")
            root.destroy()
        except Exception:
            pass
