from __future__ import annotations

import datetime
import queue
import sqlite3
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

PLACEHOLDERS = [
    "[bm_Anschrift]",
    "[bm_Anrede]",
    "[bm_Datum]",
    "[bm_Betreff]",
    "[bm_Text]",
    "[bm_Anlage]",
    "[bm_Anlagen]",
    "[bm_Bearbeiter]",
    "[bm_GrussName]",
    "[bm_Position]",
    "[bm_Abteilung]",
    "[bm_Telefon]",
    "[bm_Fax]",
    "[bm_EMail]",
    "[bm_AlterPreis]",
    "[bm_neuerPreis]",
    "[bm_Steigerung_Prozent]",
    "[bm_Unterschrift]",
]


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
        self.data_db_readonly: bool = bool(cfg.get("data_db_readonly", True))
        if "data_db_readonly" not in cfg:
            cfg["data_db_readonly"] = True
            save_bootstrap(cfg)
        if self.data_db_path and self.data_db_path.exists() and not self.data_db_readonly:
            init_data_db(self.data_db_path)

        saved_tpl = cfg.get("vorlage_path")
        self.tpl_path: Path | None = Path(saved_tpl) if saved_tpl else None

        # Serienbrief-Zustand
        self.records: list[dict[str, Any]] = []
        self.visible_indices: list[int] = []
        self.selected_indices: set[int] = set()
        self.column_filters: dict[str, set[str]] = {}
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
        self._init_source_mode()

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
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=(10, 4))

        self.tab_einzel = ttk.Frame(self.notebook, padding=10)
        self.tab_serie = ttk.Frame(self.notebook, padding=10)
        self.tab_stamm = ttk.Frame(self.notebook, padding=4)
        self.tab_anhang = ttk.Frame(self.notebook, padding=10)
        self.tab_cfg = ttk.Frame(self.notebook, padding=10)

        self.notebook.add(self.tab_einzel, text="Einzelbrief")
        self.notebook.add(self.tab_serie, text="Serienbrief")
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

        self.notebook.bind("<<NotebookTabChanged>>", lambda _e: self._on_tab_changed())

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

        add_footer(self)
        self._sync_footer_actions()

    def _on_tab_changed(self) -> None:
        self._sync_footer_actions()
        current_tab = self.notebook.select()
        if current_tab == str(self.tab_serie) and self.v_source_mode.get() == "Datenbank (data.db)":
            self._load_records_from_db()
        elif current_tab == str(self.tab_anhang):
            self._refresh_mail_tpl_hint()

    def _sync_footer_actions(self) -> None:
        current_tab = self.notebook.select()
        is_cfg = current_tab == str(self.tab_cfg)
        if is_cfg:
            if not self.btn_save.winfo_manager():
                self.btn_save.pack(side=tk.RIGHT, padx=(6, 0), before=self.btn_stop)
        else:
            if self.btn_save.winfo_manager():
                self.btn_save.pack_forget()

        has_output = bool(self.v_out_pdf.get() or self.v_out_print.get() or self.v_out_mail.get())
        if self._is_running:
            self.btn_run.configure(state=tk.DISABLED)
        else:
            self.btn_run.configure(state=tk.NORMAL if has_output else tk.DISABLED)

    def status_var_set(self, msg: str) -> None:
        if hasattr(self, "status_var"):
            self.status_var.set(msg)

    # ------------------------------------------------------ Tab 1: Einzelbrief
    def _build_tab_einzel(self) -> None:
        f = self.tab_einzel
        f.columnconfigure(0, weight=1)
        f.rowconfigure(2, weight=1)

        self.v_einzel_aktiv = tk.BooleanVar(value=False)
        self.v_firma = tk.StringVar()
        self.v_person = tk.StringVar()
        self.v_abteilung_e = tk.StringVar()
        self.v_strasse = tk.StringVar()
        self.v_plz_ort = tk.StringVar()
        self.v_anrede = tk.StringVar(value="Sehr geehrte Damen und Herren,")
        self.v_datum = tk.StringVar(value=datetime.date.today().strftime("%d. %B %Y"))
        self.v_betreff = tk.StringVar()
        self.v_mail_to = tk.StringVar()

        top = ttk.Frame(f)
        top.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        ttk.Checkbutton(
            top,
            text="Einzelbrief-Empfänger aktiv",
            variable=self.v_einzel_aktiv,
            command=self._on_einzel_toggle,
        ).pack(side="left")
        self.btn_einzel_dialog = ttk.Button(
            top, text="Empfänger / Briefdaten bearbeiten…", command=self._open_einzel_dialog, state=tk.DISABLED
        )
        self.btn_einzel_dialog.pack(side="left", padx=(10, 0))

        self.lbl_einzel_summary = ttk.Label(
            f, text="Einzelbrief aus – im Serienbrief-Tab wird die gewählte Quelle genutzt.", foreground="#555555"
        )
        self.lbl_einzel_summary.grid(row=1, column=0, sticky="w", pady=(0, 6))

        body_box = ttk.LabelFrame(f, text="Brieftext / Mailtext", padding=8)
        body_box.grid(row=2, column=0, sticky="nsew")
        body_box.columnconfigure(0, weight=1)
        body_box.rowconfigure(1, weight=1)

        body_hdr = ttk.Frame(body_box)
        body_hdr.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        ttk.Label(body_hdr, text="Text (Platzhalter wie [bm_neuerPreis] oder [bm_Unterschrift] nutzbar):").pack(
            side="left"
        )
        ttk.Button(body_hdr, text="Text aus .docx / .txt laden…", command=self._import_body_text).pack(side="right")
        ttk.Button(body_hdr, text="Platzhalter einfügen…", command=self._open_placeholder_menu).pack(
            side="right", padx=(0, 6)
        )

        self.txt_body = scrolledtext.ScrolledText(body_box, height=14, wrap="word")
        self.txt_body.grid(row=1, column=0, sticky="nsew")

    def _on_einzel_toggle(self) -> None:
        active = bool(self.v_einzel_aktiv.get())
        self.btn_einzel_dialog.configure(state=tk.NORMAL if active else tk.DISABLED)
        if active:
            self._update_einzel_summary()
        else:
            self.lbl_einzel_summary.configure(text="Einzelbrief aus – im Serienbrief-Tab wird die gewählte Quelle genutzt.")

    def _update_einzel_summary(self) -> None:
        parts = [
            p
            for p in (
                self.v_firma.get().strip(),
                self.v_person.get().strip(),
                self.v_plz_ort.get().strip(),
                self.v_betreff.get().strip(),
            )
            if p
        ]
        txt = " | ".join(parts) if parts else "Noch keine Empfängerdaten gepflegt."
        self.lbl_einzel_summary.configure(text=f"Aktiv: {txt}")

    def _open_einzel_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Einzelbrief – Empfänger & Briefdaten")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("540x360")

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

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
        for idx, (label, var) in enumerate(fields):
            ttk.Label(frm, text=label).grid(row=idx, column=0, sticky="w", pady=3, padx=(0, 8))
            ttk.Entry(frm, textvariable=var).grid(row=idx, column=1, sticky="ew", pady=3)

        btns = ttk.Frame(dlg, padding=(12, 0, 12, 12))
        btns.pack(fill=tk.X)
        ttk.Button(
            btns,
            text="Übernehmen",
            command=lambda: (self._update_einzel_summary(), dlg.destroy()),
        ).pack(side=tk.RIGHT)

    def _open_placeholder_menu(self) -> None:
        menu = tk.Menu(self, tearoff=0)
        for ph in PLACEHOLDERS:
            menu.add_command(label=ph, command=lambda p=ph: self.txt_body.insert(tk.INSERT, p))
        menu.tk_popup(self.winfo_pointerx(), self.winfo_pointery())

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

        self.v_source_mode = tk.StringVar(value="CSV / Excel-Datei")
        self.v_import_file = tk.StringVar()
        self.v_filter_col = tk.StringVar(value="Alle Spalten")
        self.v_filter_text = tk.StringVar()

        top_bar = ttk.Frame(f)
        top_bar.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, 6))

        ttk.Label(top_bar, text="Quelle:").pack(side="left", padx=(0, 6))
        self.cmb_source = ttk.Combobox(
            top_bar,
            textvariable=self.v_source_mode,
            state="readonly",
            width=24,
            values=["Datenbank (data.db)", "CSV / Excel-Datei"],
        )
        self.cmb_source.pack(side="left", padx=(0, 10))
        self.cmb_source.bind("<<ComboboxSelected>>", lambda _e: self._on_source_mode_changed())
        ttk.Label(
            top_bar,
            text="Einzel- oder Serienversand richtet sich nach den angekreuzten Zeilen (oder Einzelbrief-Haken).",
            foreground="#555555",
        ).pack(side="left")

        self.lbl_file = ttk.Label(f, text="CSV/Excel-Datei:")
        self.lbl_file.grid(row=1, column=0, sticky="w", padx=(0, 8))
        self.ent_file = ttk.Entry(f, textvariable=self.v_import_file)
        self.ent_file.grid(row=1, column=1, sticky="ew")
        self.btn_import_file = ttk.Button(f, text="Importieren…", command=self._browse_import_file)
        self.btn_import_file.grid(row=1, column=2, padx=(6, 0))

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
        ttk.Label(sel_bar, text="Klick auf Zeile schaltet ☑ / ☐ · Spaltenkopf öffnet Filter.").pack(side="left")

        tree_wrap = ttk.Frame(f)
        tree_wrap.grid(row=4, column=0, columnspan=3, sticky="nsew")
        tree_wrap.columnconfigure(0, weight=1)
        tree_wrap.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(tree_wrap, show="tree headings", height=12)
        self.tree.heading("#0", text="Aktiv")
        self.tree.column("#0", width=62, minwidth=62, stretch=False, anchor="center")
        self.tree.grid(row=0, column=0, sticky="nsew")

        ysb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        xsb = ttk.Scrollbar(tree_wrap, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")

        self.tree.bind("<ButtonRelease-1>", self._on_tree_click)
        self.tree.bind("<Button-3>", self._on_header_right_click)

        self.var_rec_count = tk.StringVar(value="Keine Datensätze geladen.")
        ttk.Label(f, textvariable=self.var_rec_count).grid(row=5, column=0, columnspan=3, sticky="w", pady=(4, 0))

    def _init_source_mode(self) -> None:
        if self.data_db_path and self.data_db_path.exists():
            self.v_source_mode.set("Datenbank (data.db)")
            self._apply_source_visibility()
            self._load_records_from_db()
        else:
            self.v_source_mode.set("CSV / Excel-Datei")
            self._apply_source_visibility()

    def _on_source_mode_changed(self) -> None:
        mode = self.v_source_mode.get()
        if mode == "Datenbank (data.db)" and (not self.data_db_path or not self.data_db_path.exists()):
            messagebox.showinfo(
                "Keine data.db verbunden",
                "Es ist keine data.db verbunden. Wechsle auf CSV / Excel-Datei.",
                parent=self,
            )
            self.v_source_mode.set("CSV / Excel-Datei")
            self._apply_source_visibility()
            return

        self._apply_source_visibility()
        if self.v_source_mode.get() == "Datenbank (data.db)":
            self._load_records_from_db()
        else:
            imp_path = Path(self.v_import_file.get().strip()) if self.v_import_file.get().strip() else None
            if imp_path and imp_path.exists():
                self._load_records_from_path(imp_path, activate_serie=True)
            else:
                self.records = []
                self.visible_indices = []
                self.selected_indices.clear()
                self.column_filters.clear()
                self._populate_tree()
                self._update_rec_count_label()

    def _apply_source_visibility(self) -> None:
        is_db = self.v_source_mode.get() == "Datenbank (data.db)"
        if is_db:
            self.lbl_file.grid_remove()
            self.ent_file.grid_remove()
            self.btn_import_file.grid_remove()
        else:
            self.lbl_file.grid()
            self.ent_file.grid()
            self.btn_import_file.grid()

    def _load_records_from_db(self) -> None:
        if not self.data_db_path or not self.data_db_path.exists():
            return
        conn = connect_sqlite(self.data_db_path)
        try:
            conn.row_factory = sqlite3.Row
            cols_info = {str(r["name"]) for r in conn.execute("PRAGMA table_info(kunden)").fetchall()}

            def col_expr(name: str, alias: str) -> str:
                return f"{name} AS {alias}" if name in cols_info else f"'' AS {alias}"

            order_by = "Firma COLLATE NOCASE, id" if "firma" in cols_info else "id"
            sql = f"""
                SELECT
                    {col_expr("extern_key", "extern_key")},
                    {col_expr("firma", "Firma")},
                    {col_expr("person", "Person")},
                    {col_expr("abteilung", "Zusatz")},
                    {col_expr("strasse", "Strasse")},
                    {col_expr("plz", "PLZ")},
                    {col_expr("ort", "Ort")},
                    {col_expr("region", "Region")},
                    {col_expr("telefon", "Telefon")},
                    {col_expr("mail", "Mail")},
                    {col_expr("klasse_code", "Klasse")},
                    {col_expr("kategorie", "Kategorie")},
                    {col_expr("sendung_aktiv", "Aktiv")},
                    {col_expr("alter_preis", "AlterPreis")},
                    {col_expr("kostensteigerung_pct", "Kostensteigerung_Pct")},
                    {col_expr("steigerung_prozent", "Steigerung_Prozent")},
                    {col_expr("neuer_preis", "NeuerPreis")},
                    {col_expr("differenz", "Differenz")},
                    {col_expr("hinweis", "Hinweis")}
                FROM kunden
                ORDER BY {order_by}
            """
            rows = conn.execute(sql).fetchall()
            self.records = [dict(r) for r in rows]
        finally:
            conn.close()

        self.column_filters.clear()
        self.selected_indices = set(range(len(self.records)))
        self.visible_indices = list(range(len(self.records)))
        cols = list(self.records[0].keys()) if self.records else []
        self.cmb_filter_col["values"] = ["Alle Spalten"] + cols
        self.v_filter_col.set("Alle Spalten")
        self.v_filter_text.set("")
        self._populate_tree()
        self._update_rec_count_label()
        self.status_var_set(f"Quelle: data.db ({len(self.records)} Kunden)")

    def _update_rec_count_label(self) -> None:
        if not self.records:
            self.var_rec_count.set("Keine Datensätze geladen.")
            return
        active_col_filters = sum(1 for s in self.column_filters.values() if s)
        flt_info = f" | Spaltenfilter aktiv: {active_col_filters}" if active_col_filters else ""
        self.var_rec_count.set(
            f"{len(self.selected_indices)} von {len(self.records)} ausgewählt | "
            f"Angezeigt: {len(self.visible_indices)}{flt_info}"
        )

    def _clear_filter(self) -> None:
        self.v_filter_col.set("Alle Spalten")
        self.v_filter_text.set("")
        self.column_filters.clear()
        self._apply_filter()

    def _apply_filter(self) -> None:
        if not self.records:
            self.visible_indices = []
            self._populate_tree()
            self._update_rec_count_label()
            return
        col = self.v_filter_col.get()
        needle = self.v_filter_text.get().strip().lower()

        matched: list[int] = []
        for idx, rec in enumerate(self.records):
            if needle:
                if col == "Alle Spalten":
                    if not any(needle in str(v).lower() for v in rec.values()):
                        continue
                else:
                    if needle not in str(rec.get(col, "")).lower():
                        continue

            col_ok = True
            for f_col, allowed in self.column_filters.items():
                if not allowed:
                    continue
                val = str(rec.get(f_col) or "").strip() or "(Leer)"
                if val not in allowed:
                    col_ok = False
                    break
            if col_ok:
                matched.append(idx)

        self.visible_indices = matched
        self._populate_tree()
        self._update_rec_count_label()

    def _on_header_right_click(self, event) -> None:
        if self.tree.identify_region(event.x, event.y) != "heading" or not self.records:
            return
        col_id = self.tree.identify_column(event.x)
        if col_id == "#0":
            return
        try:
            col_idx = int(col_id.replace("#", "")) - 1
        except ValueError:
            return
        cols = list(self.tree["columns"])
        if 0 <= col_idx < len(cols):
            self._open_column_filter_popup(cols[col_idx], event.x_root, event.y_root)

    def _open_column_filter_popup(self, col_name: str, x_root: int, y_root: int) -> None:
        values = sorted({str(r.get(col_name) or "").strip() or "(Leer)" for r in self.records})
        active_set = set(self.column_filters.get(col_name, set()))

        win = tk.Toplevel(self)
        win.title(f"Filter: {col_name}")
        win.transient(self)
        win.geometry(f"280x360+{x_root}+{y_root}")

        frm = ttk.Frame(win, padding=8)
        frm.pack(fill=tk.BOTH, expand=True)

        canvas = tk.Canvas(frm, highlightthickness=0)
        sb = ttk.Scrollbar(frm, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        vars_map: dict[str, tk.BooleanVar] = {}
        for val in values:
            checked = (not active_set) or (val in active_set)
            v = tk.BooleanVar(value=checked)
            vars_map[val] = v
            ttk.Checkbutton(inner, text=val, variable=v).pack(anchor="w")

        btns = ttk.Frame(win, padding=8)
        btns.pack(fill=tk.X)

        def reset_col() -> None:
            self.column_filters.pop(col_name, None)
            win.destroy()
            self._update_headers()
            self._apply_filter()

        def apply_col() -> None:
            chosen = {val for val, v in vars_map.items() if v.get()}
            if len(chosen) == len(values) or not chosen:
                self.column_filters.pop(col_name, None)
            else:
                self.column_filters[col_name] = chosen
            win.destroy()
            self._update_headers()
            self._apply_filter()

        ttk.Button(btns, text="Alle", command=reset_col).pack(side="left")
        ttk.Button(btns, text="Übernehmen", command=apply_col).pack(side="right")

    def _update_headers(self) -> None:
        cols = list(self.tree["columns"])
        for c in cols:
            label = f"{c} ▾" if c in self.column_filters else c
            self.tree.heading(
                c,
                text=label,
                command=lambda col=c: self._open_column_filter_popup(col, self.winfo_pointerx(), self.winfo_pointery()),
            )

    def _on_tree_click(self, event) -> None:
        if self.tree.identify_region(event.x, event.y) == "heading":
            return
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
        self.column_filters.clear()
        self.selected_indices = set(range(len(self.records)))
        self.visible_indices = list(range(len(self.records)))
        cols = list(self.records[0].keys()) if self.records else []
        self.cmb_filter_col["values"] = ["Alle Spalten"] + cols
        self.v_filter_col.set("Alle Spalten")
        self.v_filter_text.set("")
        self._populate_tree()
        if activate_serie:
            self.v_einzel_aktiv.set(False)
            self._on_einzel_toggle()
        self._update_rec_count_label()
        write_log("INFO", f"{len(self.records)} Datensätze importiert aus {file_path}")

    def _browse_import_file(self) -> None:
        init_dir = self.v_dir_import.get() or str(Path.home())
        p = filedialog.askopenfilename(
            parent=self,
            initialdir=init_dir,
            filetypes=[("Tabellen (CSV/Excel)", "*.csv *.xlsx *.xlsm *.xltx"), ("Alle Dateien", "*.*")],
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
        self.tree.column("#0", width=62, minwidth=62, stretch=False, anchor="center")
        self._update_headers()
        for c in cols:
            self.tree.column(c, width=135, anchor="w", stretch=False)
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
        ttk.Checkbutton(opts, text="Als PDF speichern", variable=self.v_out_pdf, command=self._sync_footer_actions).pack(
            side="left", padx=(0, 16)
        )
        ttk.Checkbutton(
            opts, text="Direkt drucken", variable=self.v_out_print, command=self._sync_footer_actions
        ).pack(side="left", padx=(0, 16))
        ttk.Checkbutton(
            opts,
            text="Direkt per Outlook senden (zentrale .oft)",
            variable=self.v_out_mail,
            command=self._sync_footer_actions,
        ).pack(side="left")

        self.v_mail_tpl_info = tk.StringVar(value="")
        ttk.Label(f, textvariable=self.v_mail_tpl_info, foreground="#555555").grid(
            row=6, column=0, columnspan=3, sticky="w", pady=(8, 0)
        )
        self._refresh_mail_tpl_hint()

    def _resolve_mail_template_path(self) -> Path:
        custom = self.v_mail_tpl_path.get().strip() if hasattr(self, "v_mail_tpl_path") else ""
        if custom:
            return Path(custom)
        if self.data_db_path:
            candidate = self.data_db_path.parent / MAIL_TEMPLATE_FILENAME
            if candidate.exists():
                return candidate
        bundled = resource_path(MAIL_TEMPLATE_FILENAME)
        if bundled.exists():
            return bundled
        if self.data_db_path:
            return self.data_db_path.parent / MAIL_TEMPLATE_FILENAME
        return self.me_db_path.parent / MAIL_TEMPLATE_FILENAME

    def _resolve_signature_path(self) -> Path | None:
        rel_sign = self.v_sign_rel.get().strip()
        if not rel_sign:
            return None
        p_rel = Path(rel_sign)
        if p_rel.is_absolute() and p_rel.exists():
            return p_rel
        candidates = [
            self.images_dir / p_rel.name,
            self.me_db_path.parent / p_rel,
            self.me_db_path.parent / "images" / p_rel.name,
            resource_path(rel_sign),
        ]
        for c in candidates:
            if c.exists():
                return c
        return None

    def _refresh_mail_tpl_hint(self) -> None:
        if hasattr(self, "v_mail_tpl_info"):
            resolved = self._resolve_mail_template_path()
            state_txt = "vorhanden" if resolved.exists() else "nicht gefunden"
            self.v_mail_tpl_info.set(f"Aktive Mailvorlage ({state_txt}): {resolved}")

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
            text="Nur lesend öffnen (Abteilungs-Share – wirkt sofort beim Speichern)",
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

        self.me_db_path_var = tk.StringVar(value=str(self.me_db_path))
        ttk.Label(db_box, text="me.db:").grid(row=2, column=0, sticky="w", padx=(0, 6), pady=(8, 0))
        ttk.Entry(db_box, textvariable=self.me_db_path_var, state="readonly").grid(
            row=2, column=1, sticky="ew", padx=(0, 6), pady=(8, 0)
        )
        ttk.Button(db_box, text="me.db wählen…", command=self._choose_me_db).grid(row=2, column=2, pady=(8, 0))

        self.v_me_name = tk.StringVar()
        self.v_me_pos = tk.StringVar()
        self.v_me_abt = tk.StringVar()
        self.v_me_tel = tk.StringVar()
        self.v_me_fax = tk.StringVar()
        self.v_me_mail = tk.StringVar()
        self.v_dir_import = tk.StringVar()
        self.v_dir_anhang = tk.StringVar()
        self.v_tpl_path = tk.StringVar(value=str(self.tpl_path) if self.tpl_path else "")
        self.v_mail_tpl_path = tk.StringVar()
        self.v_sign_rel = tk.StringVar()

        ttk.Label(f, text="Persönlicher Briefkopf-Block (me.db) & zentrale Vorlagen", font=("Segoe UI", 9, "bold")).grid(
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
            ("Zentrale Mailvorlage (.oft):", self.v_mail_tpl_path),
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
                ttk.Button(f, text="…", width=4, command=self._choose_template).grid(row=idx, column=2, padx=(6, 0))
            elif "Mailvorlage" in label:
                ttk.Button(f, text="…", width=4, command=self._choose_mail_template).grid(
                    row=idx, column=2, padx=(6, 0)
                )

        ttk.Separator(f, orient="horizontal").grid(row=13, column=0, columnspan=3, sticky="ew", pady=10)
        ttk.Label(f, text="Unterschrift (images/):").grid(row=14, column=0, sticky="w", pady=4, padx=(0, 8))
        sign_row = ttk.Frame(f)
        sign_row.grid(row=14, column=1, columnspan=2, sticky="w", pady=4)
        ttk.Entry(sign_row, textvariable=self.v_sign_rel, width=36, state="readonly").pack(side="left", padx=(0, 8))
        ttk.Button(sign_row, text="Bild hochladen (PNG/JPG)…", command=self._upload_signature).pack(side="left")

        self.sign_preview_lbl = ttk.Label(f, text="(Keine Vorschau)", relief=tk.GROOVE)
        self.sign_preview_lbl.grid(row=15, column=1, sticky="w", pady=6, ipadx=8, ipady=8)

        self.v_active_me_info = tk.StringVar(value=f"Aktive me.db: {self.me_db_path}")
        ttk.Label(f, textvariable=self.v_active_me_info, foreground="#555555").grid(
            row=16, column=0, columnspan=3, sticky="w", pady=(6, 0)
        )
        ttk.Label(f, text=f"Lokales Log (PC): {DEFAULT_LOG_PATH}", foreground="#555555").grid(
            row=17, column=0, columnspan=3, sticky="w"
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

    def _choose_mail_template(self) -> None:
        fallback_dir = self.data_db_path.parent if self.data_db_path else self.me_db_path.parent
        init_dir = (
            str(Path(self.v_mail_tpl_path.get()).parent)
            if self.v_mail_tpl_path.get().strip()
            else str(fallback_dir)
        )
        p = filedialog.askopenfilename(
            parent=self,
            initialdir=init_dir,
            title="Zentrale Outlook-Mailvorlage (.oft) wählen",
            filetypes=[("Outlook-Vorlage", "*.oft"), ("Alle Dateien", "*.*")],
        )
        if p:
            self.v_mail_tpl_path.set(p)
            self._mark_dirty()
            self._refresh_mail_tpl_hint()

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
        self._refresh_mail_tpl_hint()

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
        self.v_source_mode.set("Datenbank (data.db)")
        self._apply_source_visibility()
        self._load_records_from_db()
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
        self._mark_dirty()

    def _on_local_link_toggle(self) -> None:
        if not self.local_link_var.get() and self.data_db_path:
            if confirm_disconnect_db(self, self.data_db_path.name):
                self.data_db_path = None
                cfg = load_bootstrap()
                cfg.pop("data_db_path", None)
                save_bootstrap(cfg)
                self._update_db_path_ui()
                self.stamm_view.reload_data()
                if self.v_source_mode.get() == "Datenbank (data.db)":
                    self.v_source_mode.set("CSV / Excel-Datei")
                    self._apply_source_visibility()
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
        self.v_mail_tpl_path.set(cfg.get("mail_template_path", ""))
        self.v_num_anhang.set(cfg.get("num_anhang", "0") == "1")
        self.v_center_anhang.set(cfg.get("center_anhang", "0") == "1")

        rel_sign = cfg.get("unterschrift_relpath", "")
        self.v_sign_rel.set(rel_sign)
        resolved_sign = self._resolve_signature_path()
        if resolved_sign:
            self._show_signature_preview(resolved_sign)
        else:
            self.sign_preview_lbl.configure(text="(Keine Vorschau)", image="")

        last_imp = cfg.get("last_import_file", "")
        if last_imp:
            self.v_import_file.set(last_imp)
            if self.v_source_mode.get() == "CSV / Excel-Datei":
                imp_path = Path(last_imp)
                if imp_path.exists():
                    try:
                        self._load_records_from_path(imp_path, activate_serie=True)
                    except Exception as exc:
                        write_log("WARN", f"Letzte Tabelle konnte nicht automatisch geladen werden ({imp_path}): {exc}")

        self._refresh_mail_tpl_hint()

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
                "mail_template_path": self.v_mail_tpl_path.get().strip(),
                "num_anhang": "1" if self.v_num_anhang.get() else "0",
                "center_anhang": "1" if self.v_center_anhang.get() else "0",
                "last_import_file": self.v_import_file.get().strip(),
                "unterschrift_relpath": self.v_sign_rel.get().strip(),
            }
        )

        self.data_db_readonly = bool(self.readonly_var.get())
        boot = load_bootstrap()
        boot["data_db_readonly"] = self.data_db_readonly
        if self.v_tpl_path.get().strip():
            self.tpl_path = Path(self.v_tpl_path.get().strip())
            boot["vorlage_path"] = str(self.tpl_path)
        save_bootstrap(boot)

        if self.data_db_path and self.data_db_path.exists() and not self.data_db_readonly:
            init_data_db(self.data_db_path)

        self._update_db_path_ui()
        self.stamm_view.reload_data()
        self.dirty = False
        ro_txt = "READ-ONLY" if self.data_db_readonly else "Schreibzugriff aktiv"
        self.status_var_set(f"Einstellungen gespeichert ({ro_txt}).")
        write_log("INFO", f"Persönliche Einstellungen in me.db gespeichert | data.db read_only={self.data_db_readonly}")

    # ------------------------------------ Hintergrund-Worker (Word/Mail)
    def _set_running(self, running: bool) -> None:
        self._is_running = running
        state = tk.DISABLED if running else tk.NORMAL
        self.btn_save.configure(state=state)
        self.btn_stop.configure(state=tk.NORMAL if running else tk.DISABLED)
        self._sync_footer_actions()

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

        mail_tpl_path = self._resolve_mail_template_path()
        if need_mail and not mail_tpl_path.exists():
            messagebox.showwarning(
                "Mailvorlage fehlt",
                f"Die Mailvorlage wurde nicht gefunden:\n{mail_tpl_path}",
                parent=self,
            )
            return

        self._save_settings_from_ui()
        signature_path = self._resolve_signature_path()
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
        is_serie = not self.v_einzel_aktiv.get()

        if is_serie:
            if not self.records:
                messagebox.showwarning(
                    "Keine Daten", "Bitte zuerst Daten laden (data.db oder CSV/Excel).", parent=self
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
                is_serie and len(jobs) > 1,
                betreff,
                datum,
                signature_path,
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
        use_prefix: bool,
        betreff: str,
        datum: str,
        signature_path: Path | None,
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
                    prefix = f"{idx:03d}_" if use_prefix else ""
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
                            signature_path=signature_path,
                        )

                    if need_mail:
                        send_outlook_template_mail(
                            template_oft=mail_tpl_path,
                            mail_to=mail_to,
                            subject=betreff,
                            placeholders=d,
                            attachments=attachments,
                            signature_path=signature_path,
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
