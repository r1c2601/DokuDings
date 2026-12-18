from __future__ import annotations

import csv
import datetime
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Any

from db_core import connect_sqlite, init_data_db
from ui_dialogs import confirm_unsaved_changes

COLUMNS = [
    ("id", "ID", 55),
    ("extern_key", "Key", 120),
    ("firma", "Firma", 180),
    ("person", "Ansprechpartner", 140),
    ("plz", "PLZ", 70),
    ("ort", "Ort", 120),
    ("region", "Region", 95),
    ("klasse_code", "Klasse", 70),
    ("kategorie", "Kategorie", 105),
    ("sendung_aktiv", "Aktiv", 60),
    ("alter_preis", "Alter Preis", 90),
    ("kostensteigerung_pct", "Kosten %", 85),
    ("steigerung_prozent", "Effektiv %", 85),
    ("neuer_preis", "Neuer Preis", 95),
    ("differenz", "Differenz", 85),
    ("hinweis", "Hinweis", 190),
]

EDITABLE_COLS = [
    "extern_key",
    "firma",
    "person",
    "plz",
    "ort",
    "region",
    "klasse_code",
    "individueller_faktor",
    "kategorie",
    "sendung_aktiv",
    "alter_preis",
    "kostensteigerung_pct",
    "steigerung_prozent",
    "neuer_preis",
    "hinweis",
]

DEFAULT_CLASSES = [
    ("1", "Klasse 1 – volle Weitergabe", 1.0, None, 10),
    ("2", "Klasse 2 – hoch (85 %)", 0.85, None, 20),
    ("3", "Klasse 3 – standard (70 %)", 0.70, None, 30),
    ("4", "Klasse 4 – kulant (50 %)", 0.50, None, 40),
    ("5", "Klasse 5 – Bestandsschutz (0 %)", 0.0, 0.0, 50),
]


def _parse_float(raw: str | None) -> float | None:
    if raw is None:
        return None
    s = str(raw).strip().replace("€", "").replace("%", "").replace(" ", "")
    if not s:
        return None
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _compute_prices(
    alter_preis: float | None,
    steigerung_pct: float | None,
    neuer_preis: float | None,
) -> tuple[float | None, float | None, float | None]:
    pct = steigerung_pct
    if pct is not None and 0 < abs(pct) < 1:
        pct = pct * 100.0

    if alter_preis is not None and pct is not None and neuer_preis is None:
        neuer_preis = round(alter_preis * (1.0 + pct / 100.0), 2)
    elif alter_preis is not None and neuer_preis is not None and pct is None and alter_preis != 0:
        pct = round(((neuer_preis - alter_preis) / alter_preis) * 100.0, 2)

    differenz = None
    if alter_preis is not None and neuer_preis is not None:
        differenz = round(neuer_preis - alter_preis, 2)

    return pct, neuer_preis, differenz


def berechne_jahreserhoehung(
    alter_preis: float | None,
    kostensteigerung_pct: float | None,
    weitergabe_quote: float,
    individueller_faktor: float | None = None,
    max_steigerung_pct: float | None = None,
) -> tuple[float | None, float | None, float | None]:
    if alter_preis is None or kostensteigerung_pct is None:
        return None, None, None

    quote = individueller_faktor if individueller_faktor is not None else weitergabe_quote
    effektiv_pct = kostensteigerung_pct * quote
    if max_steigerung_pct is not None:
        effektiv_pct = min(effektiv_pct, max_steigerung_pct)

    effektiv_pct = round(effektiv_pct, 2)
    neuer_preis = round(alter_preis * (1.0 + effektiv_pct / 100.0), 2)
    differenz = round(neuer_preis - alter_preis, 2)
    return effektiv_pct, neuer_preis, differenz


def ensure_pricing_schema(db_path: Path) -> None:
    """Legt preis_klassen, preis_historie und fehlende Spalten in kunden sicher an."""
    init_data_db(db_path)
    conn = connect_sqlite(db_path)
    try:
        with conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS preis_klassen (
                    code TEXT PRIMARY KEY,
                    bezeichnung TEXT NOT NULL,
                    weitergabe_quote REAL NOT NULL DEFAULT 1.0,
                    max_steigerung_pct REAL,
                    sort_order INTEGER NOT NULL DEFAULT 0
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS preis_historie (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    kunde_id INTEGER NOT NULL REFERENCES kunden(id),
                    jahr INTEGER NOT NULL,
                    klasse_code TEXT,
                    alter_preis REAL,
                    kostensteigerung_pct REAL,
                    weitergabe_quote REAL,
                    neuer_preis REAL,
                    erstellt_am TEXT DEFAULT (datetime('now', 'localtime'))
                )
                """
            )
            existing_cols = {
                r["name"] for r in conn.execute("PRAGMA table_info(kunden)").fetchall()
            }
            for col_name, col_def in (
                ("klasse_code", "TEXT"),
                ("individueller_faktor", "REAL"),
                ("kostensteigerung_pct", "REAL"),
            ):
                if col_name not in existing_cols:
                    conn.execute(f"ALTER TABLE kunden ADD COLUMN {col_name} {col_def}")

            cnt = conn.execute("SELECT COUNT(*) AS n FROM preis_klassen").fetchone()["n"]
            if cnt == 0:
                conn.executemany(
                    """
                    INSERT INTO preis_klassen
                    (code, bezeichnung, weitergabe_quote, max_steigerung_pct, sort_order)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    DEFAULT_CLASSES,
                )
    finally:
        conn.close()


class PreisKlassenDialog(tk.Toplevel):
    """Pflege der flexiblen Kunden-/Preisklassen (z. B. 1..5, A..E)."""

    def __init__(self, parent: tk.Misc, db_path: Path, on_changed=None) -> None:
        super().__init__(parent)
        self.title("Preis- & Kundenklassen verwalten")
        self.geometry("680x420")
        self.transient(parent)
        self.grab_set()
        self.db_path = db_path
        self.on_changed = on_changed or (lambda: None)

        self._build_ui()
        self._load()

    def _build_ui(self) -> None:
        cols = ("code", "bezeichnung", "weitergabe_quote", "max_steigerung_pct", "sort_order")
        self.tree = ttk.Treeview(self, columns=cols, show="headings", height=10)
        headers = [
            ("code", "Code", 70),
            ("bezeichnung", "Bezeichnung", 240),
            ("weitergabe_quote", "Quote (1.0=100%)", 120),
            ("max_steigerung_pct", "Deckel %", 90),
            ("sort_order", "Sort", 60),
        ]
        for cid, label, w in headers:
            self.tree.heading(cid, text=label)
            self.tree.column(cid, width=w, anchor=tk.W)
        self.tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=(10, 6))
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

        form = ttk.LabelFrame(self, text="Klasse anlegen / bearbeiten", padding=8)
        form.pack(fill=tk.X, padx=10, pady=(0, 6))

        self.v_code = tk.StringVar()
        self.v_bez = tk.StringVar()
        self.v_quote = tk.StringVar(value="1.0")
        self.v_deckel = tk.StringVar()
        self.v_sort = tk.StringVar(value="10")

        ttk.Label(form, text="Code:").grid(row=0, column=0, sticky=tk.W, padx=(0, 4))
        ttk.Entry(form, textvariable=self.v_code, width=8).grid(row=0, column=1, sticky=tk.W, padx=(0, 10))
        ttk.Label(form, text="Bezeichnung:").grid(row=0, column=2, sticky=tk.W, padx=(0, 4))
        ttk.Entry(form, textvariable=self.v_bez, width=30).grid(row=0, column=3, sticky=tk.EW)
        form.columnconfigure(3, weight=1)

        ttk.Label(form, text="Quote (0..1):").grid(row=1, column=0, sticky=tk.W, pady=(6, 0), padx=(0, 4))
        ttk.Entry(form, textvariable=self.v_quote, width=8).grid(row=1, column=1, sticky=tk.W, pady=(6, 0))
        ttk.Label(form, text="Deckel % (opt.):").grid(row=1, column=2, sticky=tk.W, pady=(6, 0), padx=(0, 4))
        row2 = ttk.Frame(form)
        row2.grid(row=1, column=3, sticky=tk.W, pady=(6, 0))
        ttk.Entry(row2, textvariable=self.v_deckel, width=10).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Label(row2, text="Sort:").pack(side=tk.LEFT, padx=(0, 4))
        ttk.Entry(row2, textvariable=self.v_sort, width=6).pack(side=tk.LEFT)

        btns = ttk.Frame(self, padding=(10, 0, 10, 10))
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="Speichern", command=self._save).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btns, text="Löschen", command=self._delete).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btns, text="Schließen", command=self.destroy).pack(side=tk.RIGHT)

    def _load(self) -> None:
        self.tree.delete(*self.tree.get_children())
        conn = connect_sqlite(self.db_path)
        try:
            rows = conn.execute("SELECT * FROM preis_klassen ORDER BY sort_order, code").fetchall()
            for r in rows:
                self.tree.insert(
                    "",
                    tk.END,
                    iid=r["code"],
                    values=(
                        r["code"],
                        r["bezeichnung"],
                        r["weitergabe_quote"],
                        "" if r["max_steigerung_pct"] is None else r["max_steigerung_pct"],
                        r["sort_order"],
                    ),
                )
        finally:
            conn.close()

    def _on_select(self, _evt) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        vals = self.tree.item(sel[0], "values")
        self.v_code.set(vals[0])
        self.v_bez.set(vals[1])
        self.v_quote.set(vals[2])
        self.v_deckel.set(vals[3])
        self.v_sort.set(vals[4])

    def _save(self) -> None:
        code = self.v_code.get().strip()
        bez = self.v_bez.get().strip()
        quote = _parse_float(self.v_quote.get())
        deckel = _parse_float(self.v_deckel.get())
        sort_val = int(_parse_float(self.v_sort.get()) or 0)
        if not code or not bez or quote is None:
            messagebox.showwarning("Eingabe fehlt", "Code, Bezeichnung und Quote sind Pflichtfelder.", parent=self)
            return
        conn = connect_sqlite(self.db_path)
        try:
            with conn:
                conn.execute(
                    """
                    INSERT INTO preis_klassen
                    (code, bezeichnung, weitergabe_quote, max_steigerung_pct, sort_order)
                    VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT(code) DO UPDATE SET
                        bezeichnung=excluded.bezeichnung,
                        weitergabe_quote=excluded.weitergabe_quote,
                        max_steigerung_pct=excluded.max_steigerung_pct,
                        sort_order=excluded.sort_order
                    """,
                    (code, bez, quote, deckel, sort_val),
                )
        finally:
            conn.close()
        self._load()
        self.on_changed()

    def _delete(self) -> None:
        code = self.v_code.get().strip()
        if not code:
            return
        if not messagebox.askyesno("Löschen", f"Klasse '{code}' wirklich löschen?", parent=self):
            return
        conn = connect_sqlite(self.db_path)
        try:
            with conn:
                conn.execute("DELETE FROM preis_klassen WHERE code=?", (code,))
        finally:
            conn.close()
        self._load()
        self.on_changed()


class StammdatenView(ttk.Frame):
    def __init__(
        self,
        parent: tk.Misc,
        get_db_path,
        on_status=None,
        get_read_only=lambda: False,
    ) -> None:
        super().__init__(parent, padding=6)
        self.get_db_path = get_db_path
        self.get_read_only = get_read_only
        self.on_status = on_status or (lambda _msg: None)

        self.all_rows: list[dict[str, Any]] = []
        self.filtered_rows: list[dict[str, Any]] = []
        self.filter_vars: dict[str, tk.StringVar] = {}
        self.filter_entries: list[ttk.Entry] = []

        self.worker_thread: threading.Thread | None = None
        self.stop_event = threading.Event()
        self.msg_queue: queue.Queue[tuple[str, Any]] = queue.Queue()

        self._build_ui()
        self._bind_keys()
        self.after(100, self._poll_queue)
        self.reload_data()

    def _build_ui(self) -> None:
        filter_outer = ttk.Frame(self)
        filter_outer.pack(fill=tk.X, pady=(0, 2))

        self.filter_canvas = tk.Canvas(filter_outer, height=30, highlightthickness=0)
        self.filter_canvas.pack(fill=tk.X, expand=True)

        self.filter_inner = ttk.Frame(self.filter_canvas)
        self.filter_canvas.create_window((0, 0), window=self.filter_inner, anchor="nw")

        total_width = 0
        for col_id, _col_label, width in COLUMNS:
            var = tk.StringVar()
            var.trace_add("write", lambda *_args: self._apply_filters())
            self.filter_vars[col_id] = var

            entry = ttk.Entry(self.filter_inner, textvariable=var)
            entry.place(x=total_width, y=2, width=width - 2, height=24)
            self.filter_entries.append(entry)
            total_width += width

        self.filter_inner.configure(width=total_width, height=28)
        self.filter_canvas.configure(scrollregion=(0, 0, total_width, 28))

        table_frame = ttk.Frame(self)
        table_frame.pack(fill=tk.BOTH, expand=True)

        col_ids = [c[0] for c in COLUMNS]
        self.tree = ttk.Treeview(table_frame, columns=col_ids, show="headings", selectmode="browse")

        for col_id, col_label, width in COLUMNS:
            self.tree.heading(col_id, text=col_label, command=lambda cid=col_id: self._sort_by(cid))
            self.tree.column(col_id, width=width, minwidth=50, stretch=False, anchor=tk.W)

        self.v_scroll = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.h_scroll = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self._on_hscroll)

        self.tree.configure(yscrollcommand=self.v_scroll.set, xscrollcommand=self._on_tree_xscroll)
        self.tree.grid(row=0, column=0, sticky=tk.NSEW)
        self.v_scroll.grid(row=0, column=1, sticky=tk.NS)
        self.h_scroll.grid(row=1, column=0, sticky=tk.EW)

        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        prog_frame = ttk.Frame(self)
        prog_frame.pack(fill=tk.X, pady=(4, 2))
        self.progress = ttk.Progressbar(prog_frame, mode="determinate")
        self.progress.pack(fill=tk.X, expand=True)

        btns = ttk.Frame(self)
        btns.pack(fill=tk.X, pady=(4, 0))

        self.btn_new = ttk.Button(btns, text="Neuer Datensatz", command=self._open_edit_dialog_new)
        self.btn_edit = ttk.Button(btns, text="Bearbeiten", command=self._open_edit_dialog_selected)
        self.btn_classes = ttk.Button(btns, text="Preis-Klassen", command=self._open_classes_dialog)
        self.btn_calc = ttk.Button(btns, text="Jahreserhöhung…", command=self._run_yearly_increase)
        self.btn_reload = ttk.Button(btns, text="Neu laden", command=self.reload_data)
        self.btn_reset_filter = ttk.Button(btns, text="Filter löschen", command=self.reset_filters)
        self.btn_import = ttk.Button(btns, text="Import CSV…", command=self._start_import_csv)
        self.btn_export = ttk.Button(btns, text="Export CSV…", command=self._export_csv)
        self.btn_stop = ttk.Button(btns, text="Stop", command=self._request_stop, state=tk.DISABLED)

        for b in (
            self.btn_new,
            self.btn_edit,
            self.btn_classes,
            self.btn_calc,
            self.btn_reload,
            self.btn_reset_filter,
            self.btn_import,
            self.btn_export,
        ):
            b.pack(side=tk.LEFT, padx=(0, 5))

        self.btn_stop.pack(side=tk.RIGHT)
        self.tree.bind("<Double-1>", lambda _e: self._open_edit_dialog_selected())

    def _on_hscroll(self, *args) -> None:
        self.tree.xview(*args)
        self.filter_canvas.xview(*args)

    def _on_tree_xscroll(self, first: str, last: str) -> None:
        self.h_scroll.set(first, last)
        self.filter_canvas.xview_moveto(first)

    def _bind_keys(self) -> None:
        self.tree.bind("<Prior>", lambda _e: self._jump_rows(-15))
        self.tree.bind("<Next>", lambda _e: self._jump_rows(15))
        self.tree.bind("<Home>", lambda _e: self._jump_edge(first=True))
        self.tree.bind("<End>", lambda _e: self._jump_edge(first=False))
        for entry in self.filter_entries:
            entry.bind("<Escape>", lambda _e: self.reset_filters())

    def _jump_rows(self, delta: int) -> str:
        children = self.tree.get_children()
        if not children:
            return "break"
        sel = self.tree.selection()
        idx = children.index(sel[0]) if sel else 0
        new_idx = max(0, min(len(children) - 1, idx + delta))
        target = children[new_idx]
        self.tree.selection_set(target)
        self.tree.focus(target)
        self.tree.see(target)
        return "break"

    def _jump_edge(self, first: bool) -> str:
        children = self.tree.get_children()
        if not children:
            return "break"
        target = children[0] if first else children[-1]
        self.tree.selection_set(target)
        self.tree.focus(target)
        self.tree.see(target)
        return "break"

    def reload_data(self) -> None:
        db_path = self.get_db_path()
        read_only = bool(self.get_read_only())
        self._apply_readonly_state(read_only)

        if not db_path or not Path(db_path).exists():
            self.all_rows = []
            self._apply_filters()
            self.on_status("Keine data.db verbunden.")
            return

        if not read_only:
            ensure_pricing_schema(Path(db_path))

        conn = connect_sqlite(db_path)
        try:
            rows = conn.execute("SELECT * FROM kunden ORDER BY firma, id").fetchall()
            self.all_rows = [dict(r) for r in rows]
        finally:
            conn.close()

        self._apply_filters()
        mode_lbl = " (Read-only)" if read_only else ""
        self.on_status(f"{len(self.all_rows)} Datensätze aus {Path(db_path).name} geladen{mode_lbl}.")

    def _apply_readonly_state(self, read_only: bool) -> None:
        write_state = tk.DISABLED if read_only else tk.NORMAL
        for b in (self.btn_new, self.btn_edit, self.btn_classes, self.btn_calc, self.btn_import):
            b.configure(state=write_state)

    def reset_filters(self) -> None:
        for var in self.filter_vars.values():
            var.set("")
        self._apply_filters()

    def _apply_filters(self) -> None:
        active = {
            col: var.get().strip().lower()
            for col, var in self.filter_vars.items()
            if var.get().strip()
        }
        if not active:
            self.filtered_rows = list(self.all_rows)
        else:
            self.filtered_rows = [
                row
                for row in self.all_rows
                if all(needle in str(row.get(col) or "").lower() for col, needle in active.items())
            ]
        self._render_tree()

    def _sort_by(self, col_id: str) -> None:
        reverse = getattr(self, "_sort_rev", {}).get(col_id, False)
        self._sort_rev = {col_id: not reverse}
        self.filtered_rows.sort(
            key=lambda r: (r.get(col_id) is None, str(r.get(col_id) or "").lower()),
            reverse=reverse,
        )
        self._render_tree()

    def _render_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        for row in self.filtered_rows:
            vals = [
                "Ja"
                if col == "sendung_aktiv" and row.get(col)
                else ("Nein" if col == "sendung_aktiv" else ("" if row.get(col) is None else row.get(col)))
                for col, _lbl, _w in COLUMNS
            ]
            self.tree.insert("", tk.END, iid=str(row["id"]), values=vals)

    def _open_classes_dialog(self) -> None:
        if self.get_read_only():
            messagebox.showinfo("Schreibgeschützt", "data.db ist im Read-only-Modus verbunden.", parent=self)
            return
        db_path = self.get_db_path()
        if not db_path:
            messagebox.showwarning("Keine Datenbank", "Bitte in den Einstellungen eine data.db verbinden.", parent=self)
            return
        ensure_pricing_schema(Path(db_path))
        PreisKlassenDialog(self, Path(db_path), on_changed=self.reload_data)

    def _run_yearly_increase(self) -> None:
        if self.get_read_only():
            messagebox.showinfo("Schreibgeschützt", "data.db ist im Read-only-Modus verbunden.", parent=self)
            return
        db_path = self.get_db_path()
        if not db_path:
            messagebox.showwarning("Keine Datenbank", "Bitte in den Einstellungen eine data.db verbinden.", parent=self)
            return

        jahr_str = simpledialog.askstring(
            "Jahreserhöhung",
            "Für welches Jahr soll die Runde gespeichert werden?",
            initialvalue=str(datetime.date.today().year),
            parent=self,
        )
        if not jahr_str or not jahr_str.strip().isdigit():
            return
        jahr = int(jahr_str.strip())

        pct_str = simpledialog.askstring(
            "Globale Kostensteigerung (%)",
            "Wie hoch ist die allgemeine Kostensteigerung in % (z. B. 5,5)?",
            initialvalue="5,0",
            parent=self,
        )
        kosten_pct = _parse_float(pct_str)
        if kosten_pct is None:
            return

        ensure_pricing_schema(Path(db_path))
        conn = connect_sqlite(db_path)
        updated = 0
        try:
            klassen = {
                r["code"]: dict(r)
                for r in conn.execute("SELECT * FROM preis_klassen").fetchall()
            }
            kunden = conn.execute("SELECT * FROM kunden WHERE sendung_aktiv=1").fetchall()
            with conn:
                for k in kunden:
                    alt = k["alter_preis"]
                    if alt is None:
                        continue
                    k_code = k["klasse_code"] or "1"
                    kl = klassen.get(k_code, {"weitergabe_quote": 1.0, "max_steigerung_pct": None})
                    eff_pct, neu, diff = berechne_jahreserhoehung(
                        alter_preis=alt,
                        kostensteigerung_pct=kosten_pct,
                        weitergabe_quote=float(kl["weitergabe_quote"]),
                        individueller_faktor=k["individueller_faktor"],
                        max_steigerung_pct=kl["max_steigerung_pct"],
                    )
                    used_quote = (
                        k["individueller_faktor"]
                        if k["individueller_faktor"] is not None
                        else float(kl["weitergabe_quote"])
                    )
                    conn.execute(
                        """
                        UPDATE kunden SET
                            kostensteigerung_pct=?,
                            steigerung_prozent=?,
                            neuer_preis=?,
                            differenz=?,
                            aktualisiert_am=datetime('now', 'localtime')
                        WHERE id=?
                        """,
                        (kosten_pct, eff_pct, neu, diff, k["id"]),
                    )
                    conn.execute(
                        """
                        INSERT INTO preis_historie
                        (kunde_id, jahr, klasse_code, alter_preis, kostensteigerung_pct, weitergabe_quote, neuer_preis)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                        """,
                        (k["id"], jahr, k_code, alt, kosten_pct, used_quote, neu),
                    )
                    updated += 1
        finally:
            conn.close()

        self.reload_data()
        messagebox.showinfo(
            "Jahreserhöhung fertig",
            f"{updated} aktive Kunden für {jahr} (Kostenbasis {kosten_pct:.2f} %) berechnet und in preis_historie protokolliert.",
            parent=self,
        )

    def _export_csv(self) -> None:
        if not self.filtered_rows:
            messagebox.showinfo("Kein Export", "Es gibt keine angezeigten Datensätze zum Exportieren.", parent=self)
            return
        target = filedialog.asksaveasfilename(
            parent=self,
            title="Stammdaten als CSV exportieren",
            defaultextension=".csv",
            initialfile="stammdaten_export.csv",
            filetypes=[("CSV-Datei", "*.csv"), ("Alle Dateien", "*.*")],
        )
        if not target:
            return
        col_ids = [c[0] for c in COLUMNS]
        with Path(target).open("w", encoding="utf-8-sig", newline="") as fh:
            writer = csv.DictWriter(fh, fieldnames=col_ids, delimiter=";", extrasaction="ignore")
            writer.writeheader()
            for row in self.filtered_rows:
                writer.writerow({k: ("" if row.get(k) is None else row.get(k)) for k in col_ids})
        self.on_status(f"{len(self.filtered_rows)} Datensätze nach {Path(target).name} exportiert.")

    def _open_edit_dialog_new(self) -> None:
        if self.get_read_only():
            messagebox.showinfo("Schreibgeschützt", "data.db ist im Read-only-Modus verbunden.", parent=self)
            return
        self._open_edit_dialog(None)

    def _open_edit_dialog_selected(self) -> None:
        if self.get_read_only():
            messagebox.showinfo("Schreibgeschützt", "data.db ist im Read-only-Modus verbunden.", parent=self)
            return
        sel = self.tree.selection()
        if not sel:
            return
        row_id = int(sel[0])
        row = next((r for r in self.all_rows if r["id"] == row_id), None)
        if row:
            self._open_edit_dialog(row)

    def _open_edit_dialog(self, row: dict[str, Any] | None) -> None:
        db_path = self.get_db_path()
        if not db_path:
            messagebox.showwarning("Keine Datenbank", "Bitte in den Einstellungen eine data.db verbinden.", parent=self)
            return

        ensure_pricing_schema(Path(db_path))
        dlg = tk.Toplevel(self)
        dlg.title("Datensatz anlegen" if row is None else f"Datensatz #{row['id']} bearbeiten")
        dlg.transient(self)
        dlg.grab_set()

        vars_map: dict[str, tk.StringVar] = {}
        form = ttk.Frame(dlg, padding=12)
        form.pack(fill=tk.BOTH, expand=True)

        for idx, col in enumerate(EDITABLE_COLS):
            val = "" if not row or row.get(col) is None else str(row.get(col))
            if col == "sendung_aktiv" and row:
                val = "1" if row.get(col) else "0"
            var = tk.StringVar(value=val)
            vars_map[col] = var
            ttk.Label(form, text=f"{col}:").grid(row=idx, column=0, sticky=tk.W, pady=2, padx=(0, 8))
            ttk.Entry(form, textvariable=var, width=42).grid(row=idx, column=1, sticky=tk.W, pady=2)

        def save_record() -> None:
            alt = _parse_float(vars_map["alter_preis"].get())
            kosten_pct = _parse_float(vars_map["kostensteigerung_pct"].get())
            pct_in = _parse_float(vars_map["steigerung_prozent"].get())
            neu_in = _parse_float(vars_map["neuer_preis"].get())
            ind_faktor = _parse_float(vars_map["individueller_faktor"].get())
            pct, neu, diff = _compute_prices(alt, pct_in, neu_in)
            aktiv = 1 if vars_map["sendung_aktiv"].get().strip() in ("1", "true", "ja", "yes") else 0
            ext_key = vars_map["extern_key"].get().strip() or None
            klasse_code = vars_map["klasse_code"].get().strip() or None

            conn = connect_sqlite(db_path)
            try:
                with conn:
                    if row is None:
                        conn.execute(
                            """
                            INSERT INTO kunden (
                                extern_key, firma, person, plz, ort, region, klasse_code,
                                individueller_faktor, kategorie, sendung_aktiv, alter_preis,
                                kostensteigerung_pct, steigerung_prozent, neuer_preis,
                                differenz, hinweis
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                ext_key,
                                vars_map["firma"].get().strip(),
                                vars_map["person"].get().strip(),
                                vars_map["plz"].get().strip(),
                                vars_map["ort"].get().strip(),
                                vars_map["region"].get().strip(),
                                klasse_code,
                                ind_faktor,
                                vars_map["kategorie"].get().strip(),
                                aktiv,
                                alt,
                                kosten_pct,
                                pct,
                                neu,
                                diff,
                                vars_map["hinweis"].get().strip(),
                            ),
                        )
                    else:
                        conn.execute(
                            """
                            UPDATE kunden SET
                                extern_key=?, firma=?, person=?, plz=?, ort=?, region=?,
                                klasse_code=?, individueller_faktor=?, kategorie=?, sendung_aktiv=?,
                                alter_preis=?, kostensteigerung_pct=?, steigerung_prozent=?,
                                neuer_preis=?, differenz=?, hinweis=?,
                                aktualisiert_am=datetime('now', 'localtime')
                            WHERE id=?
                            """,
                            (
                                ext_key,
                                vars_map["firma"].get().strip(),
                                vars_map["person"].get().strip(),
                                vars_map["plz"].get().strip(),
                                vars_map["ort"].get().strip(),
                                vars_map["region"].get().strip(),
                                klasse_code,
                                ind_faktor,
                                vars_map["kategorie"].get().strip(),
                                aktiv,
                                alt,
                                kosten_pct,
                                pct,
                                neu,
                                diff,
                                vars_map["hinweis"].get().strip(),
                                row["id"],
                            ),
                        )
            finally:
                conn.close()
            dlg.destroy()
            self.reload_data()

        def on_close() -> None:
            choice = confirm_unsaved_changes(dlg, action_label="Schließen")
            if choice == "save":
                save_record()
            elif choice == "discard":
                dlg.destroy()

        btn_bar = ttk.Frame(form)
        btn_bar.grid(row=len(EDITABLE_COLS), column=0, columnspan=2, sticky=tk.E, pady=(10, 0))
        ttk.Button(btn_bar, text="Speichern", command=save_record).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_bar, text="Verwerfen / Schließen", command=on_close).pack(side=tk.LEFT)

    def _set_busy(self, busy: bool) -> None:
        state = tk.DISABLED if busy else tk.NORMAL
        for b in (self.btn_reload, self.btn_reset_filter, self.btn_export):
            b.configure(state=state)
        self._apply_readonly_state(bool(self.get_read_only()) or busy)
        self.btn_stop.configure(state=tk.NORMAL if busy else tk.DISABLED)

    def _request_stop(self) -> None:
        self.stop_event.set()
        self.on_status("Abbruch angefordert – Transaktion wird zurückgerollt…")

    def _start_import_csv(self) -> None:
        if self.get_read_only():
            messagebox.showinfo("Schreibgeschützt", "data.db ist im Read-only-Modus verbunden.", parent=self)
            return
        db_path = self.get_db_path()
        if not db_path:
            messagebox.showwarning("Keine Datenbank", "Bitte in den Einstellungen eine data.db verbinden.", parent=self)
            return
        csv_file = filedialog.askopenfilename(
            parent=self,
            title="CSV-Datei importieren",
            filetypes=[("CSV-Dateien", "*.csv"), ("Alle Dateien", "*.*")],
        )
        if not csv_file:
            return

        ensure_pricing_schema(Path(db_path))
        self.stop_event.clear()
        self.progress.configure(value=0, maximum=100)
        self._set_busy(True)

        self.worker_thread = threading.Thread(
            target=self._import_worker,
            args=(Path(csv_file), Path(db_path), self.stop_event, self.msg_queue),
            daemon=True,
        )
        self.worker_thread.start()

    @staticmethod
    def _import_worker(
        csv_path: Path,
        db_path: Path,
        stop_evt: threading.Event,
        out_q: queue.Queue[tuple[str, Any]],
    ) -> None:
        conn = connect_sqlite(db_path)
        imported = 0
        try:
            with csv_path.open("r", encoding="utf-8-sig", newline="") as fh:
                rows = list(csv.DictReader(fh, delimiter=";"))

            total = max(1, len(rows))
            conn.execute("BEGIN")
            for idx, r in enumerate(rows, start=1):
                if stop_evt.is_set():
                    conn.rollback()
                    out_q.put(("stopped", f"Import bei Zeile {idx} abgebrochen – Rollback ausgeführt."))
                    return

                firma = (r.get("firma") or r.get("Firma") or "").strip()
                ort = (r.get("ort") or r.get("Ort") or "").strip()
                ext_key = (r.get("extern_key") or "").strip() or f"{firma.lower()}|{ort.lower()}"
                klasse_code = (r.get("klasse_code") or r.get("Klasse") or "").strip() or None
                alt = _parse_float(r.get("alter_preis") or r.get("AlterPreis"))
                kosten_pct = _parse_float(r.get("kostensteigerung_pct") or r.get("Kosten"))
                pct_in = _parse_float(r.get("steigerung_prozent") or r.get("Steigerung"))
                neu_in = _parse_float(r.get("neuer_preis") or r.get("NeuerPreis"))
                pct, neu, diff = _compute_prices(alt, pct_in, neu_in)

                conn.execute(
                    """
                    INSERT INTO kunden (
                        extern_key, firma, person, plz, ort, region, klasse_code, kategorie,
                        alter_preis, kostensteigerung_pct, steigerung_prozent, neuer_preis,
                        differenz, hinweis
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(extern_key) DO UPDATE SET
                        firma=excluded.firma,
                        person=excluded.person,
                        plz=excluded.plz,
                        ort=excluded.ort,
                        region=excluded.region,
                        klasse_code=excluded.klasse_code,
                        kategorie=excluded.kategorie,
                        alter_preis=excluded.alter_preis,
                        kostensteigerung_pct=excluded.kostensteigerung_pct,
                        steigerung_prozent=excluded.steigerung_prozent,
                        neuer_preis=excluded.neuer_preis,
                        differenz=excluded.differenz,
                        hinweis=excluded.hinweis,
                        aktualisiert_am=datetime('now', 'localtime')
                    """,
                    (
                        ext_key,
                        firma,
                        (r.get("person") or "").strip(),
                        (r.get("plz") or "").strip(),
                        ort,
                        (r.get("region") or "").strip(),
                        klasse_code,
                        (r.get("kategorie") or "").strip(),
                        alt,
                        kosten_pct,
                        pct,
                        neu,
                        diff,
                        (r.get("hinweis") or "").strip(),
                    ),
                )
                imported += 1
                if idx % 25 == 0 or idx == len(rows):
                    out_q.put(("progress", int((idx / total) * 100)))

            conn.commit()
            out_q.put(("done", f"{imported} Datensätze importiert/aktualisiert."))
        except Exception as exc:
            try:
                conn.rollback()
            except Exception:
                pass
            out_q.put(("error", str(exc)))
        finally:
            conn.close()

    def _poll_queue(self) -> None:
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "progress":
                    self.progress.configure(value=payload)
                elif kind == "done":
                    self.progress.configure(value=100)
                    self._set_busy(False)
                    self.on_status(payload)
                    self.reload_data()
                elif kind == "stopped":
                    self.progress.configure(value=0)
                    self._set_busy(False)
                    self.on_status(payload)
                elif kind == "error":
                    self.progress.configure(value=0)
                    self._set_busy(False)
                    self.on_status(f"Fehler: {payload}")
                    messagebox.showerror("Import-Fehler", payload, parent=self)
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)
