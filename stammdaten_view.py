from __future__ import annotations

import csv
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

from db_core import connect_sqlite, init_data_db
from ui_dialogs import confirm_unsaved_changes

COLUMNS = [
    ("id", "ID", 60),
    ("extern_key", "Key", 120),
    ("firma", "Firma", 180),
    ("person", "Ansprechpartner", 140),
    ("plz", "PLZ", 75),
    ("ort", "Ort", 130),
    ("region", "Region", 100),
    ("kategorie", "Kategorie", 110),
    ("sendung_aktiv", "Aktiv", 65),
    ("alter_preis", "Alter Preis", 95),
    ("steigerung_prozent", "Steigerung %", 100),
    ("neuer_preis", "Neuer Preis", 95),
    ("differenz", "Differenz", 90),
    ("hinweis", "Hinweis", 200),
]

EDITABLE_COLS = [
    "extern_key",
    "firma",
    "person",
    "plz",
    "ort",
    "region",
    "kategorie",
    "sendung_aktiv",
    "alter_preis",
    "steigerung_prozent",
    "neuer_preis",
    "hinweis",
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
        self.btn_reload = ttk.Button(btns, text="Neu laden", command=self.reload_data)
        self.btn_reset_filter = ttk.Button(btns, text="Filter löschen", command=self.reset_filters)
        self.btn_import = ttk.Button(btns, text="Import CSV…", command=self._start_import_csv)
        self.btn_export = ttk.Button(btns, text="Export CSV…", command=self._export_csv)
        self.btn_stop = ttk.Button(btns, text="Stop", command=self._request_stop, state=tk.DISABLED)

        for b in (
            self.btn_new,
            self.btn_edit,
            self.btn_reload,
            self.btn_reset_filter,
            self.btn_import,
            self.btn_export,
        ):
            b.pack(side=tk.LEFT, padx=(0, 6))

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
            init_data_db(db_path)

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
        for b in (self.btn_new, self.btn_edit, self.btn_import):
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
            pct_in = _parse_float(vars_map["steigerung_prozent"].get())
            neu_in = _parse_float(vars_map["neuer_preis"].get())
            pct, neu, diff = _compute_prices(alt, pct_in, neu_in)
            aktiv = 1 if vars_map["sendung_aktiv"].get().strip() in ("1", "true", "ja", "yes") else 0
            ext_key = vars_map["extern_key"].get().strip() or None

            conn = connect_sqlite(db_path)
            try:
                with conn:
                    if row is None:
                        conn.execute(
                            """
                            INSERT INTO kunden (
                                extern_key, firma, person, plz, ort, region, kategorie,
                                sendung_aktiv, alter_preis, steigerung_prozent, neuer_preis,
                                differenz, hinweis
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                ext_key,
                                vars_map["firma"].get().strip(),
                                vars_map["person"].get().strip(),
                                vars_map["plz"].get().strip(),
                                vars_map["ort"].get().strip(),
                                vars_map["region"].get().strip(),
                                vars_map["kategorie"].get().strip(),
                                aktiv,
                                alt,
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
                                kategorie=?, sendung_aktiv=?, alter_preis=?, steigerung_prozent=?,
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
                                vars_map["kategorie"].get().strip(),
                                aktiv,
                                alt,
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
                alt = _parse_float(r.get("alter_preis") or r.get("AlterPreis"))
                pct_in = _parse_float(r.get("steigerung_prozent") or r.get("Steigerung"))
                neu_in = _parse_float(r.get("neuer_preis") or r.get("NeuerPreis"))
                pct, neu, diff = _compute_prices(alt, pct_in, neu_in)

                conn.execute(
                    """
                    INSERT INTO kunden (
                        extern_key, firma, person, plz, ort, region, kategorie,
                        alter_preis, steigerung_prozent, neuer_preis, differenz, hinweis
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(extern_key) DO UPDATE SET
                        firma=excluded.firma,
                        person=excluded.person,
                        plz=excluded.plz,
                        ort=excluded.ort,
                        region=excluded.region,
                        kategorie=excluded.kategorie,
                        alter_preis=excluded.alter_preis,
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
                        (r.get("kategorie") or "").strip(),
                        alt,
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
