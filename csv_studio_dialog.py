from __future__ import annotations

import csv
import sqlite3
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable, Optional

from db_core import connect_sqlite
from ui_theme import FlatScrollbar, PALETTE


class CsvStudioDialog(tk.Toplevel):
    """Fullsize CSV Studio für Import & Export inkl. Drag-and-Drop-Spalten, Schema-Referenz & Prüfung."""

    def __init__(
        self,
        parent: tk.Misc,
        db_path: Path,
        table_name: str,
        mode: str = "import",  # "import" | "export"
        get_read_only: Optional[Callable[[], bool]] = None,
        on_unlock_request: Optional[Callable[[tk.Misc], bool]] = None,
        on_completed: Optional[Callable[[str, int], None]] = None,
        initial_rows: Optional[list[dict[str, Any]]] = None,
    ) -> None:
        super().__init__(parent)
        self.db_path = Path(db_path)
        self.table_name = table_name.strip()
        self.mode = "export" if str(mode).lower() == "export" else "import"
        self.get_read_only = get_read_only or (lambda: False)
        self.on_unlock_request = on_unlock_request
        self.on_completed = on_completed
        self._initial_rows = initial_rows

        self.title(f"CSV Studio – {self.table_name} ({'Export' if self.mode == 'export' else 'Import'})")
        self.transient(parent)
        self.resizable(True, True)
        self.geometry("1240x760")
        self.minsize(900, 560)
        self.configure(bg=PALETTE["bg_app"])
        try:
            self.state("zoomed")
        except tk.TclError:
            pass

        self.schema_cols: list[dict[str, Any]] = []
        self.schema_names: set[str] = set()
        self.schema_examples: dict[str, str] = {}

        self.columns: list[str] = []
        self.rows: list[list[str]] = []
        self.header_vars: list[tk.StringVar] = []
        self.header_entries: list[ttk.Entry] = []
        self.header_status_labels: list[tk.Label] = []
        self.focused_col_idx: int = 0

        self._drag_col_idx: Optional[int] = None
        self._drag_start_x: int = 0

        self.v_delimiter = tk.StringVar(value=";")
        self.v_encoding = tk.StringVar(value="utf-8-sig")
        self.v_conflict = tk.StringVar(value="upsert")  # upsert | skip | insert_only
        self.v_status = tk.StringVar(value="Bereit.")
        self.v_lock_info = tk.StringVar(value="")

        self._load_schema_and_examples()
        self._build_ui()
        self._refresh_lock_badge()

        if self.mode == "export":
            self._load_table_for_export()
        else:
            if self._initial_rows:
                self._load_records_into_studio(self._initial_rows)
            else:
                self.after(60, self._browse_import_file)

        self.grab_set()

    def _connect(self, read_only: bool = True) -> sqlite3.Connection:
        return connect_sqlite(self.db_path, read_only=read_only)

    def _load_schema_and_examples(self) -> None:
        conn = self._connect(read_only=True)
        try:
            info_rows = conn.execute(f"PRAGMA table_info({self.table_name})").fetchall()
            self.schema_cols = [dict(r) for r in info_rows]
            self.schema_names = {str(r["name"]) for r in self.schema_cols}

            for col_name in self.schema_names:
                example_val = "(leer)"
                try:
                    sample = conn.execute(
                        f"SELECT {col_name} FROM {self.table_name} "
                        f"WHERE {col_name} IS NOT NULL AND TRIM(CAST({col_name} AS TEXT)) <> '' "
                        f"LIMIT 1"
                    ).fetchone()
                    if sample is not None:
                        s = str(sample[0]).strip()
                        example_val = s[:36] + ("…" if len(s) > 36 else "")
                except Exception:
                    example_val = "-"
                self.schema_examples[col_name] = example_val
        finally:
            conn.close()

    def _is_read_only(self) -> bool:
        try:
            return bool(self.get_read_only())
        except Exception:
            return False

    def _refresh_lock_badge(self) -> None:
        if self._is_read_only():
            self.v_lock_info.set("DaBa: 🔒 Nur lesend (Import gesperrt)")
            if hasattr(self, "lbl_lock"):
                self.lbl_lock.configure(foreground="#b91c1c")
            if hasattr(self, "btn_exec"):
                self.btn_exec.configure(state=tk.DISABLED if self.mode == "import" else tk.NORMAL)
        else:
            self.v_lock_info.set("DaBa: 🔓 Schreibmodus aktiv")
            if hasattr(self, "lbl_lock"):
                self.lbl_lock.configure(foreground="#15803d")
            if hasattr(self, "btn_exec"):
                self.btn_exec.configure(state=tk.NORMAL)

    def _unlock_db_clicked(self) -> None:
        if not callable(self.on_unlock_request):
            messagebox.showinfo(
                "Hinweis",
                "Bitte data.db im Hauptfenster über „DaBa entsperren“ (Tages-PIN TTMMJJ) entsperren.",
                parent=self,
            )
            return
        if self.on_unlock_request(self):
            self._refresh_lock_badge()
            self.v_status.set("Datenbank entsperrt – Import jetzt freigegeben.")

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        # Top-Leiste
        top = ttk.Frame(self, padding=(10, 8, 10, 6))
        top.grid(row=0, column=0, sticky="ew")

        ttk.Label(
            top,
            text=f"CSV Studio · Tabelle: {self.table_name} · {'EXPORT' if self.mode == 'export' else 'IMPORT'}",
            font=("Segoe UI", 11, "bold"),
            foreground=PALETTE["accent"],
        ).pack(side=tk.LEFT, padx=(0, 14))

        if self.mode == "import":
            ttk.Button(top, text="CSV/Excel laden…", command=self._browse_import_file).pack(side=tk.LEFT, padx=(0, 6))
            ttk.Label(top, text="Konflikt:").pack(side=tk.LEFT, padx=(6, 2))
            ttk.Combobox(
                top,
                textvariable=self.v_conflict,
                state="readonly",
                width=14,
                values=["upsert", "skip", "insert_only"],
            ).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(top, text="Trennzeichen:").pack(side=tk.LEFT, padx=(4, 2))
        ttk.Combobox(top, textvariable=self.v_delimiter, width=4, values=[";", ",", "\t"]).pack(
            side=tk.LEFT, padx=(0, 8)
        )

        ttk.Label(top, text="Encoding:").pack(side=tk.LEFT, padx=(4, 2))
        ttk.Combobox(
            top, textvariable=self.v_encoding, state="readonly", width=10, values=["utf-8-sig", "cp1252", "utf-8"]
        ).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Button(top, text="Spalten zurücksetzen", command=self._reset_columns).pack(side=tk.LEFT, padx=(0, 6))

        self.lbl_lock = ttk.Label(top, textvariable=self.v_lock_info, font=("Segoe UI", 9, "bold"))
        self.lbl_lock.pack(side=tk.RIGHT, padx=(8, 0))

        # Hauptbereich: PanedWindow (links Studio + Tabelle, rechts DB-Schema-Referenz)
        pane = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        pane.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 6))

        left = ttk.Frame(pane)
        left.columnconfigure(0, weight=1)
        left.rowconfigure(1, weight=1)

        # Drag-and-Drop & Rename-Leiste für Spalten
        col_bar_frame = ttk.LabelFrame(
            left,
            text="Spalten-Studio (Ziehen per Drag & Drop zum Sortieren · Namen direkt umbenennen · Grün = DB-konform)",
            padding=6,
        )
        col_bar_frame.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        col_bar_frame.columnconfigure(0, weight=1)

        self.col_canvas = tk.Canvas(col_bar_frame, height=78, bg=PALETTE["bg_surface"], highlightthickness=0)
        self.col_xsb = FlatScrollbar(col_bar_frame, orient="horizontal", command=self.col_canvas.xview)
        self.col_canvas.configure(xscrollcommand=self.col_xsb.set)
        self.col_canvas.grid(row=0, column=0, sticky="ew")
        self.col_xsb.grid(row=1, column=0, sticky="ew")

        self.col_inner = ttk.Frame(self.col_canvas)
        self.col_canvas.create_window((0, 0), window=self.col_inner, anchor="nw")
        self.col_inner.bind(
            "<Configure>",
            lambda _e: self.col_canvas.configure(scrollregion=self.col_canvas.bbox("all")),
        )

        # Datenvorschau-Tabelle
        tbl_frame = ttk.LabelFrame(left, text="Datenvorschau", padding=6)
        tbl_frame.grid(row=1, column=0, sticky="nsew")
        tbl_frame.columnconfigure(0, weight=1)
        tbl_frame.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(tbl_frame, show="headings", selectmode="browse")
        self.tree.grid(row=0, column=0, sticky="nsew")
        ysb = FlatScrollbar(tbl_frame, orient="vertical", command=self.tree.yview)
        xsb = FlatScrollbar(tbl_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")

        pane.add(left, weight=4)

        # Rechte Seitenleiste: DB-Spalten + Beispielwerte
        schema_box = ttk.LabelFrame(pane, text=f"DB-Spalten ({self.table_name})", padding=6)
        schema_box.columnconfigure(0, weight=1)
        schema_box.rowconfigure(1, weight=1)

        ttk.Label(
            schema_box,
            text="Doppelklick oder Button übernimmt Spaltennamen in die aktive Spalte:",
            style="Muted.TLabel",
            wraplength=290,
        ).grid(row=0, column=0, sticky="w", pady=(0, 4))

        self.schema_tree = ttk.Treeview(schema_box, columns=("col", "example"), show="headings", height=20)
        self.schema_tree.heading("col", text="Spalte")
        self.schema_tree.heading("example", text="Beispiel (DB)")
        self.schema_tree.column("col", width=130, anchor=tk.W)
        self.schema_tree.column("example", width=165, anchor=tk.W)
        self.schema_tree.grid(row=1, column=0, sticky="nsew")
        ssb = FlatScrollbar(schema_box, orient="vertical", command=self.schema_tree.yview)
        self.schema_tree.configure(yscrollcommand=ssb.set)
        ssb.grid(row=1, column=1, sticky="ns")

        for item in self.schema_cols:
            cname = str(item["name"])
            ex = self.schema_examples.get(cname, "-")
            self.schema_tree.insert("", tk.END, iid=cname, values=(cname, f"({ex})"))

        self.schema_tree.bind("<Double-1>", lambda _e: self._apply_schema_col_to_focused())
        ttk.Button(schema_box, text="In aktive Spalte übernehmen", command=self._apply_schema_col_to_focused).grid(
            row=2, column=0, columnspan=2, sticky="ew", pady=(6, 0)
        )

        pane.add(schema_box, weight=1)

        # Fußzeile
        bottom = ttk.Frame(self, padding=(10, 4, 10, 10))
        bottom.grid(row=2, column=0, sticky="ew")

        ttk.Label(bottom, textvariable=self.v_status, style="Muted.TLabel").pack(side=tk.LEFT)

        ttk.Button(bottom, text="Abbrechen", command=self.destroy).pack(side=tk.RIGHT)
        exec_label = "Export jetzt" if self.mode == "export" else "Import jetzt"
        exec_cmd = self._execute_export if self.mode == "export" else self._execute_import
        self.btn_exec = ttk.Button(bottom, text=exec_label, style="Primary.TButton", command=exec_cmd)
        self.btn_exec.pack(side=tk.RIGHT, padx=(0, 8))

        ttk.Separator(bottom, orient=tk.VERTICAL).pack(side=tk.RIGHT, fill=tk.Y, padx=10)
        ttk.Button(bottom, text="DaBa entsperren…", command=self._unlock_db_clicked).pack(side=tk.RIGHT)

    def _apply_schema_col_to_focused(self) -> None:
        sel = self.schema_tree.selection()
        if not sel or not self.header_vars:
            return
        target_name = str(sel[0])
        idx = max(0, min(len(self.header_vars) - 1, self.focused_col_idx))
        self.header_vars[idx].set(target_name)
        self._validate_headers()

    def _reset_columns(self) -> None:
        ordered = [c["name"] for c in self.schema_cols if c["name"] in self.columns]
        extras = [c for c in self.columns if c not in ordered]
        new_order = ordered + extras
        if not new_order:
            return
        self._reorder_columns_to(new_order)

    def _reorder_columns_to(self, new_order: list[str]) -> None:
        index_map = {name: i for i, name in enumerate(self.columns)}
        indices = [index_map[c] for c in new_order if c in index_map]
        if len(indices) != len(self.columns):
            return
        self.columns = [self.columns[i] for i in indices]
        self.rows = [[row[i] if i < len(row) else "" for i in indices] for row in self.rows]
        self._rebuild_column_studio_and_tree()

    def _load_table_for_export(self) -> None:
        conn = self._connect(read_only=True)
        try:
            cols = [str(r["name"]) for r in self.schema_cols]
            if not cols:
                return
            sql = f"SELECT {', '.join(cols)} FROM {self.table_name}"
            fetched = conn.execute(sql).fetchall()
            self.columns = cols
            self.rows = [["" if r[i] is None else str(r[i]) for i in range(len(cols))] for r in fetched]
        finally:
            conn.close()
        self._rebuild_column_studio_and_tree()
        self.v_status.set(f"{len(self.rows)} Datensätze aus {self.table_name} geladen.")

    def _browse_import_file(self) -> None:
        path = filedialog.askopenfilename(
            parent=self,
            title="CSV-Datei für Import wählen",
            filetypes=[("CSV-Dateien", "*.csv"), ("Alle Dateien", "*.*")],
        )
        if not path:
            return
        delim = "\t" if self.v_delimiter.get() == "\t" else (self.v_delimiter.get() or ";")
        enc = self.v_encoding.get() or "utf-8-sig"
        try:
            with Path(path).open("r", encoding=enc, newline="") as f:
                reader = list(csv.reader(f, delimiter=delim))
        except Exception as exc:
            messagebox.showerror("Lesefehler", f"CSV konnte nicht gelesen werden:\n{exc}", parent=self)
            return
        if not reader:
            messagebox.showwarning("Leer", "Die CSV-Datei enthält keine Daten.", parent=self)
            return
        headers = [h.strip() or f"spalte_{i+1}" for i, h in enumerate(reader[0])]
        data_rows = [[(c or "").strip() for c in r] for r in reader[1:] if any((c or "").strip() for c in r)]
        self.columns = headers
        self.rows = data_rows
        self._rebuild_column_studio_and_tree()
        self.v_status.set(f"{len(self.rows)} Zeilen aus {Path(path).name} geladen.")

    def _load_records_into_studio(self, records: list[dict[str, Any]]) -> None:
        cols = [str(r["name"]) for r in self.schema_cols]
        self.columns = cols
        self.rows = [["" if rec.get(c) is None else str(rec.get(c)) for c in cols] for rec in records]
        self._rebuild_column_studio_and_tree()
        self.v_status.set(f"{len(self.rows)} Datensätze übernommen.")

    def _rebuild_column_studio_and_tree(self) -> None:
        for w in self.col_inner.winfo_children():
            w.destroy()
        self.header_vars.clear()
        self.header_entries.clear()
        self.header_status_labels.clear()

        for idx, col_name in enumerate(self.columns):
            card = tk.Frame(
                self.col_inner,
                bg=PALETTE["bg_subtle"],
                highlightbackground=PALETTE["border"],
                highlightthickness=1,
                padx=6,
                pady=4,
            )
            card.grid(row=0, column=idx, padx=(0, 6), sticky="ns")

            handle = tk.Label(
                card,
                text=f"⋮⋮ Spalte {idx + 1}",
                bg=PALETTE["bg_subtle"],
                fg=PALETTE["text_muted"],
                font=("Segoe UI", 8, "bold"),
                cursor="fleur",
            )
            handle.pack(anchor=tk.W)
            handle.bind("<ButtonPress-1>", lambda e, i=idx: self._on_drag_start(e, i))
            handle.bind("<B1-Motion>", self._on_drag_motion)
            handle.bind("<ButtonRelease-1>", self._on_drag_release)

            var = tk.StringVar(value=col_name)
            ent = ttk.Entry(card, textvariable=var, width=18)
            ent.pack(fill=tk.X, pady=(2, 2))
            ent.bind("<FocusIn>", lambda _e, i=idx: setattr(self, "focused_col_idx", i))
            ent.bind("<KeyRelease>", lambda _e: self._validate_headers())

            lbl_st = tk.Label(card, text="prüfe…", bg=PALETTE["bg_subtle"], font=("Segoe UI", 8, "bold"))
            lbl_st.pack(anchor=tk.W)

            self.header_vars.append(var)
            self.header_entries.append(ent)
            self.header_status_labels.append(lbl_st)

        self._validate_headers()
        self._rebuild_tree()

    def _on_drag_start(self, event: tk.Event, idx: int) -> None:
        self._drag_col_idx = idx
        self._drag_start_x = event.x_root

    def _on_drag_motion(self, _event: tk.Event) -> None:
        return

    def _on_drag_release(self, event: tk.Event) -> None:
        if self._drag_col_idx is None:
            return
        src_idx = self._drag_col_idx
        self._drag_col_idx = None
        delta_x = event.x_root - self._drag_start_x
        shift = int(round(delta_x / 155.0))
        dst_idx = max(0, min(len(self.columns) - 1, src_idx + shift))
        if dst_idx == src_idx:
            return

        order = list(range(len(self.columns)))
        moved = order.pop(src_idx)
        order.insert(dst_idx, moved)

        self.columns = [self.columns[i] for i in order]
        self.header_vars = [self.header_vars[i] for i in order]
        self.rows = [[row[i] if i < len(row) else "" for i in order] for row in self.rows]
        names_after = [v.get().strip() for v in self.header_vars]
        self.columns = names_after
        self._rebuild_column_studio_and_tree()

    def _validate_headers(self) -> list[str]:
        invalid: list[str] = []
        for idx, var in enumerate(self.header_vars):
            name = var.get().strip()
            lbl = self.header_status_labels[idx] if idx < len(self.header_status_labels) else None
            if name in self.schema_names:
                if lbl:
                    lbl.configure(text="✓ OK", fg="#15803d")
            else:
                invalid.append(name or f"(Spalte {idx + 1})")
                if lbl:
                    lbl.configure(text="✕ Unbekannt", fg="#b91c1c")
        return invalid

    def _rebuild_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = self.columns
        for c in self.columns:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=150, minwidth=80, anchor=tk.W, stretch=False)
        for row in self.rows[:500]:
            vals = [row[i] if i < len(row) else "" for i in range(len(self.columns))]
            self.tree.insert("", tk.END, values=vals)

    def _execute_export(self) -> None:
        target_cols = [v.get().strip() for v in self.header_vars]
        if not target_cols:
            messagebox.showwarning("Leer", "Keine Spalten zum Exportieren vorhanden.", parent=self)
            return
        out_path = filedialog.asksaveasfilename(
            parent=self,
            title="CSV exportieren",
            defaultextension=".csv",
            initialfile=f"{self.table_name}_export.csv",
            filetypes=[("CSV-Dateien", "*.csv"), ("Alle Dateien", "*.*")],
        )
        if not out_path:
            return
        delim = "\t" if self.v_delimiter.get() == "\t" else (self.v_delimiter.get() or ";")
        enc = self.v_encoding.get() or "utf-8-sig"
        try:
            with Path(out_path).open("w", encoding=enc, newline="") as f:
                writer = csv.writer(f, delimiter=delim)
                writer.writerow(target_cols)
                for row in self.rows:
                    writer.writerow([row[i] if i < len(row) else "" for i in range(len(target_cols))])
        except Exception as exc:
            messagebox.showerror("Exportfehler", f"Export fehlgeschlagen:\n{exc}", parent=self)
            return
        if callable(self.on_completed):
            self.on_completed("export", len(self.rows))
        messagebox.showinfo("Export fertig", f"{len(self.rows)} Zeilen nach {Path(out_path).name} exportiert.", parent=self)
        self.destroy()

    def _execute_import(self) -> None:
        if self._is_read_only():
            messagebox.showwarning(
                "Nur lesend",
                "data.db ist gesperrt. Bitte zuerst „DaBa entsperren…“ (Tages-PIN TTMMJJ) ausführen.",
                parent=self,
            )
            return

        target_cols = [v.get().strip() for v in self.header_vars]
        invalid = [c for c in target_cols if c not in self.schema_names]
        self._validate_headers()
        if invalid:
            bad = ", ".join(invalid)
            messagebox.showerror(
                "Schema-Fehler",
                f"Spaltenname {bad} findet keine Übereinstimmung mit vorhandenem Datenbankschema.",
                parent=self,
            )
            return

        if not target_cols or not self.rows:
            messagebox.showwarning("Keine Daten", "Keine importierbaren Zeilen vorhanden.", parent=self)
            return

        conflict_mode = self.v_conflict.get()
        unique_candidates = [c for c in ("extern_key", "code") if c in target_cols]
        conflict_col = unique_candidates[0] if unique_candidates else None

        conn = self._connect(read_only=False)
        imported = 0
        try:
            with conn:
                placeholders = ", ".join("?" for _ in target_cols)
                col_list = ", ".join(target_cols)
                for row in self.rows:
                    vals = [row[i] if i < len(row) else "" for i in range(len(target_cols))]
                    if not any(v.strip() for v in vals):
                        continue
                    if conflict_mode == "skip" and conflict_col:
                        c_idx = target_cols.index(conflict_col)
                        exists = conn.execute(
                            f"SELECT 1 FROM {self.table_name} WHERE {conflict_col}=? LIMIT 1",
                            (vals[c_idx],),
                        ).fetchone()
                        if exists:
                            continue
                    if conflict_mode == "insert_only":
                        sql = f"INSERT OR IGNORE INTO {self.table_name} ({col_list}) VALUES ({placeholders})"
                    elif conflict_col:
                        updates = ", ".join(f"{c}=excluded.{c}" for c in target_cols if c != conflict_col)
                        sql = (
                            f"INSERT INTO {self.table_name} ({col_list}) VALUES ({placeholders}) "
                            f"ON CONFLICT({conflict_col}) DO UPDATE SET {updates}"
                        ) if updates else f"INSERT OR IGNORE INTO {self.table_name} ({col_list}) VALUES ({placeholders})"
                    else:
                        sql = f"INSERT INTO {self.table_name} ({col_list}) VALUES ({placeholders})"
                    conn.execute(sql, vals)
                    imported += 1
        except Exception as exc:
            messagebox.showerror("Importfehler", f"Import abgebrochen:\n{exc}", parent=self)
            return
        finally:
            conn.close()

        if callable(self.on_completed):
            self.on_completed("import", imported)
        messagebox.showinfo("Import fertig", f"{imported} Datensätze in {self.table_name} importiert.", parent=self)
        self.destroy()
