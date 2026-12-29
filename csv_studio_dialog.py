from __future__ import annotations

import csv
import json
import sqlite3
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable, Optional

from brief_engine import write_log
from db_core import connect_sqlite, init_me_db, resolve_me_db_path
from ui_theme import PALETTE


NUMERIC_COLS = {
    "id",
    "klasse_code",
    "sendung_aktiv",
    "aktiv",
    "sort_order",
    "alter_preis",
    "neuer_preis",
    "differenz",
    "steigerung_prozent",
    "kostensteigerung_pct",
    "basis_preis",
    "mwst_pct",
}
DECIMAL_PREVIEW_COLS = {
    "alter_preis",
    "neuer_preis",
    "differenz",
    "steigerung_prozent",
    "kostensteigerung_pct",
    "basis_preis",
    "mwst_pct",
}
COL_WIDTH = 152


class CsvStudioDialog(tk.Toplevel):
    """Fullsize CSV Studio fuer Import & Export inkl. mitscrollender Spaltenleiste,
    Drag-and-Drop, Checkboxen pro Spalte, Spalten-Nach-Vorn-Sortierung, Schema-Vorlagen,
    Schema-Referenz & Pruefung."""

    def __init__(
        self,
        parent: tk.Misc,
        db_path: Path,
        table_name: str,
        mode: str = "import",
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

        self.title(f"CSV Studio - {self.table_name} ({'Export' if self.mode == 'export' else 'Import'})")
        self.transient(parent)
        self.resizable(True, True)
        self.geometry("1320x800")
        self.minsize(960, 580)
        self.configure(bg=PALETTE["bg_app"])

        self.schema_cols: list[dict[str, Any]] = []
        self.schema_names: set[str] = set()
        self.schema_examples: dict[str, str] = {}

        self.columns: list[str] = []
        self.rows: list[list[str]] = []
        self.header_vars: list[tk.StringVar] = []
        self.header_entries: list[ttk.Entry] = []
        self.header_enabled_vars: list[tk.BooleanVar] = []
        self.header_status_labels: list[tk.Label] = []
        self.card_frames: list[tk.Frame] = []
        self.focused_col_idx: int = 0

        self._drag_col_idx: Optional[int] = None
        self._drag_start_x: int = 0
        self._syncing_scroll: bool = False
        self._schema_popup: Optional[tk.Toplevel] = None
        self._saved_schemas: list[dict[str, Any]] = []

        self.v_delimiter = tk.StringVar(value=";")
        self.v_encoding = tk.StringVar(value="utf-8-sig")
        self.v_conflict = tk.StringVar(value="upsert")
        self.v_export_header = tk.BooleanVar(value=True)
        self.blank_export_headers: list[bool] = []
        self.v_show_legacy = tk.BooleanVar(value=False)
        self.v_schema_name = tk.StringVar(value="")
        self.v_status = tk.StringVar(value="Bereit.")
        self.v_lock_info = tk.StringVar(value="")
        self.v_schema_example = tk.StringVar(value="Spalte anklicken für DB-Beispiel.")
        self._schema_visible: bool = (self.mode == "import")

        self._ensure_schema_store()
        self._reload_saved_schemas()
        self._load_schema_and_examples()
        self._build_ui()
        self._refresh_lock_badge()

        if self.mode == "export":
            self._load_table_for_export()
        elif self._initial_rows:
            self._load_records_into_studio(self._initial_rows)
        else:
            self.after(60, self._browse_import_file)

        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.update_idletasks()
        try:
            self.grab_set()
        except tk.TclError:
            pass
        self.after(80, self._force_preview_paint)

    def _on_close(self) -> None:
        self._close_schema_popup()
        self.destroy()

    def _connect(self, read_only: bool = True) -> sqlite3.Connection:
        return connect_sqlite(self.db_path, read_only=read_only)

    def _connect_me(self) -> sqlite3.Connection:
        me_path = resolve_me_db_path()
        init_me_db(me_path)
        return connect_sqlite(me_path, read_only=False)

    def _ensure_schema_store(self) -> None:
        try:
            conn = self._connect_me()
            try:
                with conn:
                    conn.execute(
                        """
                        CREATE TABLE IF NOT EXISTS csv_studio_schemas (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            table_name TEXT NOT NULL,
                            name TEXT NOT NULL,
                            payload_json TEXT NOT NULL,
                            aktualisiert_am TEXT DEFAULT (datetime('now', 'localtime')),
                            UNIQUE(table_name, name)
                        )
                        """
                    )
            finally:
                conn.close()
        except Exception as exc:
            write_log("WARN", f"CsvStudio Schema-Speicher konnte nicht initialisiert werden: {exc}")

    def _reload_saved_schemas(self) -> None:
        self._saved_schemas = []
        try:
            conn = self._connect_me()
            try:
                rows = conn.execute(
                    "SELECT id, name, payload_json FROM csv_studio_schemas "
                    "WHERE table_name = ? ORDER BY name COLLATE NOCASE",
                    (self.table_name,),
                ).fetchall()
                self._saved_schemas = [dict(r) for r in rows]
            finally:
                conn.close()
        except Exception as exc:
            write_log("WARN", f"CsvStudio Schemas konnten nicht geladen werden: {exc}")
        if self._schema_popup is not None and self._schema_popup.winfo_exists():
            self._rebuild_schema_popup_rows()

    def _current_schema_payload(self) -> list[dict[str, Any]]:
        items: list[dict[str, Any]] = []
        for idx, col in enumerate(self.columns):
            name = self.header_vars[idx].get().strip() if idx < len(self.header_vars) else col
            enabled = bool(self.header_enabled_vars[idx].get()) if idx < len(self.header_enabled_vars) else True
            items.append({"name": name or col, "enabled": enabled})
        return items

    def _canonical_payload_json(self, payload: list[dict[str, Any]]) -> str:
        normalized = [
            {"name": str(it.get("name") or "").strip(), "enabled": bool(it.get("enabled", True))}
            for it in payload
        ]
        return json.dumps(normalized, ensure_ascii=False, separators=(",", ":"))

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
                        example_val = s[:36] + ("..." if len(s) > 36 else "")
                except Exception:
                    example_val = "-"
                self.schema_examples[col_name] = example_val
        finally:
            conn.close()

    def _visible_schema_cols(self) -> list[dict[str, Any]]:
        show_legacy = bool(self.v_show_legacy.get())
        out: list[dict[str, Any]] = []
        for item in self.schema_cols:
            cname = str(item["name"])
            if self.table_name == "kunden" and cname == "email" and not show_legacy:
                continue
            out.append(item)
        return out

    def _is_read_only(self) -> bool:
        try:
            return bool(self.get_read_only())
        except Exception:
            return False

    def _refresh_lock_badge(self) -> None:
        if self._is_read_only():
            self.v_lock_info.set("DaBa: Nur lesend (Import gesperrt)")
            if hasattr(self, "lbl_lock"):
                self.lbl_lock.configure(foreground="#b91c1c")
            state_import = tk.DISABLED if self.mode == "import" else tk.NORMAL
            for btn_name in ("btn_exec", "btn_exec_top"):
                if hasattr(self, btn_name):
                    getattr(self, btn_name).configure(state=state_import)
        else:
            self.v_lock_info.set("DaBa: Schreibmodus aktiv")
            if hasattr(self, "lbl_lock"):
                self.lbl_lock.configure(foreground="#15803d")
            for btn_name in ("btn_exec", "btn_exec_top"):
                if hasattr(self, btn_name):
                    getattr(self, btn_name).configure(state=tk.NORMAL)

    def _unlock_db_clicked(self) -> None:
        if not callable(self.on_unlock_request):
            messagebox.showinfo(
                "Hinweis",
                "Bitte data.db im Hauptfenster ueber „DaBa entsperren“ (Tages-PIN TTMMJJ) entsperren.",
                parent=self,
            )
            return
        if self.on_unlock_request(self):
            self._refresh_lock_badge()
            self.v_status.set("Datenbank entsperrt - Import jetzt freigegeben.")

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        exec_label = "Export jetzt" if self.mode == "export" else "Import jetzt"
        exec_cmd = self._execute_export if self.mode == "export" else self._execute_import

        top = ttk.Frame(self, padding=(10, 8, 10, 6))
        top.grid(row=0, column=0, sticky="ew")

        ttk.Label(
            top,
            text=f"CSV Studio · {self.table_name} ({'EXPORT' if self.mode == 'export' else 'IMPORT'})",
            font=("Segoe UI", 11, "bold"),
            foreground=PALETTE["accent"],
        ).pack(side=tk.LEFT, padx=(0, 10))

        if self.mode == "import":
            ttk.Button(top, text="CSV/Excel laden…", command=self._browse_import_file).pack(side=tk.LEFT, padx=(0, 6))
            ttk.Label(top, text="Konflikt:").pack(side=tk.LEFT, padx=(4, 2))
            ttk.Combobox(
                top,
                textvariable=self.v_conflict,
                state="readonly",
                width=12,
                values=["upsert", "skip", "insert_only"],
            ).pack(side=tk.LEFT, padx=(0, 6))

        ttk.Label(top, text="Trenn:").pack(side=tk.LEFT, padx=(2, 2))
        ttk.Combobox(top, textvariable=self.v_delimiter, width=3, values=[";", ",", "\t"]).pack(side=tk.LEFT, padx=(0, 6))

        ttk.Label(top, text="Enc:").pack(side=tk.LEFT, padx=(2, 2))
        ttk.Combobox(
            top, textvariable=self.v_encoding, state="readonly", width=9, values=["utf-8-sig", "cp1252", "utf-8"]
        ).pack(side=tk.LEFT, padx=(0, 8))

        # Beruhigter Aktionen-Button (Markierte nach vorn / Reset / Alle an / Alle aus)
        actions_btn = ttk.Menubutton(top, text="Aktionen")
        actions_menu = tk.Menu(actions_btn, tearoff=False)
        actions_menu.add_command(label="Markierte nach vorn", command=self._move_checked_columns_to_front)
        actions_menu.add_command(label="Reset (Standardreihenfolge)", command=self._reset_columns)
        actions_menu.add_separator()
        actions_menu.add_command(label="Alle aktivieren (☑)", command=lambda: self._set_all_col_checks(True))
        actions_menu.add_command(label="Alle deaktivieren (☐)", command=lambda: self._set_all_col_checks(False))
        actions_menu.add_separator()
        actions_menu.add_command(label="+ Leerspalte…", command=self._open_add_blank_column_dialog)
        if self.mode == "export":
            actions_menu.add_checkbutton(
                label="Kopfzeile exportieren",
                variable=self.v_export_header,
                command=lambda: self.v_status.set(
                    "Export: Kopfzeile aktiv." if self.v_export_header.get() else "Export: ohne Kopfzeile."
                ),
            )
        actions_btn["menu"] = actions_menu
        actions_btn.pack(side=tk.LEFT, padx=(0, 10))

        # Schema-Vorlagen: beim Oeffnen leer, eigener Name tippbar, Dropdown mit × zum Loeschen, gruener Haken zum Speichern
        ttk.Label(top, text="Schema:").pack(side=tk.LEFT, padx=(0, 4))
        self.ent_schema = ttk.Entry(top, textvariable=self.v_schema_name, width=18)
        self.ent_schema.pack(side=tk.LEFT, padx=(0, 2))
        self.ent_schema.bind("<Return>", lambda _e: self._save_current_schema())

        self.btn_schema_popup = ttk.Button(top, text="▼", width=3, command=self._toggle_schema_popup)
        self.btn_schema_popup.pack(side=tk.LEFT, padx=(0, 4))

        self.btn_save_schema = tk.Button(
            top,
            text="✓",
            command=self._save_current_schema,
            bg="#15803d",
            activebackground="#166534",
            fg="#ffffff",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            font=("Segoe UI", 10, "bold"),
            padx=7,
            pady=1,
            cursor="hand2",
        )
        self.btn_save_schema.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_toggle_schema = ttk.Button(
            top,
            text="DB-Spalten ◂" if self._schema_visible else "DB-Spalten ▸",
            command=self._toggle_schema_panel,
        )
        self.btn_toggle_schema.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_exec_top = ttk.Button(top, text=exec_label, style="Primary.TButton", command=exec_cmd)
        self.btn_exec_top.pack(side=tk.RIGHT, padx=(6, 0))

        self.lbl_lock = ttk.Label(top, textvariable=self.v_lock_info, font=("Segoe UI", 9, "bold"))
        self.lbl_lock.pack(side=tk.RIGHT, padx=(8, 0))

        self.pane = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        self.pane.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 6))

        left = ttk.Frame(self.pane)
        left.columnconfigure(0, weight=1)
        left.rowconfigure(1, weight=1, minsize=240)

        col_bar_frame = ttk.LabelFrame(
            left,
            text="Spalten-Studio (Ziehen zum Sortieren · Umbenennen · Haken = Im-/Export)",
            padding=6,
        )
        col_bar_frame.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        col_bar_frame.columnconfigure(0, weight=1)

        self.col_canvas = tk.Canvas(col_bar_frame, height=96, bg=PALETTE["bg_surface"], highlightthickness=0)
        self.col_canvas.grid(row=0, column=0, sticky="ew")
        col_xsb = ttk.Scrollbar(col_bar_frame, orient="horizontal", command=self.col_canvas.xview)
        col_xsb.grid(row=1, column=0, sticky="ew")
        self.col_canvas.configure(xscrollcommand=col_xsb.set)

        self.col_inner = ttk.Frame(self.col_canvas)
        self.col_canvas.create_window((0, 0), window=self.col_inner, anchor="nw")
        self.col_inner.bind(
            "<Configure>",
            lambda _e: self.col_canvas.configure(scrollregion=self.col_canvas.bbox("all")),
        )

        self.tbl_frame = ttk.LabelFrame(left, text="Datenvorschau", padding=6)
        self.tbl_frame.grid(row=1, column=0, sticky="nsew")
        self.tbl_frame.columnconfigure(0, weight=1)
        self.tbl_frame.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(self.tbl_frame, show="headings", selectmode="browse")
        self.tree.grid(row=0, column=0, sticky="nsew")
        ysb = ttk.Scrollbar(self.tbl_frame, orient="vertical", command=self.tree.yview)
        xsb = ttk.Scrollbar(self.tbl_frame, orient="horizontal", command=self._on_tree_xview_cmd)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")

        self.pane.add(left, weight=4)

        self.schema_box = ttk.LabelFrame(self.pane, text=f"DB-Spalten ({self.table_name})", padding=6)
        self.schema_box.columnconfigure(0, weight=1)
        self.schema_box.rowconfigure(2, weight=1)

        ttk.Label(
            self.schema_box,
            text="Doppelklick übernimmt in aktive Spalte:",
            style="Muted.TLabel",
            wraplength=190,
        ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 4))

        if self.table_name == "kunden":
            ttk.Checkbutton(
                self.schema_box,
                text="Legacy „email“ zeigen",
                variable=self.v_show_legacy,
                command=self._rebuild_schema_tree,
            ).grid(row=1, column=0, columnspan=2, sticky="w", pady=(0, 4))

        self.schema_tree = ttk.Treeview(self.schema_box, columns=("col",), show="headings", height=18)
        self.schema_tree.heading("col", text="Spalte")
        self.schema_tree.column("col", width=175, minwidth=120, anchor=tk.W, stretch=True)
        self.schema_tree.grid(row=2, column=0, sticky="nsew")
        ssb = ttk.Scrollbar(self.schema_box, orient="vertical", command=self.schema_tree.yview)
        self.schema_tree.configure(yscrollcommand=ssb.set)
        ssb.grid(row=2, column=1, sticky="ns")

        self._rebuild_schema_tree()

        self.schema_tree.bind("<<TreeviewSelect>>", self._on_schema_select)
        self.schema_tree.bind("<Double-1>", lambda _e: self._apply_schema_col_to_focused())

        ex_box = tk.Frame(
            self.schema_box,
            bg=PALETTE["bg_subtle"],
            highlightbackground=PALETTE["border"],
            highlightthickness=1,
            padx=6,
            pady=5,
        )
        ex_box.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(6, 0))
        tk.Label(
            ex_box,
            text="DB-Beispiel:",
            bg=PALETTE["bg_subtle"],
            fg=PALETTE["text_muted"],
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            ex_box,
            textvariable=self.v_schema_example,
            bg=PALETTE["bg_subtle"],
            fg=PALETTE["text"],
            font=("Segoe UI", 9),
            anchor="w",
            justify=tk.LEFT,
            wraplength=180,
        ).pack(fill=tk.X, pady=(2, 0))

        ttk.Button(
            self.schema_box,
            text="In aktive Spalte übernehmen",
            command=self._apply_schema_col_to_focused,
        ).grid(row=4, column=0, columnspan=2, sticky="ew", pady=(6, 0))

        if self._schema_visible:
            self.pane.add(self.schema_box, weight=0)

        bottom = ttk.Frame(self, padding=(10, 6, 10, 10))
        bottom.grid(row=2, column=0, sticky="ew")

        ttk.Label(bottom, textvariable=self.v_status, style="Muted.TLabel").pack(side=tk.LEFT)
        ttk.Button(bottom, text="Abbrechen", command=self._on_close).pack(side=tk.RIGHT)
        self.btn_exec = ttk.Button(bottom, text=exec_label, style="Primary.TButton", command=exec_cmd)
        self.btn_exec.pack(side=tk.RIGHT, padx=(0, 8))

        ttk.Separator(bottom, orient=tk.VERTICAL).pack(side=tk.RIGHT, fill=tk.Y, padx=10)
        ttk.Button(bottom, text="DaBa entsperren…", command=self._unlock_db_clicked).pack(side=tk.RIGHT)

    # ------------------------------------------------------ Schema-Vorlagen Popup
    def _close_schema_popup(self) -> None:
        if self._schema_popup is not None:
            try:
                if self._schema_popup.winfo_exists():
                    self._schema_popup.destroy()
            except Exception:
                pass
            self._schema_popup = None

    def _toggle_schema_popup(self) -> None:
        if self._schema_popup is not None and self._schema_popup.winfo_exists():
            self._close_schema_popup()
            return

        self._reload_saved_schemas()
        self.update_idletasks()

        pop = tk.Toplevel(self)
        pop.wm_overrideredirect(True)
        pop.configure(bg=PALETTE["border_strong"], padx=1, pady=1)

        x = self.ent_schema.winfo_rootx()
        y = self.btn_schema_popup.winfo_rooty() + self.btn_schema_popup.winfo_height() + 2
        w = max(290, (self.btn_save_schema.winfo_rootx() + self.btn_save_schema.winfo_width()) - x)
        pop.wm_geometry(f"{w}x250+{x}+{y}")

        top_hdr = tk.Frame(pop, bg=PALETTE["bg_subtle"], padx=6, pady=3)
        top_hdr.pack(fill=tk.X)
        tk.Label(
            top_hdr,
            text="Schema-Vorlagen (Klick = Laden · × = Löschen)",
            bg=PALETTE["bg_subtle"],
            fg=PALETTE["text"],
            font=("Segoe UI", 8, "bold"),
        ).pack(side=tk.LEFT)
        tk.Button(
            top_hdr,
            text="×",
            relief=tk.FLAT,
            bg=PALETTE["bg_subtle"],
            fg=PALETTE["text_muted"],
            font=("Segoe UI", 9, "bold"),
            command=self._close_schema_popup,
        ).pack(side=tk.RIGHT)

        inner = tk.Frame(pop, bg=PALETTE["bg_surface"])
        inner.pack(fill=tk.BOTH, expand=True)
        inner.columnconfigure(0, weight=1)
        inner.rowconfigure(0, weight=1)

        canvas = tk.Canvas(inner, bg=PALETTE["bg_surface"], highlightthickness=0)
        sb = ttk.Scrollbar(inner, orient="vertical", command=canvas.yview)
        rows_frame = tk.Frame(canvas, bg=PALETTE["bg_surface"])
        rows_frame.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        win_id = canvas.create_window((0, 0), window=rows_frame, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(win_id, width=e.width))
        canvas.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")

        self._schema_popup = pop
        self._schema_rows_frame = rows_frame
        self._rebuild_schema_popup_rows()

        pop.lift()
        try:
            pop.attributes("-topmost", True)
            pop.after(120, lambda: pop.winfo_exists() and pop.attributes("-topmost", False))
        except Exception:
            pass
        pop.bind("<Escape>", lambda _e: self._close_schema_popup())

    def _rebuild_schema_popup_rows(self) -> None:
        if not hasattr(self, "_schema_rows_frame") or not self._schema_rows_frame.winfo_exists():
            return
        for w in self._schema_rows_frame.winfo_children():
            w.destroy()

        builtins = self._builtin_presets_for_table()
        for preset_name in builtins:
            row = tk.Frame(self._schema_rows_frame, bg=PALETTE["bg_surface"], padx=6, pady=2)
            row.pack(fill=tk.X)
            tk.Button(
                row,
                text=f"[Standard] {preset_name}",
                anchor="w",
                relief=tk.FLAT,
                bg=PALETTE["bg_surface"],
                activebackground=PALETTE["accent_soft"],
                fg=PALETTE["text_muted"],
                font=("Segoe UI", 9),
                command=lambda pn=preset_name: self._apply_builtin_preset(pn),
            ).pack(side=tk.LEFT, fill=tk.X, expand=True)
            tk.Frame(self._schema_rows_frame, bg=PALETTE["bg_subtle"], height=1).pack(fill=tk.X)

        if not self._saved_schemas:
            tk.Label(
                self._schema_rows_frame,
                text="(Noch keine eigenen Schemas gespeichert)",
                bg=PALETTE["bg_surface"],
                fg=PALETTE["text_muted"],
                pady=8,
                font=("Segoe UI", 8),
            ).pack(fill=tk.X)
            return

        for rec in self._saved_schemas:
            sname = str(rec["name"])
            row = tk.Frame(self._schema_rows_frame, bg=PALETTE["bg_surface"], padx=6, pady=2)
            row.pack(fill=tk.X)

            tk.Button(
                row,
                text=sname,
                anchor="w",
                relief=tk.FLAT,
                bg=PALETTE["bg_surface"],
                activebackground=PALETTE["accent_soft"],
                fg=PALETTE["text"],
                font=("Segoe UI", 9),
                command=lambda r=rec: self._apply_saved_schema(r),
            ).pack(side=tk.LEFT, fill=tk.X, expand=True)

            tk.Button(
                row,
                text="×",
                width=2,
                relief=tk.FLAT,
                bg=PALETTE["danger_hover"],
                fg=PALETTE["danger"],
                activebackground="#fecaca",
                font=("Segoe UI", 9, "bold"),
                command=lambda n=sname: self._delete_saved_schema(n),
            ).pack(side=tk.RIGHT, padx=(2, 0))

            tk.Frame(self._schema_rows_frame, bg=PALETTE["bg_subtle"], height=1).pack(fill=tk.X)

    def _save_current_schema(self) -> None:
        if not self.columns:
            messagebox.showwarning("Keine Spalten", "Es sind noch keine Spalten geladen.", parent=self)
            return
        name = self.v_schema_name.get().strip()
        if not name:
            messagebox.showwarning("Name fehlt", "Bitte zuerst einen Namen für das neue Schema eingeben.", parent=self)
            self.ent_schema.focus_set()
            return

        payload = self._current_schema_payload()
        payload_json = self._canonical_payload_json(payload)

        self._reload_saved_schemas()
        # Inhalts-Duplikat abfangen
        for existing in self._saved_schemas:
            ex_name = str(existing["name"])
            ex_json = str(existing["payload_json"])
            if ex_json == payload_json:
                if ex_name.lower() == name.lower():
                    messagebox.showinfo(
                        "Bereits gespeichert",
                        f"Das Schema „{ex_name}“ ist mit genau diesem Inhalt bereits gespeichert.",
                        parent=self,
                    )
                else:
                    messagebox.showwarning(
                        "Inhalt bereits vorhanden",
                        f"Genau diese Spaltenanordnung und -auswahl ist bereits unter dem Namen „{ex_name}“ gespeichert.",
                        parent=self,
                    )
                return

        # Namenskollision bei anderem Inhalt abfragen
        existing_same_name = next(
            (str(r["name"]) for r in self._saved_schemas if str(r["name"]).lower() == name.lower()),
            None,
        )
        if existing_same_name is not None:
            if not messagebox.askyesno(
                "Schema überschreiben?",
                f"Ein Schema namens „{existing_same_name}“ existiert bereits mit anderem Inhalt.\nÜberschreiben?",
                parent=self,
            ):
                return
            name = existing_same_name

        try:
            conn = self._connect_me()
            try:
                with conn:
                    conn.execute(
                        "INSERT INTO csv_studio_schemas(table_name, name, payload_json) VALUES(?, ?, ?) "
                        "ON CONFLICT(table_name, name) DO UPDATE SET "
                        "payload_json=excluded.payload_json, aktualisiert_am=datetime('now', 'localtime')",
                        (self.table_name, name, payload_json),
                    )
            finally:
                conn.close()
        except Exception as exc:
            write_log("ERROR", f"CsvStudio Schema speichern fehlgeschlagen ({name}): {exc}")
            messagebox.showerror("Speicherfehler", f"Schema konnte nicht gespeichert werden:\n{exc}", parent=self)
            return

        self._reload_saved_schemas()
        self.v_schema_name.set(name)
        write_log("INFO", f"CsvStudio Schema gespeichert ({self.table_name}): {name}")
        self.v_status.set(f"Schema „{name}“ gespeichert.")

    def _delete_saved_schema(self, schema_name: str) -> None:
        parent_win = self._schema_popup if (self._schema_popup and self._schema_popup.winfo_exists()) else self
        if not messagebox.askyesno(
            "Schema löschen",
            f"Schema „{schema_name}“ wirklich unwiderruflich löschen?",
            parent=parent_win,
        ):
            return
        try:
            conn = self._connect_me()
            try:
                with conn:
                    conn.execute(
                        "DELETE FROM csv_studio_schemas WHERE table_name = ? AND name = ?",
                        (self.table_name, schema_name),
                    )
            finally:
                conn.close()
        except Exception as exc:
            messagebox.showerror("Löschfehler", f"Schema konnte nicht gelöscht werden:\n{exc}", parent=parent_win)
            return

        if self.v_schema_name.get().strip().lower() == schema_name.lower():
            self.v_schema_name.set("")
        self._reload_saved_schemas()
        self.v_status.set(f"Schema „{schema_name}“ gelöscht.")

    def _apply_saved_schema(self, rec: dict[str, Any]) -> None:
        self._close_schema_popup()
        if not self.columns:
            return
        sname = str(rec["name"])
        try:
            spec = json.loads(str(rec["payload_json"]))
        except Exception as exc:
            messagebox.showerror("Schema-Fehler", f"Schema „{sname}“ ist beschädigt:\n{exc}", parent=self)
            return
        if not isinstance(spec, list):
            return

        current_names = [
            (self.header_vars[i].get().strip() or self.columns[i]) for i in range(len(self.columns))
        ]
        unused_indices = list(range(len(self.columns)))
        new_order: list[int] = []
        new_names: list[str] = []
        new_enabled: list[bool] = []

        for entry in spec:
            target = str(entry.get("name") or "").strip()
            flag = bool(entry.get("enabled", True))
            match_idx = next((i for i in unused_indices if current_names[i] == target), None)
            if match_idx is None:
                match_idx = next((i for i in unused_indices if current_names[i].lower() == target.lower()), None)
            if match_idx is not None:
                unused_indices.remove(match_idx)
                new_order.append(match_idx)
                new_names.append(target or current_names[match_idx])
                new_enabled.append(flag)

        for rem_idx in unused_indices:
            new_order.append(rem_idx)
            new_names.append(current_names[rem_idx])
            new_enabled.append(False)

        self.columns = new_names
        self.rows = [[row[i] if i < len(row) else "" for i in new_order] for row in self.rows]
        self._rebuild_column_studio_and_tree()
        for i, flag in enumerate(new_enabled):
            if i < len(self.header_enabled_vars):
                self.header_enabled_vars[i].set(flag)
        self._validate_headers()
        self.col_canvas.xview_moveto(0.0)
        self.tree.xview_moveto(0.0)
        self.v_schema_name.set(sname)
        self.v_status.set(f"Schema „{sname}“ angewendet.")

    def _builtin_presets_for_table(self) -> list[str]:
        if self.table_name == "kunden":
            return ["Alle Spalten", "Kontakt-Kern"]
        if self.table_name == "katalog":
            return ["Alle Spalten", "Katalog-Kern"]
        return ["Alle Spalten"]

    def _apply_builtin_preset(self, preset: str) -> None:
        self._close_schema_popup()
        if not self.header_enabled_vars:
            return
        if preset == "Alle Spalten":
            for var in self.header_enabled_vars:
                var.set(True)
        elif preset == "Kontakt-Kern":
            core = {"extern_key", "firma", "person", "nachname", "vorname", "strasse", "plz", "ort", "mail", "sendung_aktiv"}
            for idx, var in enumerate(self.header_enabled_vars):
                col_name = (self.header_vars[idx].get().strip() or self.columns[idx]).lower()
                var.set(col_name in core)
        elif preset == "Katalog-Kern":
            core = {"code", "bezeichnung", "art", "gruppe_code", "basis_preis", "mwst_pct", "aktiv"}
            for idx, var in enumerate(self.header_enabled_vars):
                col_name = (self.header_vars[idx].get().strip() or self.columns[idx]).lower()
                var.set(col_name in core)
        self._validate_headers()
        self.v_schema_name.set("")
        self.v_status.set(f"Standard-Vorlage „{preset}“ angewendet.")

    def _on_tree_xview_cmd(self, *args: Any) -> None:
        self.tree.xview(*args)
        if not self._syncing_scroll:
            self._syncing_scroll = True
            try:
                first = self.tree.xview()[0]
                self.col_canvas.xview_moveto(first)
            finally:
                self._syncing_scroll = False

    def _toggle_schema_panel(self) -> None:
        if self._schema_visible:
            try:
                self.pane.forget(self.schema_box)
            except tk.TclError:
                pass
            self._schema_visible = False
            self.btn_toggle_schema.configure(text="DB-Spalten ▸")
        else:
            self.pane.add(self.schema_box, weight=0)
            self._schema_visible = True
            self.btn_toggle_schema.configure(text="DB-Spalten ◂")
        self.update_idletasks()

    def _on_schema_select(self, _event: Any = None) -> None:
        sel = self.schema_tree.selection()
        if not sel:
            self.v_schema_example.set("Spalte anklicken für DB-Beispiel.")
            return
        cname = str(sel[0])
        ex = self.schema_examples.get(cname, "(leer)")
        self.v_schema_example.set(f"{cname}: {ex}")

    def _rebuild_schema_tree(self) -> None:
        self.schema_tree.delete(*self.schema_tree.get_children())
        for item in self._visible_schema_cols():
            cname = str(item["name"])
            self.schema_tree.insert("", tk.END, iid=cname, values=(cname,))

    def _set_all_col_checks(self, enabled: bool) -> None:
        for var in self.header_enabled_vars:
            var.set(enabled)
        self._validate_headers()

    def _move_checked_columns_to_front(self) -> None:
        if not self.columns or not self.header_enabled_vars:
            return
        checked_idx = [i for i, v in enumerate(self.header_enabled_vars) if bool(v.get())]
        unchecked_idx = [i for i, v in enumerate(self.header_enabled_vars) if not bool(v.get())]
        if not checked_idx or not unchecked_idx:
            return
        order = checked_idx + unchecked_idx
        self.columns = [(self.header_vars[i].get().strip() or self.columns[i]) for i in order]
        enabled_after = [bool(self.header_enabled_vars[i].get()) for i in order]
        self.rows = [[row[i] if i < len(row) else "" for i in order] for row in self.rows]
        self._rebuild_column_studio_and_tree()
        for i, flag in enumerate(enabled_after):
            if i < len(self.header_enabled_vars):
                self.header_enabled_vars[i].set(flag)
        self._validate_headers()
        self.col_canvas.xview_moveto(0.0)
        self.tree.xview_moveto(0.0)
        self.v_status.set(f"{len(checked_idx)} markierte Spalten nach vorn verschoben.")

    def _apply_schema_col_to_focused(self) -> None:
        sel = self.schema_tree.selection()
        if not sel or not self.header_vars:
            return
        target_name = str(sel[0])
        idx = max(0, min(len(self.header_vars) - 1, self.focused_col_idx))
        self.header_vars[idx].set(target_name)
        self._validate_headers()

    def _reset_columns(self) -> None:
        vis_names = [str(c["name"]) for c in self._visible_schema_cols()]
        ordered = [c for c in vis_names if c in self.columns]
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
            cols = [str(r["name"]) for r in self._visible_schema_cols()] or [str(r["name"]) for r in self.schema_cols]
            if not cols:
                self.v_status.set("Keine Spalten im Schema gefunden.")
                write_log("WARN", f"CsvStudio {self.table_name}: keine Schema-Spalten gefunden.")
                return
            quoted = ", ".join(f'"{c}"' for c in cols)
            fetched = conn.execute(f"SELECT {quoted} FROM {self.table_name}").fetchall()
            self.columns = cols
            self.rows = [["" if r[i] is None else str(r[i]) for i in range(len(cols))] for r in fetched]
        except Exception as exc:
            self.v_status.set(f"Ladefehler: {exc}")
            write_log("ERROR", f"CsvStudio {self.table_name} Ladefehler: {exc}")
            messagebox.showerror("Ladefehler", f"Tabelle {self.table_name} konnte nicht geladen werden:\n{exc}", parent=self)
            return
        finally:
            conn.close()
        write_log("INFO", f"CsvStudio loaded {self.table_name}: rows={len(self.rows)} cols={len(self.columns)}")
        self._rebuild_column_studio_and_tree()
        self.update_idletasks()
        self.v_status.set(f"{len(self.rows)} Datensaetze aus {self.table_name} geladen (Spalten: {len(self.columns)}).")

    def _browse_import_file(self) -> None:
        path = filedialog.askopenfilename(
            parent=self,
            title="CSV-Datei fuer Import waehlen",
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
            messagebox.showwarning("Leer", "Die CSV-Datei enthaelt keine Daten.", parent=self)
            return
        raw_headers = list(reader[0])
        while raw_headers and not (raw_headers[-1] or "").strip():
            raw_headers.pop()
        headers: list[str] = []
        seen: dict[str, int] = {}
        for i, h in enumerate(raw_headers, start=1):
            clean = (h or "").strip() or f"spalte_{i}"
            if clean in seen:
                seen[clean] += 1
                clean = f"{clean}_{seen[clean]}"
            else:
                seen[clean] = 1
            headers.append(clean)
        col_len = len(headers)
        data_rows = [
            [(r[i] if i < len(r) else "").strip() for i in range(col_len)]
            for r in reader[1:]
            if any((c or "").strip() for c in r)
        ]
        self.columns = headers
        self.rows = data_rows
        self.blank_export_headers = [False] * col_len
        self._rebuild_column_studio_and_tree()
        self.update_idletasks()
        write_log("INFO", f"CsvStudio import loaded {Path(path).name}: rows={len(self.rows)} cols={len(self.columns)}")
        self.v_status.set(f"{len(self.rows)} Zeilen aus {Path(path).name} geladen.")

    def _load_records_into_studio(self, records: list[dict[str, Any]]) -> None:
        cols = [str(r["name"]) for r in self._visible_schema_cols()]
        self.columns = cols
        self.rows = [["" if rec.get(c) is None else str(rec.get(c)) for c in cols] for rec in records]
        self._rebuild_column_studio_and_tree()
        self.update_idletasks()
        write_log("INFO", f"CsvStudio records loaded: rows={len(self.rows)} cols={len(self.columns)}")
        self.v_status.set(f"{len(self.rows)} Datensaetze uebernommen (Spalten: {len(self.columns)}).")

    def _rebuild_column_studio_and_tree(self) -> None:
        for w in self.col_inner.winfo_children():
            w.destroy()
        self.header_vars.clear()
        self.header_entries.clear()
        self.header_enabled_vars.clear()
        self.header_status_labels.clear()
        self.card_frames.clear()

        for idx, col_name in enumerate(self.columns):
            card = tk.Frame(
                self.col_inner,
                bg=PALETTE["bg_subtle"],
                highlightbackground=PALETTE["border"],
                highlightthickness=1,
                width=COL_WIDTH - 4,
                height=86,
                padx=6,
                pady=4,
            )
            card.pack_propagate(False)
            card.grid(row=0, column=idx, padx=(0, 4), sticky="ns")
            self.card_frames.append(card)

            top_row = tk.Frame(card, bg=PALETTE["bg_subtle"])
            top_row.pack(fill=tk.X)

            handle = tk.Label(
                top_row,
                text=f":: Sp. {idx + 1}",
                bg=PALETTE["bg_subtle"],
                fg=PALETTE["text_muted"],
                font=("Segoe UI", 8, "bold"),
                cursor="fleur",
            )
            handle.pack(side=tk.LEFT)
            handle.bind("<ButtonPress-1>", lambda e, i=idx: self._on_drag_start(e, i))
            handle.bind("<B1-Motion>", self._on_drag_motion)
            handle.bind("<ButtonRelease-1>", self._on_drag_release)

            chk_var = tk.BooleanVar(value=True)
            chk = ttk.Checkbutton(top_row, text="Aktiv", variable=chk_var, command=self._validate_headers)
            chk.pack(side=tk.RIGHT)

            var = tk.StringVar(value=col_name)
            ent = ttk.Entry(card, textvariable=var, width=18)
            ent.pack(fill=tk.X, pady=(3, 2))
            ent.bind("<FocusIn>", lambda _e, i=idx: setattr(self, "focused_col_idx", i))
            ent.bind("<KeyRelease>", lambda _e: self._validate_headers())

            lbl_st = tk.Label(card, text="pruefe…", bg=PALETTE["bg_subtle"], font=("Segoe UI", 8, "bold"))
            lbl_st.pack(anchor=tk.W)

            self.header_vars.append(var)
            self.header_entries.append(ent)
            self.header_enabled_vars.append(chk_var)
            self.header_status_labels.append(lbl_st)

        self._rebuild_tree()
        self._validate_headers()

    def _on_drag_start(self, event: tk.Event, idx: int) -> None:
        self._drag_col_idx = idx
        self._drag_start_x = event.x_root
        if 0 <= idx < len(self.card_frames):
            self.card_frames[idx].configure(highlightbackground=PALETTE["accent"], highlightthickness=2)

    def _on_drag_motion(self, event: tk.Event) -> None:
        if self._drag_col_idx is None:
            return
        dst_idx = self._find_drop_index(event.x_root)
        for i, card in enumerate(self.card_frames):
            if i == self._drag_col_idx:
                card.configure(highlightbackground=PALETTE["accent"], highlightthickness=2)
            elif i == dst_idx:
                card.configure(highlightbackground="#15803d", highlightthickness=2)
            else:
                card.configure(highlightbackground=PALETTE["border"], highlightthickness=1)

    def _find_drop_index(self, x_root: int) -> int:
        if not self.card_frames:
            return 0
        for i, card in enumerate(self.card_frames):
            cx = card.winfo_rootx() + (card.winfo_width() // 2)
            if x_root < cx:
                return i
        return len(self.card_frames) - 1

    def _on_drag_release(self, event: tk.Event) -> None:
        if self._drag_col_idx is None:
            return
        src_idx = self._drag_col_idx
        self._drag_col_idx = None
        dst_idx = self._find_drop_index(event.x_root)
        if dst_idx == src_idx or not (0 <= src_idx < len(self.columns)) or not (0 <= dst_idx < len(self.columns)):
            self._validate_headers()
            return

        order = list(range(len(self.columns)))
        moved = order.pop(src_idx)
        order.insert(dst_idx, moved)

        self.columns = [self.header_vars[i].get().strip() or self.columns[i] for i in order]
        enabled_after = [self.header_enabled_vars[i].get() for i in order]
        self.rows = [[row[i] if i < len(row) else "" for i in order] for row in self.rows]
        self._rebuild_column_studio_and_tree()
        for i, flag in enumerate(enabled_after):
            if i < len(self.header_enabled_vars):
                self.header_enabled_vars[i].set(flag)
        self._validate_headers()

    def _validate_headers(self) -> list[str]:
        invalid: list[str] = []
        active_cnt = 0
        for idx, var in enumerate(self.header_vars):
            name = var.get().strip()
            enabled = self.header_enabled_vars[idx].get() if idx < len(self.header_enabled_vars) else True
            lbl = self.header_status_labels[idx] if idx < len(self.header_status_labels) else None
            card = self.card_frames[idx] if idx < len(self.card_frames) else None

            if not enabled:
                if lbl:
                    lbl.configure(text="- Ignoriert", fg=PALETTE["text_muted"])
                if card:
                    card.configure(highlightbackground=PALETTE["border"], highlightthickness=1)
                continue

            active_cnt += 1
            if name in self.schema_names:
                if lbl:
                    lbl.configure(text="OK", fg="#15803d")
                if card:
                    card.configure(highlightbackground="#86efac", highlightthickness=1)
            else:
                invalid.append(name or f"(Spalte {idx + 1})")
                if lbl:
                    lbl.configure(text="Unbekannt", fg="#b91c1c")
                if card:
                    card.configure(highlightbackground="#fca5a5", highlightthickness=1)

        if hasattr(self, "tree") and self.columns:
            existing_cols = set(self.tree["columns"] or ())
            col_ids = [f"col_{i}" for i in range(len(self.columns))]
            for idx, cid in enumerate(col_ids):
                if cid not in existing_cols:
                    continue
                hdr_name = self.header_vars[idx].get().strip() if idx < len(self.header_vars) else self.columns[idx]
                flag = self.header_enabled_vars[idx].get() if idx < len(self.header_enabled_vars) else True
                prefix = "" if flag else "[AUS] "
                self.tree.heading(cid, text=f"{prefix}{hdr_name}")

        self.v_status.set(f"Spalten aktiv: {active_cnt} / {len(self.columns)} · Zeilen: {len(self.rows)}")
        return invalid

    def _force_preview_paint(self) -> None:
        if not self.winfo_exists():
            return
        if self.columns and self.rows:
            if not self.tree.get_children():
                self._rebuild_tree()
            else:
                first_item = self.tree.get_children()[0]
                self.tree.see(first_item)
        try:
            self.update_idletasks()
            self.col_canvas.configure(scrollregion=self.col_canvas.bbox("all"))
        except tk.TclError:
            pass

    @staticmethod
    def _format_preview_cell(col_name: str, raw_val: str) -> str:
        s = (raw_val or "").strip()
        if not s:
            return ""
        if col_name.lower() in DECIMAL_PREVIEW_COLS:
            try:
                num = float(s.replace(",", "."))
                return f"{num:.2f}"
            except ValueError:
                return s
        return s

    def _rebuild_tree(self) -> None:
        try:
            self.tree.delete(*self.tree.get_children())
            col_ids = [f"col_{i}" for i in range(len(self.columns))]
            self.tree.configure(columns=col_ids, displaycolumns=col_ids, height=18)
            col_names_lower: list[str] = []
            for idx, cid in enumerate(col_ids):
                hdr_name = self.header_vars[idx].get().strip() if idx < len(self.header_vars) else self.columns[idx]
                col_names_lower.append(hdr_name.lower())
                flag = self.header_enabled_vars[idx].get() if idx < len(self.header_enabled_vars) else True
                prefix = "" if flag else "[AUS] "
                anchor = tk.E if hdr_name.lower() in NUMERIC_COLS else tk.W
                self.tree.heading(cid, text=f"{prefix}{hdr_name}", anchor=anchor)
                self.tree.column(cid, width=COL_WIDTH, minwidth=90, anchor=anchor, stretch=False)

            first_iid: Optional[str] = None
            for r_idx, row in enumerate(self.rows[:500]):
                vals = tuple(
                    self._format_preview_cell(col_names_lower[i], row[i] if i < len(row) else "")
                    for i in range(len(self.columns))
                )
                iid = self.tree.insert("", tk.END, iid=f"row_{r_idx}", values=vals)
                if first_iid is None:
                    first_iid = iid

            if first_iid is not None:
                self.tree.see(first_iid)

            inserted = len(self.tree.get_children())
            if hasattr(self, "tbl_frame"):
                self.tbl_frame.configure(text=f"Datenvorschau ({len(self.rows)} Zeilen, {inserted} Tree-Items)")
            write_log("INFO", f"CsvStudio _rebuild_tree {self.table_name}: rows={len(self.rows)} inserted={inserted}")
        except Exception as exc:
            write_log("ERROR", f"CsvStudio _rebuild_tree Fehler: {exc}")
            messagebox.showerror("Vorschau-Fehler", f"Datenvorschau konnte nicht aufgebaut werden:\n{exc}", parent=self)

    def _ensure_blank_export_flags(self) -> None:
        if len(self.blank_export_headers) < len(self.columns):
            self.blank_export_headers.extend([False] * (len(self.columns) - len(self.blank_export_headers)))
        elif len(self.blank_export_headers) > len(self.columns):
            self.blank_export_headers = self.blank_export_headers[: len(self.columns)]

    def _open_add_blank_column_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Leerspalte hinzufügen")
        dlg.transient(self)
        dlg.grab_set()
        dlg.resizable(False, False)
        dlg.configure(bg=PALETTE["bg_app"])

        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        default_name = f"leer_{len(self.columns) + 1}"
        v_name = tk.StringVar(value=default_name)
        v_default_val = tk.StringVar(value="")
        v_pos = tk.StringVar(value="hinten")
        v_blank_hdr = tk.BooleanVar(value=False)
        v_enabled = tk.BooleanVar(value=(self.mode == "export"))

        ttk.Label(frm, text="Spaltenname (intern/Schema):").grid(row=0, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(frm, textvariable=v_name, width=28).grid(row=0, column=1, sticky="ew", pady=3)

        ttk.Label(frm, text="Standardwert (leer/Text):").grid(row=1, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(frm, textvariable=v_default_val, width=28).grid(row=1, column=1, sticky="ew", pady=3)

        ttk.Label(frm, text="Position:").grid(row=2, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Combobox(frm, textvariable=v_pos, values=["vorn", "hinten"], state="readonly", width=12).grid(
            row=2, column=1, sticky="w", pady=3
        )

        ttk.Checkbutton(
            frm,
            text="Name im Export-Header leer lassen (echte Leerspalte)",
            variable=v_blank_hdr,
        ).grid(row=3, column=0, columnspan=2, sticky="w", pady=(6, 2))

        ttk.Checkbutton(
            frm,
            text="Spalte direkt aktivieren (☑)",
            variable=v_enabled,
        ).grid(row=4, column=0, columnspan=2, sticky="w", pady=(2, 8))

        def apply_blank_col() -> None:
            raw_name = v_name.get().strip() or f"leer_{len(self.columns) + 1}"
            existing = {c.lower() for c in self.columns}
            name = raw_name
            n = 2
            while name.lower() in existing:
                name = f"{raw_name}_{n}"
                n += 1

            fill_val = v_default_val.get()
            at_front = v_pos.get() == "vorn"
            self._ensure_blank_export_flags()
            prev_names = [
                (self.header_vars[i].get().strip() or self.columns[i]) for i in range(len(self.columns))
            ]
            prev_enabled = [
                bool(self.header_enabled_vars[i].get()) for i in range(len(self.columns))
            ]
            prev_blank = list(self.blank_export_headers)

            if at_front:
                self.columns = [name] + prev_names
                self.rows = [[fill_val] + list(r) for r in self.rows]
                next_enabled = [bool(v_enabled.get())] + prev_enabled
                self.blank_export_headers = [bool(v_blank_hdr.get())] + prev_blank
            else:
                self.columns = prev_names + [name]
                self.rows = [list(r) + [fill_val] for r in self.rows]
                next_enabled = prev_enabled + [bool(v_enabled.get())]
                self.blank_export_headers = prev_blank + [bool(v_blank_hdr.get())]

            self._rebuild_column_studio_and_tree()
            for i, flag in enumerate(next_enabled):
                if i < len(self.header_enabled_vars):
                    self.header_enabled_vars[i].set(flag)
            self._validate_headers()
            self.v_status.set(f"Leerspalte „{name}“ hinzugefügt.")
            dlg.destroy()

        btns = ttk.Frame(frm)
        btns.grid(row=5, column=0, columnspan=2, sticky="e")
        ttk.Button(btns, text="Abbrechen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="Einfügen", style="Primary.TButton", command=apply_blank_col).pack(side=tk.RIGHT)
        dlg.bind("<Return>", lambda _e: apply_blank_col())
        dlg.wait_window()

    def _selected_column_indices(self) -> list[int]:
        return [i for i, var in enumerate(self.header_enabled_vars) if bool(var.get())]

    def _execute_export(self) -> None:
        idxs = self._selected_column_indices()
        if not idxs:
            messagebox.showwarning("Keine Spalten", "Bitte mindestens eine Spalte ankreuzen.", parent=self)
            return
        self._ensure_blank_export_flags()
        target_cols = [
            "" if self.blank_export_headers[i] else (self.header_vars[i].get().strip() or self.columns[i])
            for i in idxs
        ]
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
                if self.v_export_header.get():
                    writer.writerow(target_cols)
                for row in self.rows:
                    writer.writerow([row[i] if i < len(row) else "" for i in idxs])
        except Exception as exc:
            messagebox.showerror("Exportfehler", f"Export fehlgeschlagen:\n{exc}", parent=self)
            return
        if callable(self.on_completed):
            self.on_completed("export", len(self.rows))
        messagebox.showinfo("Export fertig", f"{len(self.rows)} Zeilen nach {Path(out_path).name} exportiert.", parent=self)
        self._on_close()

    def _execute_import(self) -> None:
        if self._is_read_only():
            messagebox.showwarning(
                "Nur lesend",
                "data.db ist gesperrt. Bitte zuerst „DaBa entsperren…“ (Tages-PIN TTMMJJ) ausfuehren.",
                parent=self,
            )
            return

        idxs = self._selected_column_indices()
        if not idxs:
            messagebox.showwarning("Keine Spalten", "Bitte mindestens eine Spalte fuer den Import ankreuzen.", parent=self)
            return

        target_cols = [self.header_vars[i].get().strip() for i in idxs]
        invalid = [c for c in target_cols if c not in self.schema_names]
        self._validate_headers()
        if invalid:
            bad = ", ".join(invalid)
            messagebox.showerror(
                "Schema-Fehler",
                f"Spaltenname {bad} findet keine Uebereinstimmung mit vorhandenem Datenbankschema.",
                parent=self,
            )
            return

        if not self.rows:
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
                    vals = [row[i] if i < len(row) else "" for i in idxs]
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
                            if updates
                            else f"INSERT OR IGNORE INTO {self.table_name} ({col_list}) VALUES ({placeholders})"
                        )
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
        messagebox.showinfo("Import fertig", f"{imported} Datensaetze in {self.table_name} importiert.", parent=self)
        self._on_close()
