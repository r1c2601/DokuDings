from __future__ import annotations

import csv
import sqlite3
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable, Optional

from db_core import connect_sqlite
from price_calc_engine import CustomerPriceItem, ensure_price_schema


def _split_person_name(full_name: str) -> tuple[str, str]:
    """Zerlegt 'Nachname, Vorname' oder 'Vorname Nachname' in (nachname, vorname)."""
    raw = (full_name or "").strip()
    if not raw:
        return "", ""
    if "," in raw:
        parts = [p.strip() for p in raw.split(",", 1)]
        return parts[0], parts[1] if len(parts) > 1 else ""
    parts = raw.split()
    if len(parts) == 1:
        return parts[0], ""
    return parts[-1], " ".join(parts[:-1])


class _TreeviewHeaderFilter:
    """Excel-ähnliche Kopfmenü-Filter + Sortierung für ttk.Treeview."""

    def __init__(
        self,
        tree: ttk.Treeview,
        columns: list[str],
        headers: dict[str, str],
        text_columns: set[str],
        on_change: Callable[[], None],
    ) -> None:
        self.tree = tree
        self.columns = columns
        self.headers = headers
        self.text_columns = text_columns
        self.on_change = on_change

        self.value_filters: dict[str, set[str]] = {}
        self.text_filters: dict[str, str] = {}
        self.sort_col: Optional[str] = None
        self.sort_desc: bool = False
        self._reset_buttons: list[ttk.Button] = []

        for col in columns:
            self.tree.heading(
                col,
                text=f"{headers[col]} ▾",
                command=lambda c=col: self.open_menu(c),
            )

    def register_reset_button(self, btn: ttk.Button) -> None:
        self._reset_buttons.append(btn)
        self._sync_reset_buttons()

    def active_filter_count(self) -> int:
        return len(set(self.value_filters.keys()) | set(self.text_filters.keys()))

    def clear_all(self) -> None:
        self.value_filters.clear()
        self.text_filters.clear()
        self.sort_col = None
        self.sort_desc = False
        self._update_headers()
        self._sync_reset_buttons()
        self.on_change()

    def _sync_reset_buttons(self) -> None:
        cnt = self.active_filter_count()
        state = tk.NORMAL if cnt > 0 else tk.DISABLED
        label = f"Filter zurücksetzen ({cnt})" if cnt > 0 else "Filter zurücksetzen"
        for btn in self._reset_buttons:
            btn.configure(text=label, state=state)

    def _update_headers(self) -> None:
        for col in self.columns:
            base = self.headers[col]
            is_filtered = (col in self.value_filters) or (col in self.text_filters)
            arrow = ""
            if self.sort_col == col:
                arrow = " ↓" if self.sort_desc else " ↑"
            marker = " ▾*" if is_filtered else " ▾"
            self.tree.heading(col, text=f"{base}{arrow}{marker}")

    def matches(self, row_values: dict[str, str]) -> bool:
        for col, allowed in self.value_filters.items():
            if row_values.get(col, "") not in allowed:
                return False
        for col, needle in self.text_filters.items():
            if needle not in row_values.get(col, "").lower():
                return False
        return True

    def open_menu(self, col: str) -> None:
        menu = tk.Menu(self.tree, tearoff=False)
        menu.add_command(label="Aufsteigend sortieren", command=lambda: self._set_sort(col, False))
        menu.add_command(label="Absteigend sortieren", command=lambda: self._set_sort(col, True))
        menu.add_separator()

        if col in self.text_columns:
            menu.add_command(label="Enthält…", command=lambda: self._ask_text_filter(col))
        else:
            vals = sorted({str(self.tree.set(iid, col)) for iid in self.tree.get_children()})
            active = self.value_filters.get(col)
            menu.add_command(label="(Alle anzeigen)", command=lambda: self._clear_col_filter(col))
            menu.add_separator()
            for v in vals:
                checked = "✓ " if (active is None or v in active) else "   "
                menu.add_command(
                    label=f"{checked}{v or '(leer)'}",
                    command=lambda val=v, all_vals=vals: self._toggle_value_filter(col, val, all_vals),
                )

        if col in self.value_filters or col in self.text_filters:
            menu.add_separator()
            menu.add_command(
                label=f"Filter für „{self.headers[col]}“ löschen",
                command=lambda: self._clear_col_filter(col),
            )

        if self.active_filter_count() > 0:
            menu.add_separator()
            menu.add_command(label="Alle Filter löschen", command=self.clear_all)

        menu.tk_popup(self.tree.winfo_pointerx(), self.tree.winfo_pointery())

    def _set_sort(self, col: str, desc: bool) -> None:
        self.sort_col = col
        self.sort_desc = desc
        self._update_headers()
        self.on_change()

    def _clear_col_filter(self, col: str) -> None:
        self.value_filters.pop(col, None)
        self.text_filters.pop(col, None)
        self._update_headers()
        self._sync_reset_buttons()
        self.on_change()

    def _toggle_value_filter(self, col: str, val: str, all_vals: list[str]) -> None:
        current = set(self.value_filters.get(col, all_vals))
        if val in current:
            current.discard(val)
        else:
            current.add(val)
        if not current or current == set(all_vals):
            self.value_filters.pop(col, None)
        else:
            self.value_filters[col] = current
        self._update_headers()
        self._sync_reset_buttons()
        self.on_change()

    def _ask_text_filter(self, col: str) -> None:
        top = tk.Toplevel(self.tree)
        top.title(f"Filter: {self.headers[col]}")
        top.transient(self.tree.winfo_toplevel())
        top.grab_set()
        top.resizable(False, False)

        frm = ttk.Frame(top, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frm, text=f"„{self.headers[col]}“ enthält:").pack(anchor=tk.W, pady=(0, 4))

        var = tk.StringVar(value=self.text_filters.get(col, ""))
        ent = ttk.Entry(frm, textvariable=var, width=30)
        ent.pack(fill=tk.X, pady=(0, 10))
        ent.focus_set()

        def apply() -> None:
            needle = var.get().strip().lower()
            if needle:
                self.text_filters[col] = needle
            else:
                self.text_filters.pop(col, None)
            top.destroy()
            self._update_headers()
            self._sync_reset_buttons()
            self.on_change()

        btns = ttk.Frame(frm)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="Löschen", command=lambda: (var.set(""), apply())).pack(side=tk.LEFT)
        ttk.Button(btns, text="OK", command=apply).pack(side=tk.RIGHT)
        ent.bind("<Return>", lambda _e: apply())


class _ContactEditorDialog(tk.Toplevel):
    """Kontakt-Editor: ausschließlich bearbeitbare Kontaktdaten, keine Preis-/Tariffelder."""

    def __init__(
        self,
        parent: tk.Misc,
        db_path: Path,
        kunde_id: Optional[int] = None,
        on_saved: Optional[Callable[[int], None]] = None,
    ) -> None:
        super().__init__(parent)
        self.db_path = Path(db_path)
        self.kunde_id = kunde_id
        self.on_saved = on_saved
        self._columns: set[str] = set()

        self.title("Kontakt bearbeiten" if kunde_id is not None else "Neuer Kontakt")
        self.transient(parent)
        self.resizable(False, False)

        self.v_extern_key = tk.StringVar()
        self.v_firma = tk.StringVar()
        self.v_nachname = tk.StringVar()
        self.v_vorname = tk.StringVar()
        self.v_strasse = tk.StringVar()
        self.v_plz = tk.StringVar()
        self.v_ort = tk.StringVar()
        self.v_telefon = tk.StringVar()
        self.v_fax = tk.StringVar()
        self.v_email = tk.StringVar()
        self.v_aktiv = tk.BooleanVar(value=True)

        self._load_existing()
        self._build_ui()
        self.grab_set()

    def _connect(self, read_only: bool = False) -> sqlite3.Connection:
        return connect_sqlite(self.db_path, read_only=read_only)

    def _load_existing(self) -> None:
        conn = self._connect(read_only=True)
        try:
            cols_info = conn.execute("PRAGMA table_info(kunden)").fetchall()
            self._columns = {str(r["name"]) for r in cols_info}
            if self.kunde_id is None:
                return
            row = conn.execute("SELECT * FROM kunden WHERE id=?", (self.kunde_id,)).fetchone()
            if not row:
                return
            keys = set(row.keys())
            self.v_extern_key.set(str(row["extern_key"] or "") if "extern_key" in keys else "")
            self.v_firma.set(str(row["firma"] or "") if "firma" in keys else "")

            nachname = str(row["nachname"] or "") if "nachname" in keys else ""
            vorname = str(row["vorname"] or "") if "vorname" in keys else ""
            if not nachname and not vorname and "person" in keys:
                nachname, vorname = _split_person_name(str(row["person"] or ""))
            self.v_nachname.set(nachname)
            self.v_vorname.set(vorname)

            self.v_strasse.set(str(row["strasse"] or "") if "strasse" in keys else "")
            self.v_plz.set(str(row["plz"] or "") if "plz" in keys else "")
            self.v_ort.set(str(row["ort"] or "") if "ort" in keys else "")
            self.v_telefon.set(str(row["telefon"] or "") if "telefon" in keys else "")
            self.v_fax.set(str(row["fax"] or "") if "fax" in keys else "")
            self.v_email.set(str(row["email"] or "") if "email" in keys else "")
            if "sendung_aktiv" in keys:
                self.v_aktiv.set(bool(int(row["sendung_aktiv"] or 0)))
        finally:
            conn.close()

    def _build_ui(self) -> None:
        frm = ttk.Frame(self, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)

        fields = [
            ("Kundennummer:", self.v_extern_key),
            ("Firma:", self.v_firma),
            ("Nachname:", self.v_nachname),
            ("Vorname:", self.v_vorname),
            ("Straße:", self.v_strasse),
            ("PLZ:", self.v_plz),
            ("Ort:", self.v_ort),
            ("Telefon:", self.v_telefon),
            ("Fax:", self.v_fax),
            ("E-Mail:", self.v_email),
        ]
        for idx, (label, var) in enumerate(fields):
            ttk.Label(frm, text=label).grid(row=idx, column=0, sticky=tk.W, pady=3, padx=(0, 8))
            ttk.Entry(frm, textvariable=var, width=38).grid(row=idx, column=1, sticky=tk.EW, pady=3)

        chk_row = len(fields)
        ttk.Checkbutton(frm, text="Aktiv für Versand / Serienbrief", variable=self.v_aktiv).grid(
            row=chk_row, column=1, sticky=tk.W, pady=(8, 4)
        )

        btns = ttk.Frame(frm)
        btns.grid(row=chk_row + 1, column=0, columnspan=2, sticky=tk.E, pady=(12, 0))
        ttk.Button(btns, text="Abbrechen", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="Speichern", command=self._save).pack(side=tk.RIGHT)

    def _save(self) -> None:
        firma = self.v_firma.get().strip()
        nachname = self.v_nachname.get().strip()
        vorname = self.v_vorname.get().strip()
        extern_key = self.v_extern_key.get().strip()
        person_combined = f"{nachname}, {vorname}".strip(", ")

        if not firma and not person_combined:
            messagebox.showwarning("Fehlende Angabe", "Bitte mindestens Firma oder Name angeben.", parent=self)
            return

        payload: dict[str, object] = {}
        mapping = {
            "extern_key": extern_key,
            "firma": firma,
            "nachname": nachname,
            "vorname": vorname,
            "person": person_combined,
            "strasse": self.v_strasse.get().strip(),
            "plz": self.v_plz.get().strip(),
            "ort": self.v_ort.get().strip(),
            "telefon": self.v_telefon.get().strip(),
            "fax": self.v_fax.get().strip(),
            "email": self.v_email.get().strip(),
            "sendung_aktiv": 1 if self.v_aktiv.get() else 0,
        }
        for col, val in mapping.items():
            if col in self._columns:
                payload[col] = val

        conn = self._connect(read_only=False)
        try:
            with conn:
                if self.kunde_id is None:
                    if not payload:
                        payload = {"firma": firma}
                    cols_sql = ", ".join(payload.keys())
                    placeholders = ", ".join("?" for _ in payload)
                    cur = conn.execute(
                        f"INSERT INTO kunden ({cols_sql}) VALUES ({placeholders})",
                        list(payload.values()),
                    )
                    saved_id = int(cur.lastrowid)
                else:
                    if payload:
                        assignments = ", ".join(f"{col}=?" for col in payload.keys())
                        conn.execute(
                            f"UPDATE kunden SET {assignments} WHERE id=?",
                            [*payload.values(), self.kunde_id],
                        )
                    saved_id = int(self.kunde_id)
        except Exception as exc:
            messagebox.showerror("Speicherfehler", f"Kontakt konnte nicht gespeichert werden:\n{exc}", parent=self)
            return
        finally:
            conn.close()

        if self.on_saved:
            self.on_saved(saved_id)
        self.destroy()


class StammdatenView(ttk.Frame):
    """Schlanke Kontaktverwaltung (Stammdaten) mit Excel-Kopfmenü-Filtern und Kontakt-Editor."""

    COLUMNS = ["kundennummer", "firma", "nachname", "vorname"]
    HEADERS = {
        "kundennummer": "Kundennummer",
        "firma": "Firma",
        "nachname": "Nachname",
        "vorname": "Vorname",
    }
    WIDTHS = {
        "kundennummer": 130,
        "firma": 320,
        "nachname": 170,
        "vorname": 130,
    }
    MINWIDTHS = {
        "kundennummer": 70,
        "firma": 120,
        "nachname": 70,
        "vorname": 60,
    }

    def __init__(
        self,
        parent: tk.Misc,
        db_path: Optional[Path] = None,
        get_db_path: Optional[Callable[[], Path]] = None,
        on_data_changed: Optional[Callable[[], None]] = None,
        on_positions_for_doc: Optional[Callable[[int, list[CustomerPriceItem]], None]] = None,
        **kwargs,
    ) -> None:
        super().__init__(parent, padding=6)
        self._static_db_path = Path(db_path) if db_path is not None else None
        self._get_db_path = get_db_path
        self.on_data_changed = on_data_changed or kwargs.get("on_changed")
        self.on_positions_for_doc = on_positions_for_doc
        self.read_only = False

        self.all_rows: list[dict[str, str]] = []
        self.filtered_rows: list[dict[str, str]] = []
        self._write_widgets: list[tk.Widget] = []
        self._user_col_widths: dict[str, int] = {}

        self._ensure_schema_safe()
        self._build_ui()
        self.reload()

    @property
    def db_path(self) -> Path:
        if callable(self._get_db_path):
            return Path(self._get_db_path())
        if self._static_db_path is not None:
            return self._static_db_path
        raise ValueError("Kein Datenbankpfad (db_path oder get_db_path) übergeben.")

    def set_db_path(self, db_path: Path) -> None:
        self._static_db_path = Path(db_path)
        self._get_db_path = None
        self.reload()

    def _connect(self, read_only: bool = False) -> sqlite3.Connection:
        return connect_sqlite(self.db_path, read_only=read_only)

    def _ensure_schema_safe(self) -> None:
        try:
            conn = self._connect(read_only=False)
            try:
                with conn:
                    ensure_price_schema(conn)
            finally:
                conn.close()
        except Exception:
            pass

    def set_read_only(self, read_only: bool) -> None:
        self.read_only = bool(read_only)
        state = tk.DISABLED if self.read_only else tk.NORMAL
        for w in self._write_widgets:
            try:
                w.configure(state=state)
            except tk.TclError:
                pass

    def _register_write(self, widget: tk.Widget) -> tk.Widget:
        self._write_widgets.append(widget)
        return widget

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        toolbar = ttk.Frame(self)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        btn_neu = ttk.Button(toolbar, text="Neu", command=self._new_contact)
        btn_neu.pack(side=tk.LEFT, padx=(0, 4))
        self._register_write(btn_neu)

        btn_edit = ttk.Button(toolbar, text="Bearbeiten", command=self._edit_selected)
        btn_edit.pack(side=tk.LEFT, padx=(0, 4))
        self._register_write(btn_edit)

        btn_del = ttk.Button(toolbar, text="Löschen", command=self._delete_selected)
        btn_del.pack(side=tk.LEFT, padx=(0, 8))
        self._register_write(btn_del)

        data_btn = ttk.Menubutton(toolbar, text="Daten ▾")
        data_menu = tk.Menu(data_btn, tearoff=False)
        data_menu.add_command(label="Neu laden", command=self.reload)
        data_menu.add_separator()
        data_menu.add_command(label="CSV exportieren…", command=self._export_csv)
        data_btn["menu"] = data_menu
        data_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_reset_filters = ttk.Button(toolbar, text="Filter zurücksetzen")
        self.btn_reset_filters.pack(side=tk.RIGHT)

        table_wrap = ttk.Frame(self)
        table_wrap.grid(row=1, column=0, sticky="nsew")
        table_wrap.columnconfigure(0, weight=1)
        table_wrap.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(
            table_wrap,
            columns=self.COLUMNS,
            show="headings",
            selectmode="browse",
        )
        for col in self.COLUMNS:
            self.tree.heading(col, text=self.HEADERS[col])
            self.tree.column(
                col,
                width=self.WIDTHS[col],
                minwidth=self.MINWIDTHS[col],
                anchor=tk.W,
                stretch=(col == "firma"),
            )

        self.header_filter = _TreeviewHeaderFilter(
            tree=self.tree,
            columns=self.COLUMNS,
            headers=self.HEADERS,
            text_columns={"kundennummer", "firma", "nachname", "vorname"},
            on_change=self._apply_filters,
        )
        self.header_filter.register_reset_button(self.btn_reset_filters)
        self.btn_reset_filters.configure(command=self.header_filter.clear_all)

        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<Double-1>", lambda _e: self._edit_selected())
        self.tree.bind("<ButtonRelease-1>", self._capture_col_widths)

        ysb = ttk.Scrollbar(table_wrap, orient=tk.VERTICAL, command=self.tree.yview)
        xsb = ttk.Scrollbar(table_wrap, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")

        self.status_var = tk.StringVar(value="Bereit.")
        ttk.Label(self, textvariable=self.status_var, foreground="#444444").grid(
            row=2, column=0, sticky="w", pady=(4, 0)
        )

    def _capture_col_widths(self, _event: tk.Event) -> None:
        for col in self.COLUMNS:
            try:
                self._user_col_widths[col] = int(self.tree.column(col, "width"))
            except (tk.TclError, ValueError):
                pass

    def reload(self, select_id: Optional[int] = None) -> None:
        conn = self._connect(read_only=True)
        try:
            rows = conn.execute("SELECT * FROM kunden ORDER BY firma COLLATE NOCASE, id").fetchall()
        finally:
            conn.close()

        loaded: list[dict[str, str]] = []
        for r in rows:
            keys = set(r.keys())
            kid = int(r["id"])
            extern_key = str(r["extern_key"] or "").strip() if "extern_key" in keys else ""
            kundennummer = extern_key or str(kid)
            firma = str(r["firma"] or "").strip() if "firma" in keys else ""

            nachname = str(r["nachname"] or "").strip() if "nachname" in keys else ""
            vorname = str(r["vorname"] or "").strip() if "vorname" in keys else ""
            if not nachname and not vorname and "person" in keys:
                nachname, vorname = _split_person_name(str(r["person"] or ""))

            loaded.append(
                {
                    "id": str(kid),
                    "kundennummer": kundennummer,
                    "firma": firma,
                    "nachname": nachname,
                    "vorname": vorname,
                }
            )

        self.all_rows = loaded
        self._apply_filters(select_id=select_id)

    def _apply_filters(self, select_id: Optional[int] = None) -> None:
        out = [r for r in self.all_rows if self.header_filter.matches(r)]

        sort_col = self.header_filter.sort_col
        if sort_col:
            def sort_key(rec: dict[str, str]):
                val = rec.get(sort_col, "")
                if sort_col == "kundennummer" and val.isdigit():
                    return (0, int(val), val.lower())
                return (1, 0, val.lower())

            out.sort(key=sort_key, reverse=self.header_filter.sort_desc)

        self.filtered_rows = out
        self._render_tree(select_id=select_id)
        self.status_var.set(f"Angezeigt: {len(self.filtered_rows)} / {len(self.all_rows)} Kontakte")

    def _render_tree(self, select_id: Optional[int] = None) -> None:
        prev_sel = self.tree.selection()
        target_iid = str(select_id) if select_id is not None else (prev_sel[0] if prev_sel else None)

        self.tree.delete(*self.tree.get_children())
        for rec in self.filtered_rows:
            self.tree.insert(
                "",
                tk.END,
                iid=rec["id"],
                values=(
                    rec["kundennummer"],
                    rec["firma"],
                    rec["nachname"],
                    rec["vorname"],
                ),
            )

        for col, width in self._user_col_widths.items():
            try:
                self.tree.column(col, width=width)
            except tk.TclError:
                pass

        if target_iid and self.tree.exists(target_iid):
            self.tree.selection_set(target_iid)
            self.tree.see(target_iid)
        elif self.filtered_rows:
            self.tree.selection_set(self.filtered_rows[0]["id"])

    def _selected_id(self) -> Optional[int]:
        sel = self.tree.selection()
        if not sel:
            return None
        try:
            return int(sel[0])
        except ValueError:
            return None

    def _new_contact(self) -> None:
        if self.read_only:
            return
        _ContactEditorDialog(
            parent=self.winfo_toplevel(),
            db_path=self.db_path,
            kunde_id=None,
            on_saved=self._after_save,
        )

    def _edit_selected(self) -> None:
        if self.read_only:
            return
        kid = self._selected_id()
        if kid is None:
            messagebox.showinfo("Hinweis", "Bitte zuerst einen Kontakt auswählen.", parent=self.winfo_toplevel())
            return
        _ContactEditorDialog(
            parent=self.winfo_toplevel(),
            db_path=self.db_path,
            kunde_id=kid,
            on_saved=self._after_save,
        )

    def _after_save(self, saved_id: int) -> None:
        self.reload(select_id=saved_id)
        if self.on_data_changed:
            self.on_data_changed()

    def _delete_selected(self) -> None:
        if self.read_only:
            return
        kid = self._selected_id()
        if kid is None:
            messagebox.showinfo("Hinweis", "Bitte zuerst einen Kontakt auswählen.", parent=self.winfo_toplevel())
            return

        rec = next((r for r in self.all_rows if r["id"] == str(kid)), None)
        label = rec["firma"] if rec and rec["firma"] else f"ID {kid}"
        if not messagebox.askyesno(
            "Kontakt löschen",
            f"Soll der Kontakt „{label}“ wirklich gelöscht werden?",
            parent=self.winfo_toplevel(),
        ):
            return

        conn = self._connect(read_only=False)
        try:
            with conn:
                conn.execute("DELETE FROM kunden WHERE id=?", (kid,))
        except Exception as exc:
            messagebox.showerror("Löschfehler", f"Kontakt konnte nicht gelöscht werden:\n{exc}", parent=self.winfo_toplevel())
            return
        finally:
            conn.close()

        self.reload()
        if self.on_data_changed:
            self.on_data_changed()

    def _export_csv(self) -> None:
        path = filedialog.asksaveasfilename(
            parent=self.winfo_toplevel(),
            title="Kontakte exportieren",
            defaultextension=".csv",
            filetypes=[("CSV-Dateien", "*.csv"), ("Alle Dateien", "*.*")],
        )
        if not path:
            return

        try:
            with Path(path).open("w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerow(["id", "kundennummer", "firma", "nachname", "vorname"])
                for r in self.filtered_rows:
                    writer.writerow([r["id"], r["kundennummer"], r["firma"], r["nachname"], r["vorname"]])
            messagebox.showinfo("Export fertig", f"{len(self.filtered_rows)} Kontakte exportiert.", parent=self.winfo_toplevel())
        except Exception as exc:
            messagebox.showerror("Exportfehler", f"CSV-Export fehlgeschlagen:\n{exc}", parent=self.winfo_toplevel())
