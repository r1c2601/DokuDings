from __future__ import annotations

import csv
import sqlite3
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Callable, Optional

from brief_engine import read_records, write_log
from db_core import connect_sqlite, init_data_db
from price_recalc_dialog import PriceRecalcDialog

KUNDEN_EXTRA_COLUMNS: dict[str, str] = {
    "extern_key": "TEXT",
    "firma": "TEXT",
    "person": "TEXT",
    "abteilung": "TEXT",
    "strasse": "TEXT",
    "plz": "TEXT",
    "ort": "TEXT",
    "region": "TEXT",
    "telefon": "TEXT",
    "mail": "TEXT",
    "klasse_code": "INTEGER DEFAULT 1",
    "kategorie": "TEXT",
    "sendung_aktiv": "INTEGER DEFAULT 1",
    "alter_preis": "REAL DEFAULT 0",
    "kostensteigerung_pct": "REAL DEFAULT 0",
    "steigerung_prozent": "REAL DEFAULT 0",
    "neuer_preis": "REAL DEFAULT 0",
    "differenz": "REAL DEFAULT 0",
    "hinweis": "TEXT",
}


def _open_db(db_path: Path, read_only: bool = False) -> sqlite3.Connection:
    conn = connect_sqlite(db_path, read_only=read_only)
    if read_only:
        try:
            conn.execute("PRAGMA query_only = ON")
        except Exception:
            pass
    return conn


def _get_table_columns(conn: sqlite3.Connection, table: str) -> set[str]:
    rows = conn.execute(f"PRAGMA table_info({table})").fetchall()
    cols: set[str] = set()
    for r in rows:
        if isinstance(r, sqlite3.Row):
            cols.add(str(r["name"]))
        else:
            cols.add(str(r[1]))
    return cols


def _ensure_kunden_schema(db_path: Path, read_only: bool) -> set[str]:
    conn = _open_db(db_path, read_only=read_only)
    try:
        existing = _get_table_columns(conn, "kunden")
        if read_only:
            return existing

        missing = [col for col in KUNDEN_EXTRA_COLUMNS if col not in existing]
        if missing:
            with conn:
                for col in missing:
                    col_def = KUNDEN_EXTRA_COLUMNS[col]
                    conn.execute(f"ALTER TABLE kunden ADD COLUMN {col} {col_def}")
                    write_log("INFO", f"DB-Migration: Spalte kunden.{col} ergänzt in {db_path}")
            existing = _get_table_columns(conn, "kunden")
        return existing
    finally:
        conn.close()


def _contact_sort_key(contact: dict) -> tuple[str, str, str]:
    person = str(contact.get("person") or "").strip()
    firma = str(contact.get("firma") or "").strip()
    if person:
        parts = person.split()
        nachname = parts[-1].lower()
        vorname = " ".join(parts[:-1]).lower()
        return (nachname, vorname, firma.lower())
    return (firma.lower(), "", "")


class StammdatenView(ttk.Frame):
    def __init__(
        self,
        parent: tk.Misc,
        get_db_path: Callable[[], Optional[Path]],
        on_status: Callable[[str], None],
        get_read_only: Optional[Callable[[], bool]] = None,
        on_groups_changed: Optional[Callable[[], None]] = None,
    ) -> None:
        super().__init__(parent)
        self.get_db_path = get_db_path
        self.on_status = on_status
        self.get_read_only = get_read_only or (lambda: False)
        self.on_groups_changed = on_groups_changed

        self.all_rows: list[dict] = []
        self.filtered_rows: list[dict] = []
        self.write_widgets: list[tk.Widget] = []
        self._write_menu_items: list[tuple[tk.Menu, int]] = []

        self._build_ui()
        self.reload_data()

    def _register_write_menu_item(self, menu: tk.Menu, label: str, command: Callable[[], None]) -> None:
        menu.add_command(label=label, command=command)
        idx = menu.index(tk.END)
        if idx is not None:
            self._write_menu_items.append((menu, int(idx)))

    def _build_ui(self) -> None:
        top = ttk.Frame(self, padding=(6, 6, 6, 4))
        top.pack(fill=tk.X)

        ttk.Label(top, text="Suche:").pack(side=tk.LEFT, padx=(0, 4))
        self.search_var = tk.StringVar()
        ent = ttk.Entry(top, textvariable=self.search_var, width=24)
        ent.pack(side=tk.LEFT, padx=(0, 6))
        ent.bind("<KeyRelease>", lambda _e: self._apply_filter())

        ttk.Label(top, text="Klasse:").pack(side=tk.LEFT, padx=(4, 4))
        self.klasse_var = tk.StringVar(value="Alle")
        cmb_k = ttk.Combobox(
            top,
            textvariable=self.klasse_var,
            state="readonly",
            width=7,
            values=["Alle", "1", "2", "3", "4", "5"],
        )
        cmb_k.pack(side=tk.LEFT, padx=(0, 8))
        cmb_k.bind("<<ComboboxSelected>>", lambda _e: self._apply_filter())

        kunden_btn = ttk.Menubutton(top, text="Kunden ▾")
        kunden_menu = tk.Menu(kunden_btn, tearoff=False)
        self._register_write_menu_item(kunden_menu, "Neu…", self._add_row)
        self._register_write_menu_item(kunden_menu, "Bearbeiten…", self._edit_row)
        kunden_menu.add_command(label="Neu laden", command=self.reload_data)
        kunden_menu.add_separator()
        self._register_write_menu_item(kunden_menu, "Löschen…", self._delete_row)
        kunden_btn["menu"] = kunden_menu
        kunden_btn.pack(side=tk.LEFT, padx=(0, 4))

        daten_btn = ttk.Menubutton(top, text="Daten ▾")
        daten_menu = tk.Menu(daten_btn, tearoff=False)
        self._register_write_menu_item(daten_menu, "Import CSV/Excel…", self._import_file)
        daten_menu.add_command(label="Export CSV…", command=self._export_csv)
        daten_menu.add_separator()
        self._register_write_menu_item(daten_menu, "Daten leeren…", self._clear_all_customer_data)
        daten_btn["menu"] = daten_menu
        daten_btn.pack(side=tk.LEFT, padx=(0, 4))

        preise_btn = ttk.Menubutton(top, text="Preise ▾")
        preise_menu = tk.Menu(preise_btn, tearoff=False)
        preise_menu.add_command(label="Preis-Klassen", command=self._open_klassen_dialog)
        preise_menu.add_command(label="Gruppen…", command=self._open_groups_dialog)
        self._register_write_menu_item(preise_menu, "Jahreserhöhung…", self._open_hike_dialog)
        preise_menu.add_separator()
        self._register_write_menu_item(preise_menu, "Neuberechnung…", self._open_precalc_dialog)
        preise_btn["menu"] = preise_menu
        preise_btn.pack(side=tk.LEFT)

        cols = (
            "id",
            "extern_key",
            "firma",
            "person",
            "abteilung",
            "plz",
            "ort",
            "klasse_code",
            "alter_preis",
            "neuer_preis",
            "differenz",
            "sendung_aktiv",
            "mail",
        )
        wrap = ttk.Frame(self, padding=(6, 0, 6, 4))
        wrap.pack(fill=tk.BOTH, expand=True)
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="browse")
        self.tree.tag_configure("readonly_row", foreground="#666666", background="#f3f4f6")

        headers = {
            "id": "ID",
            "extern_key": "Key",
            "firma": "Firma",
            "person": "Person",
            "abteilung": "Abteilung",
            "plz": "PLZ",
            "ort": "Ort",
            "klasse_code": "Klasse",
            "alter_preis": "Alter Preis",
            "neuer_preis": "Neuer Preis",
            "differenz": "Diff.",
            "sendung_aktiv": "Aktiv",
            "mail": "E-Mail",
        }
        widths = {
            "id": 55,
            "extern_key": 170,
            "firma": 220,
            "person": 160,
            "abteilung": 140,
            "plz": 70,
            "ort": 150,
            "klasse_code": 65,
            "alter_preis": 95,
            "neuer_preis": 95,
            "differenz": 85,
            "sendung_aktiv": 60,
            "mail": 200,
        }
        for c in cols:
            self.tree.heading(c, text=headers[c])
            anchor = tk.E if c in ("alter_preis", "neuer_preis", "differenz") else tk.W
            self.tree.column(c, width=widths[c], anchor=anchor, stretch=False)

        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<Double-1>", lambda _e: self._edit_row())

        ysb = ttk.Scrollbar(wrap, orient=tk.VERTICAL, command=self.tree.yview)
        xsb = ttk.Scrollbar(wrap, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")

        self.info_var = tk.StringVar(value="0 Datensätze")
        ttk.Label(self, textvariable=self.info_var, padding=(8, 2, 8, 6), foreground="#444444").pack(
            anchor=tk.W
        )

    def _update_readonly_state(self) -> None:
        db_path = self.get_db_path()
        ro = bool(self.get_read_only()) or (db_path is None)
        widget_state = tk.DISABLED if ro else tk.NORMAL
        menu_state = "disabled" if ro else "normal"
        for w in self.write_widgets:
            w.configure(state=widget_state)
        for menu, idx in self._write_menu_items:
            try:
                menu.entryconfig(idx, state=menu_state)
            except tk.TclError:
                pass

    def _ensure_write_allowed(self) -> Optional[Path]:
        db_path = self.get_db_path()
        if db_path is None:
            messagebox.showwarning("Keine Datenbank", "Bitte zuerst eine data.db verbinden.", parent=self)
            return None
        if self.get_read_only():
            messagebox.showwarning(
                "Nur lesend geöffnet",
                "„Nur lesend öffnen (Abteilungs-Share)“ ist aktiv. Schreibende Aktionen sind gesperrt.",
                parent=self,
            )
            return None
        return db_path

    def _open_precalc_dialog(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return
        PriceRecalcDialog(self, db_path=db_path, on_completed=self.reload_data)

    def reload_data(self) -> None:
        self._update_readonly_state()
        db_path = self.get_db_path()
        self.all_rows = []
        if not db_path or not db_path.exists():
            self.filtered_rows = []
            self._render_tree()
            self.info_var.set("Keine data.db verbunden.")
            return

        if not self.get_read_only():
            init_data_db(db_path)

        cols = _ensure_kunden_schema(db_path, read_only=self.get_read_only())
        select_exprs = []
        for col in ("id", *KUNDEN_EXTRA_COLUMNS.keys()):
            if col in cols:
                select_exprs.append(col)
            elif col != "id":
                select_exprs.append(f"'' AS {col}")

        order_by = "firma COLLATE NOCASE, id" if "firma" in cols else "id"
        conn = _open_db(db_path, read_only=self.get_read_only())
        try:
            rows = conn.execute(
                f"SELECT {', '.join(select_exprs)} FROM kunden ORDER BY {order_by}"
            ).fetchall()
            self.all_rows = [dict(r) for r in rows]
        finally:
            conn.close()

        self._apply_filter()
        mode_txt = " (READ-ONLY)" if self.get_read_only() else ""
        self.on_status(f"Stammdaten geladen: {len(self.all_rows)} Einträge{mode_txt}")

    def _apply_filter(self) -> None:
        q = self.search_var.get().strip().lower()
        kl = self.klasse_var.get()

        out = []
        for r in self.all_rows:
            if kl != "Alle" and str(r.get("klasse_code", "")) != kl:
                continue
            if q:
                hay = " ".join(
                    str(r.get(k) or "")
                    for k in ("extern_key", "firma", "person", "abteilung", "plz", "ort", "mail")
                ).lower()
                if q not in hay:
                    continue
            out.append(r)

        self.filtered_rows = out
        self._render_tree()

    def _render_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        tags = ("readonly_row",) if self.get_read_only() else ()
        for r in self.filtered_rows:
            vals = (
                r["id"],
                r.get("extern_key") or "",
                r.get("firma") or "",
                r.get("person") or "",
                r.get("abteilung") or "",
                r.get("plz") or "",
                r.get("ort") or "",
                r.get("klasse_code") or "",
                f"{float(r.get('alter_preis') or 0):.2f}",
                f"{float(r.get('neuer_preis') or 0):.2f}",
                f"{float(r.get('differenz') or 0):.2f}",
                "Ja" if int(r.get("sendung_aktiv") or 0) else "Nein",
                r.get("mail") or "",
            )
            self.tree.insert("", tk.END, iid=str(r["id"]), values=vals, tags=tags)
        ro_hint = " · READ-ONLY (Suche & Scrollen aktiv)" if self.get_read_only() else ""
        self.info_var.set(f"Angezeigt: {len(self.filtered_rows)} von {len(self.all_rows)} Kunden{ro_hint}")

    def _selected_row(self) -> Optional[dict]:
        sel = self.tree.selection()
        if not sel:
            return None
        rid = int(sel[0])
        for r in self.all_rows:
            if int(r["id"]) == rid:
                return r
        return None

    def _add_row(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return
        self._open_editor_dialog(db_path, row=None)

    def _edit_row(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return
        row = self._selected_row()
        if not row:
            messagebox.showinfo("Hinweis", "Bitte zuerst einen Kunden auswählen.", parent=self)
            return
        self._open_editor_dialog(db_path, row=row)

    def _delete_row(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return
        row = self._selected_row()
        if not row:
            messagebox.showinfo("Hinweis", "Bitte zuerst einen Kunden auswählen.", parent=self)
            return
        if not messagebox.askyesno(
            "Löschen bestätigen",
            f"Kunde #{row['id']} ({row.get('firma') or row.get('extern_key')}) wirklich löschen?",
            parent=self,
        ):
            return
        conn = _open_db(db_path, read_only=False)
        try:
            with conn:
                conn.execute("DELETE FROM kunden WHERE id = ?", (row["id"],))
        finally:
            conn.close()
        write_log("INFO", f"Kunde gelöscht: id={row['id']} key={row.get('extern_key')}")
        self.reload_data()

    def _clear_all_customer_data(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return
        if not self.all_rows:
            messagebox.showinfo("Bereits leer", "In der Kundendatenbank sind keine Einträge vorhanden.", parent=self)
            return

        step1 = messagebox.askyesno(
            "Daten leeren (1/2)",
            f"Alle {len(self.all_rows)} Kunden und die gesamte Preishistorie aus\n"
            f"{db_path.name}\n"
            "unwiderruflich löschen?\n\n"
            "Die Preis-Klassen (1–5) bleiben erhalten.",
            parent=self,
        )
        if not step1:
            return

        step2 = messagebox.askyesno(
            "Endgültige Bestätigung (2/2)",
            "Wirklich komplett leeren? Vorherige Sicherung der data.db empfohlen.",
            parent=self,
        )
        if not step2:
            return

        conn = _open_db(db_path, read_only=False)
        try:
            with conn:
                conn.execute("DELETE FROM preis_historie")
                conn.execute("DELETE FROM kunden")
        finally:
            conn.close()

        write_log("WARN", f"Kundendaten & Preishistorie geleert in {db_path}")
        self.reload_data()
        messagebox.showinfo("Erledigt", "Kunden und Preishistorie wurden geleert.", parent=self)

    def _open_editor_dialog(self, db_path: Path, row: Optional[dict]) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Kunde anlegen" if row is None else f"Kunde #{row['id']} bearbeiten")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("540x620")

        fields = [
            ("extern_key", "Externer Key"),
            ("firma", "Firma"),
            ("person", "Person"),
            ("abteilung", "Abteilung"),
            ("strasse", "Straße"),
            ("plz", "PLZ"),
            ("ort", "Ort"),
            ("region", "Region"),
            ("telefon", "Telefon"),
            ("mail", "E-Mail"),
            ("klasse_code", "Klasse (1-5)"),
            ("kategorie", "Kategorie"),
            ("alter_preis", "Alter Preis"),
            ("kostensteigerung_pct", "Kostensteigerung %"),
            ("neuer_preis", "Neuer Preis"),
            ("hinweis", "Hinweis"),
        ]
        vars_map: dict[str, tk.StringVar] = {}
        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        for i, (key, label) in enumerate(fields):
            ttk.Label(frm, text=label).grid(row=i, column=0, sticky=tk.W, pady=2, padx=(0, 8))
            default_val = "1" if (row is None and key == "klasse_code") else str((row or {}).get(key) or "")
            v = tk.StringVar(value=default_val)
            vars_map[key] = v
            ttk.Entry(frm, textvariable=v).grid(row=i, column=1, sticky=tk.EW, pady=2)

        aktiv_var = tk.BooleanVar(value=bool((row or {}).get("sendung_aktiv", 1)))
        ttk.Checkbutton(frm, text="Sendung aktiv", variable=aktiv_var).grid(
            row=len(fields), column=1, sticky=tk.W, pady=4
        )

        grp_box = ttk.LabelFrame(frm, text="Empfänger-Gruppen", padding=6)
        grp_box.grid(row=len(fields) + 1, column=0, columnspan=2, sticky="ew", pady=(4, 0))

        group_vars: dict[int, tk.BooleanVar] = {}
        assigned_ids: set[int] = set()
        conn_r = _open_db(db_path, read_only=True)
        try:
            all_groups = [dict(g) for g in conn_r.execute("SELECT id, name FROM groups ORDER BY name").fetchall()]
            if row is not None:
                assigned_ids = {
                    int(r["group_id"])
                    for r in conn_r.execute(
                        "SELECT group_id FROM contact_groups WHERE contact_id = ?", (row["id"],)
                    ).fetchall()
                }
        finally:
            conn_r.close()

        if not all_groups:
            ttk.Label(grp_box, text="(Noch keine Gruppen angelegt – über „Gruppen…“ anlegen)", foreground="#666666").pack(
                anchor=tk.W
            )
        else:
            for g in all_groups:
                gid = int(g["id"])
                gv = tk.BooleanVar(value=gid in assigned_ids)
                group_vars[gid] = gv
                ttk.Checkbutton(grp_box, text=str(g["name"]), variable=gv).pack(anchor=tk.W)

        def save() -> None:
            def to_float(s: str) -> float:
                t = s.strip().replace("€", "").replace(" ", "").replace(",", ".")
                return float(t) if t else 0.0

            ext_key = vars_map["extern_key"].get().strip()
            firma = vars_map["firma"].get().strip()
            if not ext_key and not firma:
                messagebox.showwarning("Pflichtfeld", "Bitte Externer Key oder Firma angeben.", parent=dlg)
                return
            if not ext_key:
                ext_key = f"{firma}|{vars_map['ort'].get().strip()}"

            try:
                klasse = int(vars_map["klasse_code"].get().strip() or "1")
                if klasse not in (1, 2, 3, 4, 5):
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Ungültige Klasse", "Klasse muss 1 bis 5 sein.", parent=dlg)
                return

            alt_p = to_float(vars_map["alter_preis"].get())
            kost_pct = to_float(vars_map["kostensteigerung_pct"].get())
            neu_p = to_float(vars_map["neuer_preis"].get())
            diff_p = round(neu_p - alt_p, 2)
            pct = round(((neu_p - alt_p) / alt_p) * 100.0, 2) if alt_p > 0 else 0.0

            payload = (
                ext_key,
                firma,
                vars_map["person"].get().strip(),
                vars_map["abteilung"].get().strip(),
                vars_map["strasse"].get().strip(),
                vars_map["plz"].get().strip(),
                vars_map["ort"].get().strip(),
                vars_map["region"].get().strip(),
                vars_map["telefon"].get().strip(),
                vars_map["mail"].get().strip(),
                klasse,
                vars_map["kategorie"].get().strip(),
                1 if aktiv_var.get() else 0,
                alt_p,
                kost_pct,
                pct,
                neu_p,
                diff_p,
                vars_map["hinweis"].get().strip(),
            )

            cols = _ensure_kunden_schema(db_path, read_only=False)
            col_names = list(KUNDEN_EXTRA_COLUMNS.keys())
            conn = _open_db(db_path, read_only=False)
            try:
                with conn:
                    if row is None:
                        placeholders = ",".join("?" for _ in col_names)
                        cur = conn.execute(
                            f"INSERT INTO kunden({', '.join(col_names)}) VALUES({placeholders})",
                            payload,
                        )
                        contact_id = int(cur.lastrowid)
                    else:
                        set_clause = ", ".join(f"{c}=?" for c in col_names if c in cols)
                        filtered_vals = [val for c, val in zip(col_names, payload) if c in cols]
                        conn.execute(
                            f"UPDATE kunden SET {set_clause} WHERE id=?",
                            [*filtered_vals, row["id"]],
                        )
                        contact_id = int(row["id"])

                    conn.execute("DELETE FROM contact_groups WHERE contact_id = ?", (contact_id,))
                    for gid, gv in group_vars.items():
                        if gv.get():
                            conn.execute(
                                "INSERT OR IGNORE INTO contact_groups(group_id, contact_id) VALUES(?, ?)",
                                (gid, contact_id),
                            )
            finally:
                conn.close()

            dlg.destroy()
            self.reload_data()
            if self.on_groups_changed:
                self.on_groups_changed()

        btns = ttk.Frame(dlg, padding=8)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="Abbrechen", command=dlg.destroy).pack(side=tk.RIGHT, padx=4)
        ttk.Button(btns, text="Speichern", command=save).pack(side=tk.RIGHT)

    def _open_groups_dialog(self) -> None:
        db_path = self.get_db_path()
        if db_path is None or not db_path.exists():
            messagebox.showwarning("Keine Datenbank", "Bitte zuerst eine data.db verbinden.", parent=self)
            return

        dlg = tk.Toplevel(self)
        dlg.title("Empfänger-Gruppen verwalten")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("920x620")
        dlg.minsize(760, 480)

        root = ttk.Frame(dlg, padding=10)
        root.pack(fill=tk.BOTH, expand=True)
        root.columnconfigure(0, weight=1)
        root.columnconfigure(1, weight=1)
        root.rowconfigure(0, weight=1)

        left_box = ttk.LabelFrame(root, text="Ansprechpartner (nach Nachnamen sortiert)", padding=8)
        left_box.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        left_box.columnconfigure(0, weight=1)
        left_box.rowconfigure(1, weight=1)

        search_row = ttk.Frame(left_box)
        search_row.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))

        mb_check = ttk.Menubutton(search_row, text="un/check")
        check_menu = tk.Menu(mb_check, tearoff=0)
        mb_check.configure(menu=check_menu)
        mb_check.pack(side=tk.LEFT, padx=(0, 12))

        ttk.Label(search_row, text="Filter:").pack(side=tk.LEFT, padx=(0, 4))
        v_search = tk.StringVar()
        ent_search = ttk.Entry(search_row, textvariable=v_search, width=22)
        ent_search.pack(side=tk.LEFT, fill=tk.X, expand=True)

        left_canvas = tk.Canvas(left_box, bg="#ffffff", highlightthickness=1, highlightbackground="#d0d7de")
        left_sb = ttk.Scrollbar(left_box, orient=tk.VERTICAL, command=left_canvas.yview)
        left_inner = ttk.Frame(left_canvas)
        left_inner.bind("<Configure>", lambda _e: left_canvas.configure(scrollregion=left_canvas.bbox("all")))
        left_win = left_canvas.create_window((0, 0), window=left_inner, anchor="nw")
        left_canvas.configure(yscrollcommand=left_sb.set)
        left_canvas.bind("<Configure>", lambda e: left_canvas.itemconfigure(left_win, width=e.width))
        left_canvas.grid(row=1, column=0, sticky="nsew")
        left_sb.grid(row=1, column=1, sticky="ns")

        right_box = ttk.LabelFrame(root, text="Gruppen & Mitglieder (unabhängig vom Stammdaten-Lock)", padding=8)
        right_box.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        right_box.columnconfigure(0, weight=1)
        right_box.rowconfigure(1, weight=1)

        new_grp_row = ttk.Frame(right_box)
        new_grp_row.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))
        v_new_grp = tk.StringVar()
        ent_new_grp = ttk.Entry(new_grp_row, textvariable=v_new_grp)
        ent_new_grp.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 6))

        right_canvas = tk.Canvas(right_box, bg="#ffffff", highlightthickness=1, highlightbackground="#d0d7de")
        right_sb = ttk.Scrollbar(right_box, orient=tk.VERTICAL, command=right_canvas.yview)
        right_inner = ttk.Frame(right_canvas)
        right_inner.bind("<Configure>", lambda _e: right_canvas.configure(scrollregion=right_canvas.bbox("all")))
        right_win = right_canvas.create_window((0, 0), window=right_inner, anchor="nw")
        right_canvas.configure(yscrollcommand=right_sb.set)
        right_canvas.bind("<Configure>", lambda e: right_canvas.itemconfigure(right_win, width=e.width))
        right_canvas.grid(row=1, column=0, sticky="nsew")
        right_sb.grid(row=1, column=1, sticky="ns")

        status_var = tk.StringVar(value="Links Kontakte anhaken, dann rechts beim grünen + in die Gruppe übernehmen.")
        ttk.Label(root, textvariable=status_var, foreground="#444444").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(8, 0)
        )

        selected_contact_ids: set[int] = set()
        expanded_group_ids: set[int] = set()
        contacts_by_id: dict[int, dict] = {}
        sorted_contacts: list[dict] = []

        def notify_change(msg: str) -> None:
            status_var.set(msg)
            self.on_status(msg)
            if self.on_groups_changed:
                self.on_groups_changed()

        def load_contacts() -> None:
            nonlocal sorted_contacts, contacts_by_id
            conn = _open_db(db_path, read_only=True)
            try:
                rows = [
                    dict(r)
                    for r in conn.execute("SELECT id, firma, person, ort FROM kunden").fetchall()
                ]
            finally:
                conn.close()
            sorted_contacts = sorted(rows, key=_contact_sort_key)
            contacts_by_id = {int(c["id"]): c for c in sorted_contacts}

        def _visible_contact_ids() -> list[int]:
            needle = v_search.get().strip().lower()
            out: list[int] = []
            for c in sorted_contacts:
                person = str(c.get("person") or "").strip()
                firma = str(c.get("firma") or "").strip()
                ort = str(c.get("ort") or "").strip()
                if needle and needle not in f"{person} {firma} {ort}".lower():
                    continue
                out.append(int(c["id"]))
            return out

        def _check_all() -> None:
            for cid in _visible_contact_ids():
                selected_contact_ids.add(cid)
            render_contacts()
            status_var.set(f"{len(selected_contact_ids)} Kontakt(e) markiert.")

        def _uncheck_all() -> None:
            for cid in _visible_contact_ids():
                selected_contact_ids.discard(cid)
            render_contacts()
            status_var.set("Markierungen aufgehoben.")

        check_menu.add_command(label="alles Markieren", command=_check_all)
        check_menu.add_command(label="Markierungen aufheben", command=_uncheck_all)

        def _show_duplicate_composition_dialog(existing_group_name: str, candidate_name: str) -> None:
            warn_dlg = tk.Toplevel(dlg)
            warn_dlg.title("Gruppe existiert bereits")
            warn_dlg.transient(dlg)
            warn_dlg.grab_set()
            warn_dlg.resizable(False, False)

            frm_w = ttk.Frame(warn_dlg, padding=16)
            frm_w.pack(fill=tk.BOTH, expand=True)

            msg = (
                f"Die Zusammenstellung für „{candidate_name}“ entspricht exakt der "
                f"bereits vorhandenen Gruppe „{existing_group_name}“.\n\n"
                "Es wurde keine doppelte Gruppe angelegt."
            )
            ttk.Label(frm_w, text=msg, wraplength=380, justify=tk.LEFT).pack(anchor=tk.W, pady=(0, 14))
            ttk.Button(warn_dlg, text="verstanden", command=warn_dlg.destroy).pack(anchor=tk.E)

            warn_dlg.wait_window()

        def _find_matching_group(member_ids: set[int]) -> Optional[str]:
            if not member_ids:
                return None
            target = frozenset(member_ids)
            c = _open_db(db_path, read_only=True)
            try:
                groups = c.execute("SELECT id, name FROM groups ORDER BY name COLLATE NOCASE").fetchall()
                rows = c.execute("SELECT group_id, contact_id FROM contact_groups").fetchall()
            finally:
                c.close()

            by_group: dict[int, set[int]] = {}
            for r in rows:
                by_group.setdefault(int(r["group_id"]), set()).add(int(r["contact_id"]))

            for g in groups:
                gid = int(g["id"])
                if frozenset(by_group.get(gid, set())) == target:
                    return str(g["name"])
            return None

        def render_contacts() -> None:
            for w in left_inner.winfo_children():
                w.destroy()
            needle = v_search.get().strip().lower()
            shown = 0
            for c in sorted_contacts:
                cid = int(c["id"])
                person = str(c.get("person") or "").strip()
                firma = str(c.get("firma") or "").strip()
                ort = str(c.get("ort") or "").strip()
                if needle and needle not in f"{person} {firma} {ort}".lower():
                    continue

                card = tk.Frame(left_inner, bg="#ffffff", pady=3, padx=6)
                card.pack(fill=tk.X, expand=True)

                var = tk.BooleanVar(value=cid in selected_contact_ids)

                def _toggle(c_id: int = cid, v: tk.BooleanVar = var) -> None:
                    if v.get():
                        selected_contact_ids.add(c_id)
                    else:
                        selected_contact_ids.discard(c_id)

                chk = tk.Checkbutton(card, variable=var, command=_toggle, bg="#ffffff", activebackground="#ffffff")
                chk.grid(row=0, column=0, rowspan=2, sticky="n", padx=(0, 4))

                title_txt = person if person else (firma or f"Kontakt #{cid}")
                lbl_main = tk.Label(
                    card,
                    text=title_txt,
                    bg="#ffffff",
                    fg="#111827",
                    font=("Segoe UI", 9, "bold" if not person else "normal"),
                    anchor="w",
                )
                lbl_main.grid(row=0, column=1, sticky="w")

                if person and firma:
                    lbl_sub = tk.Label(
                        card,
                        text=f"({firma})",
                        bg="#ffffff",
                        fg="#555555",
                        font=("Segoe UI", 8, "italic"),
                        anchor="w",
                    )
                    lbl_sub.grid(row=1, column=1, sticky="w")

                tk.Frame(left_inner, bg="#eef2f6", height=1).pack(fill=tk.X)
                shown += 1

            if shown == 0:
                tk.Label(left_inner, text="(Keine Kontakte gefunden)", bg="#ffffff", fg="#666666", pady=12).pack()

        def render_groups() -> None:
            for w in right_inner.winfo_children():
                w.destroy()
            conn = _open_db(db_path, read_only=True)
            try:
                groups = [dict(g) for g in conn.execute("SELECT id, name FROM groups ORDER BY name COLLATE NOCASE").fetchall()]
                members_map: dict[int, list[int]] = {}
                for r in conn.execute("SELECT group_id, contact_id FROM contact_groups").fetchall():
                    members_map.setdefault(int(r["group_id"]), []).append(int(r["contact_id"]))
            finally:
                conn.close()

            if not groups:
                tk.Label(right_inner, text="(Noch keine Gruppen angelegt)", bg="#ffffff", fg="#666666", pady=12).pack()
                return

            for g in groups:
                gid = int(g["gid"]) if "gid" in g else int(g["id"])
                gname = str(g["name"])
                member_ids = members_map.get(gid, [])
                is_open = gid in expanded_group_ids

                hdr = tk.Frame(right_inner, bg="#f3f4f6", padx=6, pady=4)
                hdr.pack(fill=tk.X, pady=(2, 0))

                arrow = "▾" if is_open else "▸"

                def _toggle_open(group_id: int = gid) -> None:
                    if group_id in expanded_group_ids:
                        expanded_group_ids.remove(group_id)
                    else:
                        expanded_group_ids.add(group_id)
                    render_groups()

                btn_arrow = tk.Button(
                    hdr,
                    text=f"{arrow}  {gname}  ({len(member_ids)})",
                    command=_toggle_open,
                    bg="#f3f4f6",
                    activebackground="#e5e7eb",
                    relief=tk.FLAT,
                    anchor="w",
                    font=("Segoe UI", 9, "bold"),
                )
                btn_arrow.pack(side=tk.LEFT, fill=tk.X, expand=True)

                def _add_selected(group_id: int = gid, group_name: str = gname) -> None:
                    if not selected_contact_ids:
                        messagebox.showinfo(
                            "Keine Auswahl",
                            "Bitte links zuerst mindestens einen Ansprechpartner anhaken.",
                            parent=dlg,
                        )
                        return
                    try:
                        c = _open_db(db_path, read_only=False)
                        try:
                            with c:
                                for cid in selected_contact_ids:
                                    c.execute(
                                        "INSERT OR IGNORE INTO contact_groups(group_id, contact_id) VALUES(?, ?)",
                                        (group_id, cid),
                                    )
                        finally:
                            c.close()
                        expanded_group_ids.add(group_id)
                        render_groups()
                        notify_change(f"{len(selected_contact_ids)} Kontakt(e) in Gruppe „{group_name}“ übernommen.")
                    except Exception as exc:
                        messagebox.showerror("DB-Fehler", f"Konnte nicht hinzufügen:\n{exc}", parent=dlg)

                def _rename_group(group_id: int = gid, old_name: str = gname) -> None:
                    new_name = simpledialog.askstring(
                        "Gruppe umbenennen",
                        f"Neuer Name für „{old_name}“:",
                        initialvalue=old_name,
                        parent=dlg,
                    )
                    if not new_name or not new_name.strip() or new_name.strip() == old_name:
                        return
                    try:
                        c = _open_db(db_path, read_only=False)
                        try:
                            with c:
                                c.execute("UPDATE groups SET name=? WHERE id=?", (new_name.strip(), group_id))
                        finally:
                            c.close()
                        render_groups()
                        notify_change(f"Gruppe umbenannt in „{new_name.strip()}“.")
                    except Exception as exc:
                        messagebox.showerror("Fehler", f"Umbenennen fehlgeschlagen:\n{exc}", parent=dlg)

                def _delete_group(group_id: int = gid, group_name: str = gname) -> None:
                    if not messagebox.askyesno(
                        "Gruppe löschen",
                        f"Gruppe „{group_name}“ wirklich löschen?\n(Die Kunden selbst bleiben erhalten.)",
                        parent=dlg,
                    ):
                        return
                    try:
                        c = _open_db(db_path, read_only=False)
                        try:
                            with c:
                                c.execute("DELETE FROM groups WHERE id=?", (group_id,))
                        finally:
                            c.close()
                        expanded_group_ids.discard(group_id)
                        render_groups()
                        notify_change(f"Gruppe „{group_name}“ gelöscht.")
                    except Exception as exc:
                        messagebox.showerror("Fehler", f"Löschen fehlgeschlagen:\n{exc}", parent=dlg)

                tk.Button(
                    hdr,
                    text="+",
                    command=_add_selected,
                    bg="#16a34a",
                    fg="#ffffff",
                    activebackground="#15803d",
                    activeforeground="#ffffff",
                    relief=tk.FLAT,
                    width=3,
                    font=("Segoe UI", 9, "bold"),
                ).pack(side=tk.LEFT, padx=(4, 2))
                tk.Button(
                    hdr,
                    text="✎",
                    command=_rename_group,
                    bg="#e5e7eb",
                    relief=tk.FLAT,
                    width=3,
                ).pack(side=tk.LEFT, padx=2)
                tk.Button(
                    hdr,
                    text="🗑",
                    command=_delete_group,
                    bg="#fee2e2",
                    fg="#991b1b",
                    relief=tk.FLAT,
                    width=3,
                ).pack(side=tk.LEFT, padx=(2, 0))

                if is_open:
                    if not member_ids:
                        tk.Label(
                            right_inner,
                            text="    (keine Mitglieder)",
                            bg="#ffffff",
                            fg="#777777",
                            font=("Segoe UI", 8, "italic"),
                            anchor="w",
                            pady=2,
                        ).pack(fill=tk.X)
                    else:
                        sorted_members = sorted(
                            [contacts_by_id[mid] for mid in member_ids if mid in contacts_by_id],
                            key=_contact_sort_key,
                        )
                        for m in sorted_members:
                            mid = int(m["id"])
                            mperson = str(m.get("person") or "").strip()
                            mfirma = str(m.get("firma") or "").strip()
                            mrow = tk.Frame(right_inner, bg="#ffffff", padx=18, pady=2)
                            mrow.pack(fill=tk.X)

                            m_lbl = f"{mperson} ({mfirma})" if (mperson and mfirma) else (mperson or mfirma or f"#{mid}")
                            tk.Label(mrow, text=m_lbl, bg="#ffffff", fg="#374151", anchor="w").pack(
                                side=tk.LEFT, fill=tk.X, expand=True
                            )

                            def _remove_member(group_id: int = gid, contact_id: int = mid, group_name: str = gname) -> None:
                                try:
                                    c = _open_db(db_path, read_only=False)
                                    try:
                                        with c:
                                            c.execute(
                                                "DELETE FROM contact_groups WHERE group_id=? AND contact_id=?",
                                                (group_id, contact_id),
                                            )
                                    finally:
                                        c.close()
                                    render_groups()
                                    notify_change(f"Mitglied aus „{group_name}“ entfernt.")
                                except Exception as exc:
                                    messagebox.showerror("Fehler", f"Entfernen fehlgeschlagen:\n{exc}", parent=dlg)

                            tk.Button(
                                mrow,
                                text="-",
                                command=_remove_member,
                                bg="#fee2e2",
                                fg="#b91c1c",
                                activebackground="#fecaca",
                                relief=tk.FLAT,
                                width=3,
                                font=("Segoe UI", 9, "bold"),
                            ).pack(side=tk.RIGHT)

        def add_group() -> None:
            name = v_new_grp.get().strip()
            if not name:
                messagebox.showwarning("Hinweis", "Bitte einen Gruppennamen eingeben.", parent=dlg)
                ent_new_grp.focus_set()
                return

            duplicate_of = _find_matching_group(selected_contact_ids)
            if duplicate_of is not None:
                _show_duplicate_composition_dialog(duplicate_of, name)
                return

            try:
                c = _open_db(db_path, read_only=False)
                try:
                    with c:
                        cur = c.execute("INSERT INTO groups(name) VALUES(?)", (name,))
                        new_id = int(cur.lastrowid)
                        for cid in selected_contact_ids:
                            c.execute(
                                "INSERT OR IGNORE INTO contact_groups(group_id, contact_id) VALUES(?, ?)",
                                (new_id, cid),
                            )
                finally:
                    c.close()
                v_new_grp.set("")
                expanded_group_ids.add(new_id)
                render_groups()
                notify_change(f"Gruppe „{name}“ angelegt.")
            except sqlite3.IntegrityError:
                messagebox.showinfo("Bereits vorhanden", f"Die Gruppe „{name}“ existiert bereits.", parent=dlg)
            except Exception as exc:
                messagebox.showerror("Fehler", f"Gruppe konnte nicht angelegt werden:\n{exc}", parent=dlg)

        ttk.Button(new_grp_row, text="Gruppe anlegen", command=add_group).pack(side=tk.LEFT)
        ent_new_grp.bind("<Return>", lambda _e: add_group())
        ent_search.bind("<KeyRelease>", lambda _e: render_contacts())

        btns = ttk.Frame(dlg, padding=(10, 0, 10, 10))
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="Schließen", command=dlg.destroy).pack(side=tk.RIGHT)

        load_contacts()
        render_contacts()
        render_groups()

    def _import_file(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return
        p = filedialog.askopenfilename(
            parent=self,
            title="Kunden importieren (CSV / Excel)",
            filetypes=[
                ("Tabellen (CSV / Excel)", "*.csv *.xlsx *.xlsm *.xltx"),
                ("Alle Dateien", "*.*"),
            ],
        )
        if not p:
            return

        path_obj = Path(p)
        try:
            if path_obj.suffix.lower() == ".csv":
                with path_obj.open("r", encoding="utf-8-sig", newline="") as f:
                    sample = f.read(2048)
                    f.seek(0)
                    delim = ";" if sample.count(";") >= sample.count(",") else ","
                    reader = csv.DictReader(f, delimiter=delim)
                    records = [dict(r) for r in reader]
            else:
                records = read_records(path_obj)
        except Exception as exc:
            messagebox.showerror("Import-Fehler", f"Datei konnte nicht gelesen werden:\n{exc}", parent=self)
            return

        def to_float(v: object) -> float:
            s = str(v or "").strip().replace("€", "").replace(" ", "").replace(",", ".")
            try:
                return float(s) if s else 0.0
            except ValueError:
                return 0.0

        def to_int(v: object, default: int = 1) -> int:
            s = str(v or "").strip()
            try:
                return int(float(s.replace(",", "."))) if s else default
            except ValueError:
                return default

        _ensure_kunden_schema(db_path, read_only=False)
        imported = 0
        conn = _open_db(db_path, read_only=False)
        try:
            with conn:
                for rec in records:
                    firma = str(rec.get("firma") or rec.get("Firma") or "").strip()
                    ort = str(rec.get("ort") or rec.get("Ort") or "").strip()
                    ext_key = str(rec.get("extern_key") or "").strip() or f"{firma}|{ort}".strip("|")
                    if not ext_key and not firma:
                        continue
                    klasse = to_int(rec.get("klasse_code"), 1)
                    if klasse not in (1, 2, 3, 4, 5):
                        klasse = 1
                    alt_p = to_float(rec.get("alter_preis"))
                    kost_pct = to_float(rec.get("kostensteigerung_pct"))
                    neu_p = to_float(rec.get("neuer_preis"))
                    diff_p = (
                        to_float(rec.get("differenz"))
                        if rec.get("differenz") not in (None, "")
                        else round(neu_p - alt_p, 2)
                    )
                    pct = (
                        to_float(rec.get("steigerung_prozent"))
                        if rec.get("steigerung_prozent") not in (None, "")
                        else (round(((neu_p - alt_p) / alt_p) * 100.0, 2) if alt_p > 0 else 0.0)
                    )
                    aktiv = (
                        1
                        if str(rec.get("sendung_aktiv") or "1").strip().lower() in ("1", "true", "ja", "yes")
                        else 0
                    )

                    conn.execute(
                        """
                        INSERT INTO kunden(
                            extern_key, firma, person, abteilung, strasse, plz, ort, region,
                            telefon, mail, klasse_code, kategorie, sendung_aktiv,
                            alter_preis, kostensteigerung_pct, steigerung_prozent, neuer_preis, differenz, hinweis
                        ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                        ON CONFLICT(extern_key) DO UPDATE SET
                            firma=COALESCE(NULLIF(excluded.firma, ''), kunden.firma),
                            person=COALESCE(NULLIF(excluded.person, ''), kunden.person),
                            abteilung=COALESCE(NULLIF(excluded.abteilung, ''), kunden.abteilung),
                            strasse=COALESCE(NULLIF(excluded.strasse, ''), kunden.strasse),
                            plz=COALESCE(NULLIF(excluded.plz, ''), kunden.plz),
                            ort=COALESCE(NULLIF(excluded.ort, ''), kunden.ort),
                            region=COALESCE(NULLIF(excluded.region, ''), kunden.region),
                            telefon=COALESCE(NULLIF(excluded.telefon, ''), kunden.telefon),
                            mail=COALESCE(NULLIF(excluded.mail, ''), kunden.mail),
                            klasse_code=excluded.klasse_code,
                            kategorie=COALESCE(NULLIF(excluded.kategorie, ''), kunden.kategorie),
                            sendung_aktiv=excluded.sendung_aktiv,
                            alter_preis=excluded.alter_preis,
                            kostensteigerung_pct=excluded.kostensteigerung_pct,
                            steigerung_prozent=excluded.steigerung_prozent,
                            neuer_preis=excluded.neuer_preis,
                            differenz=excluded.differenz,
                            hinweis=COALESCE(NULLIF(excluded.hinweis, ''), kunden.hinweis)
                        """,
                        (
                            ext_key,
                            firma,
                            str(rec.get("person") or "").strip(),
                            str(rec.get("abteilung") or "").strip(),
                            str(rec.get("strasse") or "").strip(),
                            str(rec.get("plz") or "").strip(),
                            ort,
                            str(rec.get("region") or "").strip(),
                            str(rec.get("telefon") or "").strip(),
                            str(rec.get("mail") or "").strip(),
                            klasse,
                            str(rec.get("kategorie") or "").strip(),
                            aktiv,
                            alt_p,
                            kost_pct,
                            pct,
                            neu_p,
                            diff_p,
                            str(rec.get("hinweis") or "").strip(),
                        ),
                    )
                    imported += 1
        finally:
            conn.close()

        self.reload_data()
        messagebox.showinfo("Import fertig", f"{imported} Datensätze verarbeitet.", parent=self)

    def _export_csv(self) -> None:
        if not self.filtered_rows:
            messagebox.showinfo("Export", "Keine Datensätze zum Exportieren vorhanden.", parent=self)
            return
        p = filedialog.asksaveasfilename(
            parent=self,
            defaultextension=".csv",
            initialfile="stammdaten_export.csv",
            filetypes=[("CSV-Datei", "*.csv")],
        )
        if not p:
            return
        cols = list(self.filtered_rows[0].keys())
        with open(p, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.DictWriter(f, fieldnames=cols, delimiter=";")
            w.writeheader()
            w.writerows(self.filtered_rows)
        messagebox.showinfo("Export fertig", f"{len(self.filtered_rows)} Zeilen exportiert.", parent=self)

    def _open_klassen_dialog(self) -> None:
        db_path = self.get_db_path()
        if not db_path or not db_path.exists():
            messagebox.showwarning("Keine Datenbank", "Bitte zuerst eine data.db verbinden.", parent=self)
            return

        dlg = tk.Toplevel(self)
        dlg.title("Preis-Klassen (1–5)")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("640x300")

        conn = _open_db(db_path, read_only=self.get_read_only())
        try:
            rows = [dict(r) for r in conn.execute("SELECT * FROM preis_klassen ORDER BY code").fetchall()]
        finally:
            conn.close()

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)

        headers = ["Code", "Bezeichnung", "Weitergabe-Quote", "Max. Steigerung %", "Beschreibung"]
        for c_idx, h in enumerate(headers):
            ttk.Label(frm, text=h, font=("Segoe UI", 9, "bold")).grid(row=0, column=c_idx, padx=4, pady=4, sticky=tk.W)

        editors = []
        for r_idx, r in enumerate(rows, start=1):
            v_name = tk.StringVar(value=str(r.get("bezeichnung") or ""))
            v_q = tk.StringVar(
                value=str(r.get("weitergabe_quote") if r.get("weitergabe_quote") is not None else 1.0)
            )
            v_cap = tk.StringVar(value="" if r.get("max_steigerung_pct") is None else str(r.get("max_steigerung_pct")))
            v_desc = tk.StringVar(value=str(r.get("beschreibung") or ""))

            ttk.Label(frm, text=str(r["code"])).grid(row=r_idx, column=0, padx=4, pady=3)
            ttk.Entry(frm, textvariable=v_name, width=18).grid(row=r_idx, column=1, padx=4, pady=3)
            ttk.Entry(frm, textvariable=v_q, width=14).grid(row=r_idx, column=2, padx=4, pady=3)
            ttk.Entry(frm, textvariable=v_cap, width=14).grid(row=r_idx, column=3, padx=4, pady=3)
            ttk.Entry(frm, textvariable=v_desc, width=28).grid(row=r_idx, column=4, padx=4, pady=3)
            editors.append((r["code"], v_name, v_q, v_cap, v_desc))

        def save_classes() -> None:
            if self.get_read_only():
                messagebox.showwarning("Read-only", "Im Abteilungs-Share (Read-only) nicht speicherbar.", parent=dlg)
                return
            conn_w = _open_db(db_path, read_only=False)
            try:
                with conn_w:
                    for code, v_name, v_q, v_cap, v_desc in editors:
                        q_val = float(str(v_q.get()).replace(",", "."))
                        cap_raw = str(v_cap.get()).strip().replace(",", ".")
                        cap_val = float(cap_raw) if cap_raw else None
                        conn_w.execute(
                            """
                            UPDATE preis_klassen
                            SET bezeichnung=?, weitergabe_quote=?, max_steigerung_pct=?, beschreibung=?
                            WHERE code=?
                            """,
                            (v_name.get().strip(), q_val, cap_val, v_desc.get().strip(), code),
                        )
            finally:
                conn_w.close()
            dlg.destroy()
            messagebox.showinfo("Gespeichert", "Preis-Klassen aktualisiert.", parent=self)

        btns = ttk.Frame(dlg, padding=8)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="Schließen", command=dlg.destroy).pack(side=tk.RIGHT, padx=4)
        if not self.get_read_only():
            ttk.Button(btns, text="Speichern", command=save_classes).pack(side=tk.RIGHT)

    def _open_hike_dialog(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return

        dlg = tk.Toplevel(self)
        dlg.title("Jahreserhöhung berechnen & buchen")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("430x220")

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        v_jahr = tk.StringVar(value="2027")
        v_kost = tk.StringVar(value="5.0")
        v_basis = tk.StringVar(value="neuer_preis")

        ttk.Label(frm, text="Zieljahr:").grid(row=0, column=0, sticky=tk.W, pady=6)
        ttk.Entry(frm, textvariable=v_jahr).grid(row=0, column=1, sticky=tk.EW, pady=6)

        ttk.Label(frm, text="Kostensteigerung (%):").grid(row=1, column=0, sticky=tk.W, pady=6)
        ttk.Entry(frm, textvariable=v_kost).grid(row=1, column=1, sticky=tk.EW, pady=6)

        ttk.Label(frm, text="Rechenbasis:").grid(row=2, column=0, sticky=tk.W, pady=6)
        ttk.Combobox(frm, textvariable=v_basis, state="readonly", values=["neuer_preis", "alter_preis"]).grid(
            row=2, column=1, sticky=tk.EW, pady=6
        )

        def run_hike() -> None:
            try:
                jahr = int(v_jahr.get().strip())
                kost = float(v_kost.get().strip().replace(",", "."))
            except ValueError:
                messagebox.showwarning("Eingabe prüfen", "Jahr und Kostensteigerung müssen gültige Zahlen sein.", parent=dlg)
                return

            basis_col = "neuer_preis" if v_basis.get() == "neuer_preis" else "alter_preis"
            conn = _open_db(db_path, read_only=False)
            try:
                klassen = {
                    int(r["code"]): dict(r)
                    for r in conn.execute("SELECT code, weitergabe_quote, max_steigerung_pct FROM preis_klassen").fetchall()
                }
                kunden = [dict(r) for r in conn.execute("SELECT * FROM kunden").fetchall()]
                count = 0
                with conn:
                    for k in kunden:
                        basis = float(k.get(basis_col) or k.get("alter_preis") or 0.0)
                        if basis <= 0:
                            continue
                        kl = klassen.get(
                            int(k.get("klasse_code") or 1), {"weitergabe_quote": 1.0, "max_steigerung_pct": None}
                        )
                        quote = float(kl.get("weitergabe_quote") if kl.get("weitergabe_quote") is not None else 1.0)
                        pct = kost * quote
                        cap = kl.get("max_steigerung_pct")
                        if cap is not None:
                            pct = min(pct, float(cap))
                        neu = round(basis * (1.0 + pct / 100.0), 2)
                        alt_ref = float(k.get("alter_preis") or basis)
                        diff = round(neu - alt_ref, 2)

                        conn.execute(
                            """
                            UPDATE kunden
                            SET alter_preis=?, kostensteigerung_pct=?, steigerung_prozent=?, neuer_preis=?, differenz=?
                            WHERE id=?
                            """,
                            (alt_ref, kost, round(pct, 2), neu, diff, k["id"]),
                        )
                        conn.execute(
                            """
                            INSERT INTO preis_historie(kunde_id, jahr, klasse_code, basis_preis, neuer_preis, prozent_angewendet, quelle)
                            VALUES(?,?,?,?,?,?,?)
                            """,
                            (k["id"], jahr, int(k.get("klasse_code") or 1), basis, neu, round(pct, 2), "gui_jahreserhoehung"),
                        )
                        count += 1
            finally:
                conn.close()

            dlg.destroy()
            self.reload_data()
            messagebox.showinfo("Jahreserhöhung gebucht", f"{count} Kunden für {jahr} aktualisiert.", parent=self)

        btns = ttk.Frame(dlg, padding=8)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="Abbrechen", command=dlg.destroy).pack(side=tk.RIGHT, padx=4)
        ttk.Button(btns, text="Berechnen & buchen", command=run_hike).pack(side=tk.RIGHT)
