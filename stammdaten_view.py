from __future__ import annotations

import csv
import sqlite3
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Any, Callable, Optional

from brief_engine import read_records, write_log
from db_core import connect_sqlite, init_data_db
from price_calc_engine import CustomerPriceItem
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


def _contact_sort_key(contact: dict[str, Any]) -> tuple[str, str, str]:
    person = str(contact.get("person") or "").strip()
    firma = str(contact.get("firma") or "").strip()
    if person:
        parts = person.split()
        nachname = parts[-1].lower()
        vorname = " ".join(parts[:-1]).lower()
        return (nachname, vorname, firma.lower())
    return (firma.lower(), "", "")


class StammdatenView(ttk.Frame):
    """Gemeinsame Stammdaten- & Kundenpreis-Ansicht auf Basis von data.db."""

    def __init__(
        self,
        parent: tk.Misc,
        get_db_path: Callable[[], Optional[Path]],
        on_status: Callable[[str], None],
        get_read_only: Optional[Callable[[], bool]] = None,
        on_groups_changed: Optional[Callable[[], None]] = None,
        get_versand_puffer: Optional[Callable[[], Any]] = None,
        on_versand_puffer_changed: Optional[Callable[[], None]] = None,
    ) -> None:
        super().__init__(parent)
        self.get_db_path = get_db_path
        self.on_status = on_status
        self.get_read_only = get_read_only or (lambda: False)
        self.on_groups_changed = on_groups_changed
        self.get_versand_puffer = get_versand_puffer
        self.on_versand_puffer_changed = on_versand_puffer_changed

        self.write_widgets: list[tk.Widget] = []
        self._write_menu_items: list[tuple[tk.Menu, int]] = []
        self._rows_cache: list[dict[str, Any]] = []
        self._filter_after_id: Optional[str] = None
        self._sort_col: str = "firma"
        self._sort_desc: bool = False

        self._build_ui()
        self.reload_data()

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)

        top = ttk.Frame(self, padding=(4, 4))
        top.grid(row=0, column=0, sticky="ew")

        # Kompakte Menüs: Kunden ▾, Daten ▾, Preise ▾
        btn_kunden = ttk.Menubutton(top, text="Kunden ▾")
        kunden_menu = tk.Menu(btn_kunden, tearoff=0)
        kunden_menu.add_command(label="Neu…", command=self._add_row)
        kunden_menu.add_command(label="Bearbeiten…", command=self._edit_selected_row)
        kunden_menu.add_command(label="Neu laden", command=self.reload_data)
        kunden_menu.add_separator()
        kunden_menu.add_command(label="Löschen…", command=self._delete_row)
        btn_kunden["menu"] = kunden_menu
        btn_kunden.pack(side=tk.LEFT, padx=(0, 4))
        self._register_write_menu_item(kunden_menu, "Neu…")
        self._register_write_menu_item(kunden_menu, "Bearbeiten…")
        self._register_write_menu_item(kunden_menu, "Löschen…")

        btn_daten = ttk.Menubutton(top, text="Daten ▾")
        daten_menu = tk.Menu(btn_daten, tearoff=0)
        daten_menu.add_command(label="Import CSV/Excel…", command=self._import_csv_excel)
        daten_menu.add_command(label="Export CSV…", command=self._export_csv)
        daten_menu.add_separator()
        daten_menu.add_command(label="Daten leeren…", command=self._clear_all_rows)
        btn_daten["menu"] = daten_menu
        btn_daten.pack(side=tk.LEFT, padx=(0, 4))
        self._register_write_menu_item(daten_menu, "Import CSV/Excel…")
        self._register_write_menu_item(daten_menu, "Daten leeren…")

        btn_preise = ttk.Menubutton(top, text="Preise ▾")
        preise_menu = tk.Menu(btn_preise, tearoff=0)
        preise_menu.add_command(label="Preis-Klassen", command=self._open_classes_dialog)
        preise_menu.add_command(label="Gruppen…", command=self._open_groups_dialog)
        preise_menu.add_separator()
        preise_menu.add_command(label="Neuberechnung…", command=self._open_precalc_dialog)
        btn_preise["menu"] = preise_menu
        btn_preise.pack(side=tk.LEFT, padx=(0, 8))
        self._register_write_menu_item(preise_menu, "Preis-Klassen")
        self._register_write_menu_item(preise_menu, "Gruppen…")
        self._register_write_menu_item(preise_menu, "Neuberechnung…")

        self.lbl_mode = ttk.Label(top, text="", font=("Segoe UI", 9, "bold"))
        self.lbl_mode.pack(side=tk.RIGHT, padx=6)

        # Filterleiste
        flt = ttk.Frame(self, padding=(4, 2))
        flt.grid(row=1, column=0, sticky="ew")
        self.v_filter = tk.StringVar()
        ttk.Label(flt, text="Filter:").pack(side=tk.LEFT, padx=(0, 4))
        ent = ttk.Entry(flt, textvariable=self.v_filter, width=32)
        ent.pack(side=tk.LEFT, padx=(0, 6))
        ent.bind("<KeyRelease>", lambda _e: self._schedule_filter())
        ttk.Button(flt, text="Reset", command=self._reset_filter).pack(side=tk.LEFT)

        # Tabelle
        tbl = ttk.Frame(self, padding=(4, 2))
        tbl.grid(row=2, column=0, sticky="nsew")
        tbl.columnconfigure(0, weight=1)
        tbl.rowconfigure(0, weight=1)

        cols = (
            "id",
            "firma",
            "person",
            "plz",
            "ort",
            "klasse",
            "aktiv",
            "alter_preis",
            "steigerung",
            "neuer_preis",
            "differenz",
            "mail",
        )
        self.tree = ttk.Treeview(tbl, columns=cols, show="headings", selectmode="browse", height=16)
        headings = {
            "id": ("ID", 52, "e"),
            "firma": ("Firma", 210, "w"),
            "person": ("Ansprechpartner", 160, "w"),
            "plz": ("PLZ", 72, "w"),
            "ort": ("Ort", 140, "w"),
            "klasse": ("Klasse", 75, "w"),
            "aktiv": ("Aktiv", 62, "center"),
            "alter_preis": ("Alt (€)", 95, "e"),
            "steigerung": ("Steig. %", 85, "e"),
            "neuer_preis": ("Neu (€)", 95, "e"),
            "differenz": ("Diff (€)", 95, "e"),
            "mail": ("E-Mail", 190, "w"),
        }
        for c, (title, w, anchor) in headings.items():
            self.tree.heading(c, text=title, command=lambda col=c: self._sort_by(col))
            self.tree.column(c, width=w, anchor=anchor)

        ysb = ttk.Scrollbar(tbl, orient=tk.VERTICAL, command=self.tree.yview)
        xsb = ttk.Scrollbar(tbl, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")

        self.tree.bind("<Double-1>", lambda _e: self._edit_selected_row())

    def _register_write_menu_item(self, menu: tk.Menu, label: str) -> None:
        try:
            idx = menu.index(label)
            if idx is not None:
                self._write_menu_items.append((menu, int(idx)))
        except tk.TclError:
            pass

    def _apply_read_only_state(self) -> None:
        ro = bool(self.get_read_only())
        for w in self.write_widgets:
            try:
                w.configure(state=tk.DISABLED if ro else tk.NORMAL)
            except Exception:
                pass
        for menu, idx in self._write_menu_items:
            try:
                menu.entryconfigure(idx, state=tk.DISABLED if ro else tk.NORMAL)
            except Exception:
                pass
        if ro:
            self.lbl_mode.configure(text="READ-ONLY (Abteilungs-Share)", foreground="#991b1b")
        else:
            self.lbl_mode.configure(text="SCHREIBMODUS (Sitzungs-Lock)", foreground="#166534")

    def _ensure_write_allowed(self) -> Optional[Path]:
        db_path = self.get_db_path()
        if not db_path or not db_path.exists():
            messagebox.showwarning("Keine data.db", "Bitte zuerst eine data.db verbinden.", parent=self)
            return None
        if self.get_read_only():
            messagebox.showwarning(
                "Nur lesend",
                "Die data.db ist aktuell im Read-Only-Modus gesperrt.",
                parent=self,
            )
            return None
        return db_path

    def _schedule_filter(self) -> None:
        if self._filter_after_id is not None:
            self.after_cancel(self._filter_after_id)
        self._filter_after_id = self.after(150, self._apply_filter)

    def _reset_filter(self) -> None:
        self.v_filter.set("")
        self._apply_filter()

    def _sort_by(self, col: str) -> None:
        if self._sort_col == col:
            self._sort_desc = not self._sort_desc
        else:
            self._sort_col = col
            self._sort_desc = False
        self._apply_filter()

    def reload_data(self) -> None:
        self._apply_read_only_state()
        self._rows_cache.clear()
        db_path = self.get_db_path()
        if not db_path or not db_path.exists():
            self._apply_filter()
            self.on_status("Keine data.db verbunden.")
            return

        ro = bool(self.get_read_only())
        try:
            cols = _ensure_kunden_schema(db_path, read_only=ro)
            conn = _open_db(db_path, read_only=True)
            try:
                def expr(name: str, fallback: str = "''") -> str:
                    return name if name in cols else fallback

                sql = f"""
                    SELECT
                        id,
                        {expr("extern_key")} AS extern_key,
                        {expr("firma")} AS firma,
                        {expr("person")} AS person,
                        {expr("abteilung")} AS abteilung,
                        {expr("strasse")} AS strasse,
                        {expr("plz")} AS plz,
                        {expr("ort")} AS ort,
                        {expr("region")} AS region,
                        {expr("telefon")} AS telefon,
                        {expr("mail")} AS mail,
                        {expr("klasse_code", "1")} AS klasse_code,
                        {expr("kategorie")} AS kategorie,
                        {expr("sendung_aktiv", "1")} AS sendung_aktiv,
                        {expr("alter_preis", "0")} AS alter_preis,
                        {expr("steigerung_prozent", "0")} AS steigerung_prozent,
                        {expr("neuer_preis", "0")} AS neuer_preis,
                        {expr("differenz", "0")} AS differenz,
                        {expr("hinweis")} AS hinweis
                    FROM kunden
                """
                rows = [dict(r) for r in conn.execute(sql).fetchall()]
            finally:
                conn.close()
            self._rows_cache = rows
            self._apply_filter()
            self.on_status(f"Stammdaten geladen: {len(rows)} Kunden.")
        except Exception as exc:
            write_log("ERROR", f"Stammdaten konnten nicht geladen werden: {exc}")
            self._apply_filter()
            self.on_status(f"Fehler beim Laden: {exc}")

    @staticmethod
    def _fmt_num(val: Any) -> str:
        try:
            return f"{float(val):.2f}"
        except (TypeError, ValueError):
            return "0.00"

    def _apply_filter(self) -> None:
        self._filter_after_id = None
        self.tree.delete(*self.tree.get_children())
        needle = (self.v_filter.get() or "").strip().lower()

        filtered = []
        for r in self._rows_cache:
            if needle:
                hay = " ".join(
                    str(r.get(k) or "")
                    for k in ("id", "firma", "person", "plz", "ort", "klasse_code", "mail", "hinweis")
                ).lower()
                if needle not in hay:
                    continue
            filtered.append(r)

        num_cols = {"id", "alter_preis", "steigerung", "neuer_preis", "differenz"}
        col_map = {
            "id": "id",
            "firma": "firma",
            "person": "person",
            "plz": "plz",
            "ort": "ort",
            "klasse": "klasse_code",
            "aktiv": "sendung_aktiv",
            "alter_preis": "alter_preis",
            "steigerung": "steigerung_prozent",
            "neuer_preis": "neuer_preis",
            "differenz": "differenz",
            "mail": "mail",
        }
        key_name = col_map.get(self._sort_col, "firma")
        if self._sort_col == "person":
            filtered.sort(key=_contact_sort_key, reverse=self._sort_desc)
        elif self._sort_col in num_cols:
            filtered.sort(key=lambda x: float(x.get(key_name) or 0.0), reverse=self._sort_desc)
        else:
            filtered.sort(key=lambda x: str(x.get(key_name) or "").lower(), reverse=self._sort_desc)

        for r in filtered:
            kid = int(r.get("id") or 0)
            self.tree.insert(
                "",
                tk.END,
                iid=str(kid),
                values=(
                    kid,
                    r.get("firma") or "",
                    r.get("person") or "",
                    r.get("plz") or "",
                    r.get("ort") or "",
                    r.get("klasse_code") if r.get("klasse_code") is not None else "",
                    "Ja" if int(r.get("sendung_aktiv") or 0) else "Nein",
                    self._fmt_num(r.get("alter_preis")),
                    self._fmt_num(r.get("steigerung_prozent")),
                    self._fmt_num(r.get("neuer_preis")),
                    self._fmt_num(r.get("differenz")),
                    r.get("mail") or "",
                ),
            )

    def _selected_row(self) -> Optional[dict[str, Any]]:
        sel = self.tree.selection()
        if not sel:
            return None
        try:
            kid = int(sel[0])
        except ValueError:
            return None
        for r in self._rows_cache:
            if int(r.get("id") or 0) == kid:
                return r
        return None

    def _open_row_dialog(self, existing: Optional[dict[str, Any]]) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return

        dlg = tk.Toplevel(self)
        dlg.title("Kunde bearbeiten" if existing else "Neuer Kunde")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("540x520")

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        fields = [
            ("extern_key", "Extern-Key", existing.get("extern_key") if existing else ""),
            ("firma", "Firma", existing.get("firma") if existing else ""),
            ("person", "Ansprechpartner", existing.get("person") if existing else ""),
            ("abteilung", "Abteilung", existing.get("abteilung") if existing else ""),
            ("strasse", "Straße", existing.get("strasse") if existing else ""),
            ("plz", "PLZ", existing.get("plz") if existing else ""),
            ("ort", "Ort", existing.get("ort") if existing else ""),
            ("region", "Region", existing.get("region") if existing else ""),
            ("telefon", "Telefon", existing.get("telefon") if existing else ""),
            ("mail", "E-Mail", existing.get("mail") if existing else ""),
            ("klasse_code", "Klasse (1-5)", existing.get("klasse_code") if existing else "1"),
            ("kategorie", "Kategorie", existing.get("kategorie") if existing else ""),
            ("alter_preis", "Alter Preis (€)", self._fmt_num(existing.get("alter_preis")) if existing else "0.00"),
            ("neuer_preis", "Neuer Preis (€)", self._fmt_num(existing.get("neuer_preis")) if existing else "0.00"),
            ("hinweis", "Hinweis", existing.get("hinweis") if existing else ""),
        ]
        vars_map: dict[str, tk.StringVar] = {}
        for idx, (col, lbl, val) in enumerate(fields):
            ttk.Label(frm, text=lbl).grid(row=idx, column=0, sticky=tk.W, pady=3, padx=(0, 8))
            v = tk.StringVar(value="" if val is None else str(val))
            vars_map[col] = v
            ttk.Entry(frm, textvariable=v).grid(row=idx, column=1, sticky="ew", pady=3)

        v_aktiv = tk.BooleanVar(value=bool(existing.get("sendung_aktiv", 1)) if existing else True)
        ttk.Checkbutton(frm, text="Sendung aktiv", variable=v_aktiv).grid(
            row=len(fields), column=1, sticky=tk.W, pady=(6, 0)
        )

        def save() -> None:
            def _flt(key: str) -> float:
                raw = vars_map[key].get().strip().replace(",", ".")
                try:
                    return float(raw)
                except ValueError:
                    return 0.0

            alt = _flt("alter_preis")
            neu = _flt("neuer_preis")
            diff = neu - alt
            pct = ((neu - alt) / alt * 100.0) if abs(alt) > 1e-9 else 0.0
            try:
                klasse_val = int(vars_map["klasse_code"].get().strip() or "1")
            except ValueError:
                klasse_val = 1

            conn = _open_db(db_path, read_only=False)
            try:
                with conn:
                    if existing:
                        conn.execute(
                            """
                            UPDATE kunden SET
                                extern_key=?, firma=?, person=?, abteilung=?, strasse=?,
                                plz=?, ort=?, region=?, telefon=?, mail=?, klasse_code=?,
                                kategorie=?, sendung_aktiv=?, alter_preis=?, steigerung_prozent=?,
                                neuer_preis=?, differenz=?, hinweis=?
                            WHERE id=?
                            """,
                            (
                                vars_map["extern_key"].get().strip(),
                                vars_map["firma"].get().strip(),
                                vars_map["person"].get().strip(),
                                vars_map["abteilung"].get().strip(),
                                vars_map["strasse"].get().strip(),
                                vars_map["plz"].get().strip(),
                                vars_map["ort"].get().strip(),
                                vars_map["region"].get().strip(),
                                vars_map["telefon"].get().strip(),
                                vars_map["mail"].get().strip(),
                                klasse_val,
                                vars_map["kategorie"].get().strip(),
                                1 if v_aktiv.get() else 0,
                                alt,
                                pct,
                                neu,
                                diff,
                                vars_map["hinweis"].get().strip(),
                                int(existing["id"]),
                            ),
                        )
                    else:
                        conn.execute(
                            """
                            INSERT INTO kunden(
                                extern_key, firma, person, abteilung, strasse,
                                plz, ort, region, telefon, mail, klasse_code,
                                kategorie, sendung_aktiv, alter_preis, steigerung_prozent,
                                neuer_preis, differenz, hinweis
                            ) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                            """,
                            (
                                vars_map["extern_key"].get().strip(),
                                vars_map["firma"].get().strip(),
                                vars_map["person"].get().strip(),
                                vars_map["abteilung"].get().strip(),
                                vars_map["strasse"].get().strip(),
                                vars_map["plz"].get().strip(),
                                vars_map["ort"].get().strip(),
                                vars_map["region"].get().strip(),
                                vars_map["telefon"].get().strip(),
                                vars_map["mail"].get().strip(),
                                klasse_val,
                                vars_map["kategorie"].get().strip(),
                                1 if v_aktiv.get() else 0,
                                alt,
                                pct,
                                neu,
                                diff,
                                vars_map["hinweis"].get().strip(),
                            ),
                        )
            finally:
                conn.close()
            dlg.destroy()
            self.reload_data()

        btns = ttk.Frame(dlg, padding=(12, 0, 12, 12))
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="Abbrechen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="Speichern", command=save).pack(side=tk.RIGHT)

    def _add_row(self) -> None:
        self._open_row_dialog(None)

    def _edit_selected_row(self) -> None:
        row = self._selected_row()
        if not row:
            messagebox.showinfo("Hinweis", "Bitte zuerst einen Kunden auswählen.", parent=self)
            return
        self._open_row_dialog(row)

    def _delete_row(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return
        row = self._selected_row()
        if not row:
            messagebox.showinfo("Hinweis", "Bitte zuerst einen Kunden auswählen.", parent=self)
            return
        kid = int(row["id"])
        label = row.get("firma") or row.get("person") or f"ID {kid}"
        if not messagebox.askyesno("Löschen", f"Kunde „{label}“ wirklich löschen?", parent=self):
            return
        conn = _open_db(db_path, read_only=False)
        try:
            with conn:
                conn.execute("PRAGMA foreign_keys = ON")
                for tbl in ("kunden_preise", "contact_groups"):
                    has_tbl = conn.execute(
                        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (tbl,)
                    ).fetchone()
                    if has_tbl:
                        conn.execute(f"DELETE FROM {tbl} WHERE contact_id=?", (kid,)) if tbl == "contact_groups" else None
                try:
                    conn.execute("DELETE FROM kunden_preise WHERE kunde_id=?", (kid,))
                except sqlite3.OperationalError:
                    pass
                conn.execute("DELETE FROM kunden WHERE id=?", (kid,))
        finally:
            conn.close()
        self.reload_data()

    def _clear_all_rows(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return
        if not messagebox.askyesno(
            "Daten leeren",
            "Alle Kunden und zugehörigen Preispositionen aus data.db löschen?",
            parent=self,
        ):
            return
        conn = _open_db(db_path, read_only=False)
        try:
            with conn:
                for tbl in ("kunden_preise", "contact_groups", "kunden"):
                    try:
                        conn.execute(f"DELETE FROM {tbl}")
                    except sqlite3.OperationalError:
                        pass
        finally:
            conn.close()
        self.reload_data()

    def _import_csv_excel(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return
        p = filedialog.askopenfilename(
            parent=self,
            title="Kunden importieren",
            filetypes=[("Tabellen", "*.csv *.xlsx *.xlsm"), ("Alle Dateien", "*.*")],
        )
        if not p:
            return
        recs = read_records(Path(p))
        if not recs:
            return
        conn = _open_db(db_path, read_only=False)
        try:
            with conn:
                for r in recs:
                    conn.execute(
                        """
                        INSERT INTO kunden(
                            extern_key, firma, person, abteilung, strasse,
                            plz, ort, region, telefon, mail, hinweis
                        ) VALUES(?,?,?,?,?,?,?,?,?,?,?)
                        """,
                        (
                            str(r.get("extern_key") or r.get("Extern-Key") or "").strip(),
                            str(r.get("Firma") or r.get("firma") or "").strip(),
                            str(r.get("Person") or r.get("person") or "").strip(),
                            str(r.get("Abteilung") or r.get("abteilung") or "").strip(),
                            str(r.get("Strasse") or r.get("strasse") or "").strip(),
                            str(r.get("PLZ") or r.get("plz") or "").strip(),
                            str(r.get("Ort") or r.get("ort") or "").strip(),
                            str(r.get("Region") or r.get("region") or "").strip(),
                            str(r.get("Telefon") or r.get("telefon") or "").strip(),
                            str(r.get("Mail") or r.get("mail") or "").strip(),
                            str(r.get("Hinweis") or r.get("hinweis") or "").strip(),
                        ),
                    )
        finally:
            conn.close()
        self.reload_data()
        messagebox.showinfo("Import fertig", f"{len(recs)} Datensätze importiert.", parent=self)

    def _export_csv(self) -> None:
        db_path = self.get_db_path()
        if not db_path or not db_path.exists():
            return
        p = filedialog.asksaveasfilename(
            parent=self,
            defaultextension=".csv",
            initialfile="stammdaten_export.csv",
            filetypes=[("CSV", "*.csv")],
        )
        if not p:
            return
        with open(p, "w", newline="", encoding="utf-8-sig") as fh:
            writer = csv.writer(fh, delimiter=";")
            cols = [
                "id",
                "extern_key",
                "firma",
                "person",
                "abteilung",
                "strasse",
                "plz",
                "ort",
                "region",
                "telefon",
                "mail",
                "klasse_code",
                "kategorie",
                "sendung_aktiv",
                "alter_preis",
                "steigerung_prozent",
                "neuer_preis",
                "differenz",
                "hinweis",
            ]
            writer.writerow(cols)
            for r in self._rows_cache:
                writer.writerow([r.get(c, "") for c in cols])
        self.on_status(f"Exportiert nach {Path(p).name}")

    def _open_classes_dialog(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return
        init_data_db(db_path)
        dlg = tk.Toplevel(self)
        dlg.title("Preis-Klassen (data.db)")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("460x320")

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        tree = ttk.Treeview(frm, columns=("code", "name", "pct"), show="headings", height=8)
        tree.heading("code", text="Code")
        tree.heading("name", text="Bezeichnung")
        tree.heading("pct", text="Faktor %")
        tree.pack(fill=tk.BOTH, expand=True)

        conn = _open_db(db_path, read_only=True)
        try:
            for r in conn.execute("SELECT code, name, factor_pct FROM qualitaets_stufen ORDER BY code").fetchall():
                tree.insert("", tk.END, values=(r["code"], r["name"], r["factor_pct"]))
        finally:
            conn.close()

        ttk.Button(dlg, text="Schließen", command=dlg.destroy).pack(pady=8)

    def _open_groups_dialog(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return
        init_data_db(db_path)
        name = simpledialog.askstring("Neue Gruppe", "Gruppenname eingeben:", parent=self)
        if not name or not name.strip():
            return
        conn = _open_db(db_path, read_only=False)
        try:
            with conn:
                conn.execute("INSERT OR IGNORE INTO groups(name) VALUES(?)", (name.strip(),))
        finally:
            conn.close()
        if self.on_groups_changed:
            self.on_groups_changed()

    def _open_precalc_dialog(self) -> None:
        db_path = self._ensure_write_allowed()
        if not db_path:
            return

        def _on_positions_for_doc(kunde_id: int, items: list[CustomerPriceItem]) -> None:
            puffer = self.get_versand_puffer() if self.get_versand_puffer else None
            if puffer is not None:
                merged = dict(getattr(puffer, "price_change_customers", {}))
                merged[int(kunde_id)] = list(items)
                puffer.set_price_change_batch(merged)
                if self.on_versand_puffer_changed:
                    self.on_versand_puffer_changed()

        def _on_done() -> None:
            self.reload_data()
            if self.on_versand_puffer_changed:
                self.on_versand_puffer_changed()

        PriceRecalcDialog(
            self,
            db_path=db_path,
            on_completed=_on_done,
            on_positions_for_doc=_on_positions_for_doc,
        )
