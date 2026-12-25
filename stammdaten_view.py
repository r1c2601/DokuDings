from __future__ import annotations

import csv
import sqlite3
import tkinter as tkfrom __future__ import annotations

import csv
import sqlite3
import tkinter as tk
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable, Optional

from db_core import connect_sqlite
from price_calc_engine import (
    CALC_EUR_QUANT,
    CustomerPriceItem,
    DiscountGroup,
    EUR_QUANT,
    PCT_QUANT,
    ensure_price_schema,
    load_customer_discount_groups,
    load_discount_groups,
    save_customer_discount_groups,
    to_decimal,
)
from ui_theme import FlatScrollbar, PALETTE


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
        self._suppress_next_click: bool = False

        for col in columns:
            self.tree.heading(
                col,
                text=f"{headers[col]} ▾",
                command=lambda c=col: self._on_heading_command(c),
            )

    def suppress_next_click(self) -> None:
        self._suppress_next_click = True

    def _on_heading_command(self, col: str) -> None:
        if self._suppress_next_click:
            self._suppress_next_click = False
            return
        self.open_menu(col)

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
        top.configure(bg=PALETTE["bg_app"])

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
        ttk.Button(btns, text="OK", style="Primary.TButton", command=apply).pack(side=tk.RIGHT)
        ent.bind("<Return>", lambda _e: apply())


class _ContactEditorDialog(tk.Toplevel):
    """Kontakt-Editor inkl. Rabattgruppen-Checkboxen und transparenter Rabatt-Tabelle."""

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
        self._discount_groups: list[DiscountGroup] = []
        self._discount_vars: dict[int, tk.BooleanVar] = {}

        self.title("Kontakt bearbeiten" if kunde_id is not None else "Neuer Kontakt")
        self.transient(parent)
        self.resizable(False, False)
        self.configure(bg=PALETTE["bg_app"])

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
        self.v_summary = tk.StringVar(value="Effektiv gesamt: 0,00 % · Skonto: 0,00 % (Zahlungsbedingung)")

        self._load_existing()
        self._build_ui()
        self._refresh_discount_table()
        self.grab_set()

    def _connect(self, read_only: bool = False) -> sqlite3.Connection:
        return connect_sqlite(self.db_path, read_only=read_only)

    def _load_existing(self) -> None:
        conn = self._connect(read_only=False)
        try:
            with conn:
                ensure_price_schema(conn)
            cols_info = conn.execute("PRAGMA table_info(kunden)").fetchall()
            self._columns = {str(r["name"]) for r in cols_info}

            self._discount_groups = load_discount_groups(self.db_path, only_active=True)
            selected_ids: set[int] = set()
            if self.kunde_id is not None:
                selected_ids = {
                    int(dg.id)
                    for dg in load_customer_discount_groups(self.db_path, self.kunde_id)
                    if dg.id is not None
                }

            for dg in self._discount_groups:
                if dg.id is not None:
                    self._discount_vars[int(dg.id)] = tk.BooleanVar(value=(int(dg.id) in selected_ids))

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
            mail_val = row["email"] if "email" in keys else (row["mail"] if "mail" in keys else "")
            self.v_email.set(str(mail_val or ""))
            if "sendung_aktiv" in keys:
                self.v_aktiv.set(bool(int(row["sendung_aktiv"] or 0)))
        finally:
            conn.close()

    def _build_ui(self) -> None:
        frm = ttk.Frame(self, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)

        contact_box = ttk.LabelFrame(frm, text="Kontaktdaten", padding=8)
        contact_box.grid(row=0, column=0, sticky="ew", pady=(0, 8))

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
            ttk.Label(contact_box, text=label).grid(row=idx, column=0, sticky=tk.W, pady=2, padx=(0, 8))
            ttk.Entry(contact_box, textvariable=var, width=42).grid(row=idx, column=1, sticky=tk.EW, pady=2)

        chk_row = len(fields)
        ttk.Checkbutton(contact_box, text="Aktiv für Versand / Serienbrief", variable=self.v_aktiv).grid(
            row=chk_row, column=1, sticky=tk.W, pady=(6, 2)
        )

        disc_box = ttk.LabelFrame(frm, text="Rabattgruppen & Skonto (transparente Wirkung auf 100,00 €)", padding=8)
        disc_box.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        disc_box.columnconfigure(0, weight=1)

        chk_wrap = ttk.Frame(disc_box)
        chk_wrap.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        if not self._discount_groups:
            ttk.Label(chk_wrap, text="Keine aktiven Rabattgruppen angelegt (0 %).", style="Muted.TLabel").pack(
                anchor=tk.W
            )
        else:
            for idx, dg in enumerate(self._discount_groups):
                if dg.id is None:
                    continue
                var = self._discount_vars[int(dg.id)]
                pct_txt = f"{to_decimal(dg.prozent).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)} %"
                typ_tag = "Skonto" if dg.typ.upper() == "SKONTO" else "Rabatt"
                lbl = f"{dg.name} ({typ_tag}, {pct_txt})"
                cb = ttk.Checkbutton(chk_wrap, text=lbl, variable=var, command=self._refresh_discount_table)
                cb.grid(row=idx // 2, column=idx % 2, sticky=tk.W, padx=(0, 12), pady=2)

        disc_wrap = ttk.Frame(disc_box)
        disc_wrap.grid(row=1, column=0, sticky="ew")
        disc_wrap.columnconfigure(0, weight=1)

        cols = ("order", "name", "type", "rate", "effect")
        self.disc_tree = ttk.Treeview(disc_wrap, columns=cols, show="headings", height=4)
        self.disc_tree.heading("order", text="Reihenfolge")
        self.disc_tree.heading("name", text="Bezeichnung")
        self.disc_tree.heading("type", text="Art")
        self.disc_tree.heading("rate", text="Satz")
        self.disc_tree.heading("effect", text="Zwischensumme (100 €)")

        self.disc_tree.column("order", width=78, anchor=tk.CENTER, stretch=False)
        self.disc_tree.column("name", width=170, anchor=tk.W, stretch=True)
        self.disc_tree.column("type", width=75, anchor=tk.CENTER, stretch=False)
        self.disc_tree.column("rate", width=75, anchor=tk.E, stretch=False)
        self.disc_tree.column("effect", width=125, anchor=tk.E, stretch=False)
        self.disc_tree.grid(row=0, column=0, sticky="ew")

        disc_sb = FlatScrollbar(disc_wrap, orient="vertical", command=self.disc_tree.yview)
        self.disc_tree.configure(yscrollcommand=disc_sb.set)
        disc_sb.grid(row=0, column=1, sticky="ns")

        ttk.Label(disc_box, textvariable=self.v_summary, font=("Segoe UI", 9, "bold")).grid(
            row=2, column=0, sticky=tk.W, pady=(6, 0)
        )

        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, sticky=tk.E, pady=(4, 0))
        ttk.Button(btns, text="Abbrechen", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="Speichern", style="Primary.TButton", command=self._save).pack(side=tk.RIGHT)

    def _refresh_discount_table(self) -> None:
        if not hasattr(self, "disc_tree"):
            return
        self.disc_tree.delete(*self.disc_tree.get_children())

        selected = [
            dg
            for dg in self._discount_groups
            if dg.id is not None and self._discount_vars.get(int(dg.id), tk.BooleanVar(value=False)).get()
        ]
        selected.sort(key=lambda d: (0 if d.typ.upper() == "RABATT" else 1, d.reihenfolge, d.name))

        running_net = Decimal("100.0000")
        discount_factor = Decimal("1")
        skonto_pct = Decimal("0.00")

        for dg in selected:
            pct = to_decimal(dg.prozent).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
            typ = dg.typ.upper()
            if typ == "SKONTO":
                skonto_pct = (skonto_pct + pct).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
                skonto_net = (running_net * (Decimal("1") - (pct / Decimal("100")))).quantize(
                    EUR_QUANT, rounding=ROUND_HALF_UP
                )
                effect_txt = f"{skonto_net} € (Bedingung)"
            else:
                step = Decimal("1") - (pct / Decimal("100"))
                discount_factor *= step
                running_net = (running_net * step).quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)
                effect_txt = f"{running_net.quantize(EUR_QUANT, rounding=ROUND_HALF_UP)} €"

            self.disc_tree.insert(
                "",
                tk.END,
                values=(
                    str(dg.reihenfolge),
                    dg.name,
                    "Skonto" if typ == "SKONTO" else "Rabatt",
                    f"-{pct} %",
                    effect_txt,
                ),
            )

        eff_pct = (
            ((Decimal("1") - discount_factor) * Decimal("100")).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
            if discount_factor != Decimal("1")
            else Decimal("0.00")
        )
        net_disp = running_net.quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
        self.v_summary.set(
            f"Effektiv gesamt: -{eff_pct} % (Netto: {net_disp} €) · Skonto: -{skonto_pct} % (Zahlungsbedingung)"
        )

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
            "mail": self.v_email.get().strip(),
            "sendung_aktiv": 1 if self.v_aktiv.get() else 0,
        }
        for col, val in mapping.items():
            if col in self._columns:
                payload[col] = val

        selected_ids = [
            int(dg.id)
            for dg in self._discount_groups
            if dg.id is not None and self._discount_vars.get(int(dg.id), tk.BooleanVar(value=False)).get()
        ]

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

        try:
            save_customer_discount_groups(self.db_path, saved_id, selected_ids)
        except Exception as exc:
            messagebox.showerror(
                "Rabattgruppen-Fehler",
                f"Kontakt gespeichert, aber Rabattgruppen konnten nicht aktualisiert werden:\n{exc}",
                parent=self,
            )
            return

        if self.on_saved:
            self.on_saved(saved_id)
        self.destroy()


class StammdatenView(ttk.Frame):
    """Kontaktverwaltung (Stammdaten) mit Kopf-Filtern, Editor, Gruppen-Dialog und klappbarem Detail-Panel."""

    COLUMNS = ["kundennummer", "firma", "nachname", "vorname"]
    HEADERS = {
        "kundennummer": "Kundennummer",
        "firma": "Firma",
        "nachname": "Nachname",
        "vorname": "Vorname",
    }
    WIDTHS = {
        "kundennummer": 130,
        "firma": 300,
        "nachname": 160,
        "vorname": 120,
    }
    MINWIDTHS = {
        "kundennummer": 55,
        "firma": 80,
        "nachname": 55,
        "vorname": 55,
    }

    def __init__(
        self,
        parent: tk.Misc,
        db_path: Optional[Path] = None,
        get_db_path: Optional[Callable[[], Optional[Path]]] = None,
        on_data_changed: Optional[Callable[[], None]] = None,
        on_positions_for_doc: Optional[Callable[[int, list[CustomerPriceItem]], None]] = None,
        on_status: Optional[Callable[[str], None]] = None,
        get_read_only: Optional[Callable[[], bool]] = None,
        on_groups_changed: Optional[Callable[[], None]] = None,
        get_versand_puffer: Optional[Callable[[], Any]] = None,
        on_versand_puffer_changed: Optional[Callable[[], None]] = None,
        **kwargs,
    ) -> None:
        super().__init__(parent, padding=6)
        self._static_db_path = Path(db_path) if db_path is not None else None
        self._get_db_path = get_db_path
        self.on_data_changed = on_data_changed or kwargs.get("on_changed")
        self.on_positions_for_doc = on_positions_for_doc
        self.on_status = on_status
        self._get_read_only = get_read_only
        self.on_groups_changed = on_groups_changed
        self._get_versand_puffer = get_versand_puffer
        self.on_versand_puffer_changed = on_versand_puffer_changed
        self.read_only = bool(get_read_only()) if callable(get_read_only) else False

        self.all_rows: list[dict[str, str]] = []
        self.details_by_id: dict[int, dict[str, str]] = {}
        self.filtered_rows: list[dict[str, str]] = []
        self._write_widgets: list[tk.Widget] = []
        self._manual_col_widths: dict[str, int] = {}
        self._drag_col: Optional[str] = None
        self._drag_start_x: int = 0
        self._drag_start_w: int = 0
        self._detail_visible: bool = True

        self._ensure_schema_safe()
        self._build_ui()
        self.reload()

    @property
    def db_path(self) -> Path:
        if callable(self._get_db_path):
            p = self._get_db_path()
            if p is not None:
                return Path(p)
        if self._static_db_path is not None:
            return self._static_db_path
        raise ValueError("Kein Datenbankpfad (db_path oder get_db_path) übergeben.")

    def _has_db(self) -> bool:
        try:
            p = self.db_path
            return bool(p and p.exists())
        except Exception:
            return False

    def set_db_path(self, db_path: Path) -> None:
        self._static_db_path = Path(db_path)
        self._get_db_path = None
        self.reload()

    def _emit_status(self, msg: str) -> None:
        self.status_var.set(msg)
        if callable(self.on_status):
            self.on_status(msg)

    def _connect(self, read_only: bool = False) -> sqlite3.Connection:
        return connect_sqlite(self.db_path, read_only=read_only)

    def _ensure_schema_safe(self) -> None:
        if not self._has_db():
            return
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

        btn_neu = ttk.Button(toolbar, text="Neu", style="Primary.TButton", command=self._new_contact)
        btn_neu.pack(side=tk.LEFT, padx=(0, 4))
        self._register_write(btn_neu)

        btn_edit = ttk.Button(toolbar, text="Bearbeiten", command=self._edit_selected)
        btn_edit.pack(side=tk.LEFT, padx=(0, 4))
        self._register_write(btn_edit)

        btn_del = ttk.Button(toolbar, text="Löschen", style="Danger.TButton", command=self._delete_selected)
        btn_del.pack(side=tk.LEFT, padx=(0, 8))
        self._register_write(btn_del)

        data_btn = ttk.Menubutton(toolbar, text="Daten")
        data_menu = tk.Menu(data_btn, tearoff=False)
        data_menu.add_command(label="Neu laden", command=self.reload)
        data_menu.add_command(label="Gruppen verwalten…", command=self._open_groups_dialog)
        data_menu.add_separator()
        data_menu.add_command(label="CSV exportieren…", command=self._export_csv)
        data_btn["menu"] = data_menu
        data_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_toggle_detail = ttk.Button(toolbar, text="Details ausblenden", command=self._toggle_detail_panel)
        self.btn_toggle_detail.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_reset_filters = ttk.Button(toolbar, text="Filter zurücksetzen")
        self.btn_reset_filters.pack(side=tk.RIGHT)

        self.paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        self.paned.grid(row=1, column=0, sticky="nsew")

        table_wrap = ttk.Frame(self.paned)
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
                stretch=False,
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
        self.tree.bind("<<TreeviewSelect>>", lambda _e: self._refresh_detail_panel())
        self.tree.bind("<Double-1>", lambda _e: self._edit_selected())
        self.tree.bind("<ButtonPress-1>", self._on_tree_press, add="+")
        self.tree.bind("<B1-Motion>", self._on_tree_drag, add="+")
        self.tree.bind("<ButtonRelease-1>", self._on_tree_release, add="+")

        ysb = FlatScrollbar(table_wrap, orient="vertical", command=self.tree.yview)
        xsb = FlatScrollbar(table_wrap, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")

        self.detail_panel = ttk.Frame(self.paned, padding=(8, 0, 0, 0), width=310)
        self.detail_panel.columnconfigure(0, weight=1)
        self._build_detail_panel(self.detail_panel)

        self.paned.add(table_wrap, weight=3)
        self.paned.add(self.detail_panel, weight=1)

        self.status_var = tk.StringVar(value="Bereit.")
        ttk.Label(self, textvariable=self.status_var, style="Muted.TLabel").grid(
            row=2, column=0, sticky="w", pady=(4, 0)
        )

    def _build_detail_panel(self, parent: ttk.Frame) -> None:
        hdr = ttk.Frame(parent)
        hdr.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        hdr.columnconfigure(0, weight=1)
        ttk.Label(hdr, text="Kontakt & Kundentyp", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Button(hdr, text="×", width=3, command=self._toggle_detail_panel).grid(row=0, column=1, sticky="e")

        contact_box = ttk.LabelFrame(parent, text="Kontaktdaten", padding=8)
        contact_box.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        contact_box.columnconfigure(1, weight=1)

        self._detail_vars: dict[str, tk.StringVar] = {
            "firma": tk.StringVar(value="–"),
            "person": tk.StringVar(value="–"),
            "adresse": tk.StringVar(value="–"),
            "telefon": tk.StringVar(value="–"),
            "fax": tk.StringVar(value="–"),
            "email": tk.StringVar(value="–"),
            "versand": tk.StringVar(value="–"),
            "typ": tk.StringVar(value="–"),
            "kategorie": tk.StringVar(value="–"),
            "region": tk.StringVar(value="–"),
            "hinweis": tk.StringVar(value="–"),
            "rabatte_info": tk.StringVar(value="–"),
            "preise_info": tk.StringVar(value="–"),
            "historie_info": tk.StringVar(value="–"),
        }

        contact_rows = [
            ("Firma:", "firma"),
            ("Person:", "person"),
            ("Adresse:", "adresse"),
            ("Telefon:", "telefon"),
            ("Fax:", "fax"),
            ("E-Mail:", "email"),
            ("Versand:", "versand"),
        ]
        for idx, (lbl, key) in enumerate(contact_rows):
            ttk.Label(contact_box, text=lbl, style="Muted.TLabel").grid(row=idx, column=0, sticky="nw", pady=1, padx=(0, 6))
            ttk.Label(contact_box, textvariable=self._detail_vars[key], wraplength=210, justify=tk.LEFT).grid(
                row=idx, column=1, sticky="w", pady=1
            )

        type_box = ttk.LabelFrame(parent, text="Kundentyp & Einordnung", padding=8)
        type_box.grid(row=2, column=0, sticky="ew", pady=(0, 8))
        type_box.columnconfigure(1, weight=1)

        type_rows = [
            ("Klasse / Typ:", "typ"),
            ("Kategorie:", "kategorie"),
            ("Region:", "region"),
            ("Hinweis:", "hinweis"),
        ]
        for idx, (lbl, key) in enumerate(type_rows):
            ttk.Label(type_box, text=lbl, style="Muted.TLabel").grid(row=idx, column=0, sticky="nw", pady=1, padx=(0, 6))
            ttk.Label(type_box, textvariable=self._detail_vars[key], wraplength=210, justify=tk.LEFT).grid(
                row=idx, column=1, sticky="w", pady=1
            )

        meta_box = ttk.LabelFrame(parent, text="Rabatte, Preise & Historie", padding=8)
        meta_box.grid(row=3, column=0, sticky="ew")
        meta_box.columnconfigure(1, weight=1)

        ttk.Label(meta_box, text="Rabatte:", style="Muted.TLabel").grid(row=0, column=0, sticky="nw", pady=1, padx=(0, 6))
        ttk.Label(meta_box, textvariable=self._detail_vars["rabatte_info"], wraplength=210, justify=tk.LEFT).grid(
            row=0, column=1, sticky="w", pady=1
        )
        ttk.Label(meta_box, text="Positionen:", style="Muted.TLabel").grid(row=1, column=0, sticky="nw", pady=1, padx=(0, 6))
        ttk.Label(meta_box, textvariable=self._detail_vars["preise_info"], wraplength=210, justify=tk.LEFT).grid(
            row=1, column=1, sticky="w", pady=1
        )
        ttk.Label(meta_box, text="Letzte Buchung:", style="Muted.TLabel").grid(row=2, column=0, sticky="nw", pady=1, padx=(0, 6))
        ttk.Label(meta_box, textvariable=self._detail_vars["historie_info"], wraplength=210, justify=tk.LEFT).grid(
            row=2, column=1, sticky="w", pady=1
        )

    def _toggle_detail_panel(self) -> None:
        if self._detail_visible:
            self.paned.forget(self.detail_panel)
            self._detail_visible = False
            self.btn_toggle_detail.configure(text="Details einblenden")
        else:
            self.paned.add(self.detail_panel, weight=1)
            self._detail_visible = True
            self.btn_toggle_detail.configure(text="Details ausblenden")
            self._refresh_detail_panel()

    def _load_price_history_badge(self, conn: sqlite3.Connection, kid: int) -> tuple[str, str, str]:
        rabatte_txt = "keine (0 %)"
        pos_txt = "nicht erfasst"
        hist_txt = "keine Buchung"
        try:
            groups = load_customer_discount_groups(self.db_path, kid)
            if groups:
                rabatte_txt = ", ".join(f"{g.name} (-{g.prozent} %)" for g in groups)
        except Exception:
            pass
        try:
            tbls = {
                str(r["name"])
                for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
            }
            if "kunden_preise" in tbls:
                row = conn.execute(
                    "SELECT COUNT(*) AS cnt FROM kunden_preise WHERE kunde_id=?",
                    (kid,),
                ).fetchone()
                cnt = int(row["cnt"] or 0) if row else 0
                pos_txt = f"{cnt} Position(en)" if cnt > 0 else "0 Positionen"
            if "preis_historie" in tbls:
                h_cols = {str(r["name"]) for r in conn.execute("PRAGMA table_info(preis_historie)").fetchall()}
                order_col = "id DESC" if "id" in h_cols else "rowid DESC"
                h_row = conn.execute(
                    f"SELECT * FROM preis_historie WHERE kunde_id=? ORDER BY {order_col} LIMIT 1",
                    (kid,),
                ).fetchone()
                if h_row:
                    keys = set(h_row.keys())
                    jahr = str(h_row["jahr"] or "").strip() if "jahr" in keys else ""
                    quelle = str(h_row["quelle"] or "").strip() if "quelle" in keys else ""
                    parts = [p for p in (jahr, quelle) if p]
                    hist_txt = " · ".join(parts) if parts else "vorhanden"
        except Exception:
            pass
        return rabatte_txt, pos_txt, hist_txt

    def _refresh_detail_panel(self) -> None:
        if not self._detail_visible or not self._has_db():
            return
        kid = self._selected_id()
        if kid is None or kid not in self.details_by_id:
            for v in self._detail_vars.values():
                v.set("–")
            return

        d = self.details_by_id[kid]
        self._detail_vars["firma"].set(d.get("firma") or "–")
        self._detail_vars["person"].set(d.get("person") or "–")
        addr_line1 = d.get("strasse") or ""
        addr_line2 = " ".join(p for p in (d.get("plz"), d.get("ort")) if p)
        adresse = "\n".join(p for p in (addr_line1, addr_line2) if p) or "–"
        self._detail_vars["adresse"].set(adresse)
        self._detail_vars["telefon"].set(d.get("telefon") or "–")
        self._detail_vars["fax"].set(d.get("fax") or "–")
        self._detail_vars["email"].set(d.get("email") or "–")
        self._detail_vars["versand"].set("Aktiv" if d.get("aktiv") == "1" else "Inaktiv")

        klasse = d.get("klasse_code") or ""
        typ_label = f"Klasse {klasse}" if klasse else "Standard"
        self._detail_vars["typ"].set(typ_label)
        self._detail_vars["kategorie"].set(d.get("kategorie") or "–")
        self._detail_vars["region"].set(d.get("region") or "–")
        self._detail_vars["hinweis"].set(d.get("hinweis") or "–")

        conn = self._connect(read_only=True)
        try:
            rabatte_txt, pos_txt, hist_txt = self._load_price_history_badge(conn, kid)
        finally:
            conn.close()
        self._detail_vars["rabatte_info"].set(rabatte_txt)
        self._detail_vars["preise_info"].set(pos_txt)
        self._detail_vars["historie_info"].set(hist_txt)

    def _col_from_x(self, x: int) -> Optional[str]:
        col_id = self.tree.identify_column(x)
        if not col_id or not col_id.startswith("#"):
            return None
        try:
            idx = int(col_id[1:]) - 1
        except ValueError:
            return None
        if 0 <= idx < len(self.COLUMNS):
            return self.COLUMNS[idx]
        return None

    def _on_tree_press(self, event: tk.Event) -> None:
        if self.tree.identify_region(event.x, event.y) == "separator":
            col = self._col_from_x(event.x - 4) or self._col_from_x(event.x)
            if col:
                self._drag_col = col
                self._drag_start_x = event.x
                self._drag_start_w = int(self.tree.column(col, "width"))
                self.header_filter.suppress_next_click()
        else:
            self._drag_col = None

    def _on_tree_drag(self, event: tk.Event) -> None:
        if not self._drag_col:
            return
        delta = event.x - self._drag_start_x
        min_w = self.MINWIDTHS.get(self._drag_col, 50)
        new_w = max(min_w, self._drag_start_w + delta)
        self.tree.column(self._drag_col, width=new_w)
        self._manual_col_widths[self._drag_col] = new_w

    def _on_tree_release(self, _event: tk.Event) -> None:
        if self._drag_col:
            col = self._drag_col
            try:
                self._manual_col_widths[col] = int(self.tree.column(col, "width"))
            except (tk.TclError, ValueError):
                pass
            self._drag_col = None

    def reload(self, select_id: Optional[int] = None) -> None:
        if callable(self._get_read_only):
            self.set_read_only(bool(self._get_read_only()))
        if not self._has_db():
            self.all_rows = []
            self.details_by_id = {}
            self._apply_filters(select_id=select_id)
            return

        conn = self._connect(read_only=True)
        try:
            rows = conn.execute("SELECT * FROM kunden ORDER BY firma COLLATE NOCASE, id").fetchall()
        finally:
            conn.close()

        loaded: list[dict[str, str]] = []
        details: dict[int, dict[str, str]] = {}
        for r in rows:
            keys = set(r.keys())
            kid = int(r["id"])
            extern_key = str(r["extern_key"] or "").strip() if "extern_key" in keys else ""
            kundennummer = extern_key or str(kid)
            firma = str(r["firma"] or "").strip() if "firma" in keys else ""

            nachname = str(r["nachname"] or "").strip() if "nachname" in keys else ""
            vorname = str(r["vorname"] or "").strip() if "vorname" in keys else ""
            person_raw = str(r["person"] or "").strip() if "person" in keys else ""
            if not nachname and not vorname and person_raw:
                nachname, vorname = _split_person_name(person_raw)
            person_display = person_raw or " ".join(p for p in (vorname, nachname) if p)

            mail_val = r["email"] if "email" in keys else (r["mail"] if "mail" in keys else "")
            details[kid] = {
                "firma": firma,
                "person": person_display,
                "strasse": str(r["strasse"] or "").strip() if "strasse" in keys else "",
                "plz": str(r["plz"] or "").strip() if "plz" in keys else "",
                "ort": str(r["ort"] or "").strip() if "ort" in keys else "",
                "telefon": str(r["telefon"] or "").strip() if "telefon" in keys else "",
                "fax": str(r["fax"] or "").strip() if "fax" in keys else "",
                "email": str(mail_val or "").strip(),
                "aktiv": str(int(r["sendung_aktiv"] or 0)) if "sendung_aktiv" in keys else "1",
                "klasse_code": str(r["klasse_code"] or "").strip() if "klasse_code" in keys else "",
                "kategorie": str(r["kategorie"] or "").strip() if "kategorie" in keys else "",
                "region": str(r["region"] or "").strip() if "region" in keys else "",
                "hinweis": str(r["hinweis"] or "").strip() if "hinweis" in keys else "",
            }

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
        self.details_by_id = details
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
        self._emit_status(f"Angezeigt: {len(self.filtered_rows)} / {len(self.all_rows)} Kontakte")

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

        for col, width in self._manual_col_widths.items():
            try:
                self.tree.column(col, width=width)
            except tk.TclError:
                pass

        if target_iid and self.tree.exists(target_iid):
            self.tree.selection_set(target_iid)
            self.tree.see(target_iid)
        elif self.filtered_rows:
            self.tree.selection_set(self.filtered_rows[0]["id"])

        self._refresh_detail_panel()

    def _selected_id(self) -> Optional[int]:
        sel = self.tree.selection()
        if not sel:
            return None
        try:
            return int(sel[0])
        except ValueError:
            return None

    def _open_groups_dialog(self) -> None:
        if not self._has_db():
            messagebox.showinfo("Hinweis", "Keine data.db verbunden.", parent=self.winfo_toplevel())
            return

        dlg = tk.Toplevel(self.winfo_toplevel())
        dlg.title("Empfänger-Gruppen verwalten")
        dlg.transient(self.winfo_toplevel())
        dlg.geometry("620x380")
        dlg.configure(bg=PALETTE["bg_app"])

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)

        tree_wrap = ttk.Frame(frm)
        tree_wrap.pack(fill=tk.BOTH, expand=True)
        tree_wrap.columnconfigure(0, weight=1)
        tree_wrap.rowconfigure(0, weight=1)

        tree = ttk.Treeview(tree_wrap, columns=("id", "name", "desc"), show="headings", height=10)
        tree.heading("id", text="ID")
        tree.heading("name", text="Gruppenname")
        tree.heading("desc", text="Beschreibung")
        tree.column("id", width=55, anchor=tk.CENTER, stretch=False)
        tree.column("name", width=210, anchor=tk.W)
        tree.column("desc", width=310, anchor=tk.W)
        tree.grid(row=0, column=0, sticky="nsew")

        sb = FlatScrollbar(tree_wrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        sb.grid(row=0, column=1, sticky="ns")

        def reload_groups() -> None:
            tree.delete(*tree.get_children())
            conn = self._connect(read_only=True)
            try:
                rows = conn.execute("SELECT id, name, beschreibung FROM groups ORDER BY name COLLATE NOCASE").fetchall()
            finally:
                conn.close()
            for r in rows:
                tree.insert("", tk.END, iid=str(r["id"]), values=(r["id"], r["name"], r["beschreibung"] or ""))

        reload_groups()

        edit = ttk.Frame(frm, padding=(0, 8, 0, 0))
        edit.pack(fill=tk.X)
        v_name = tk.StringVar()
        v_desc = tk.StringVar()
        ttk.Entry(edit, textvariable=v_name, width=26).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Entry(edit, textvariable=v_desc, width=34).pack(side=tk.LEFT, padx=(0, 6))

        def on_sel(_e=None) -> None:
            sel = tree.selection()
            if not sel:
                return
            vals = tree.item(sel[0], "values")
            v_name.set(str(vals[1]))
            v_desc.set(str(vals[2]))

        tree.bind("<<TreeviewSelect>>", on_sel)

        def save_group() -> None:
            if self.read_only:
                messagebox.showwarning("Nur lesend", "data.db ist im Read-Only-Modus gesperrt.", parent=dlg)
                return
            name = v_name.get().strip()
            if not name:
                return
            conn = self._connect(read_only=False)
            try:
                with conn:
                    conn.execute(
                        """
                        INSERT INTO groups(name, beschreibung) VALUES(?, ?)
                        ON CONFLICT(name) DO UPDATE SET beschreibung=excluded.beschreibung
                        """,
                        (name, v_desc.get().strip()),
                    )
            finally:
                conn.close()
            reload_groups()
            if callable(self.on_groups_changed):
                self.on_groups_changed()

        def del_group() -> None:
            if self.read_only:
                messagebox.showwarning("Nur lesend", "data.db ist im Read-Only-Modus gesperrt.", parent=dlg)
                return
            sel = tree.selection()
            if not sel:
                return
            gid = int(sel[0])
            conn = self._connect(read_only=False)
            try:
                with conn:
                    conn.execute("DELETE FROM groups WHERE id=?", (gid,))
            finally:
                conn.close()
            v_name.set("")
            v_desc.set("")
            reload_groups()
            if callable(self.on_groups_changed):
                self.on_groups_changed()

        ttk.Button(edit, text="Speichern", style="Primary.TButton", command=save_group).pack(side=tk.RIGHT)
        ttk.Button(edit, text="Löschen", style="Danger.TButton", command=del_group).pack(side=tk.RIGHT, padx=(0, 4))
        ttk.Button(edit, text="Schließen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(0, 4))
        dlg.grab_set()

    def _new_contact(self) -> None:
        if self.read_only or not self._has_db():
            return
        _ContactEditorDialog(
            parent=self.winfo_toplevel(),
            db_path=self.db_path,
            kunde_id=None,
            on_saved=self._after_save,
        )

    def _edit_selected(self) -> None:
        if self.read_only or not self._has_db():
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
        if callable(self.on_versand_puffer_changed):
            self.on_versand_puffer_changed()

    def _delete_selected(self) -> None:
        if self.read_only or not self._has_db():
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
        if callable(self.on_versand_puffer_changed):
            self.on_versand_puffer_changed()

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
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Callable, Optional

from db_core import connect_sqlite
from price_calc_engine import (
    CALC_EUR_QUANT,
    CustomerPriceItem,
    DiscountGroup,
    EUR_QUANT,
    PCT_QUANT,
    ensure_price_schema,
    load_customer_discount_groups,
    load_discount_groups,
    save_customer_discount_groups,
    to_decimal,
)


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
        self._suppress_next_click: bool = False

        for col in columns:
            self.tree.heading(
                col,
                text=f"{headers[col]} ▾",
                command=lambda c=col: self._on_heading_command(c),
            )

    def suppress_next_click(self) -> None:
        self._suppress_next_click = True

    def _on_heading_command(self, col: str) -> None:
        if self._suppress_next_click:
            self._suppress_next_click = False
            return
        self.open_menu(col)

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
    """Kontakt-Editor inkl. Rabattgruppen-Checkboxen und transparenter Rabatt-Tabelle."""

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
        self._discount_groups: list[DiscountGroup] = []
        self._discount_vars: dict[int, tk.BooleanVar] = {}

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
        self.v_summary = tk.StringVar(value="Effektiv gesamt: 0,00 % · Skonto: 0,00 % (Zahlungsbedingung)")

        self._load_existing()
        self._build_ui()
        self._refresh_discount_table()
        self.grab_set()

    def _connect(self, read_only: bool = False) -> sqlite3.Connection:
        return connect_sqlite(self.db_path, read_only=read_only)

    def _load_existing(self) -> None:
        conn = self._connect(read_only=False)
        try:
            with conn:
                ensure_price_schema(conn)
            cols_info = conn.execute("PRAGMA table_info(kunden)").fetchall()
            self._columns = {str(r["name"]) for r in cols_info}

            self._discount_groups = load_discount_groups(self.db_path, only_active=True)
            selected_ids: set[int] = set()
            if self.kunde_id is not None:
                selected_ids = {
                    int(dg.id)
                    for dg in load_customer_discount_groups(self.db_path, self.kunde_id)
                    if dg.id is not None
                }

            for dg in self._discount_groups:
                if dg.id is not None:
                    self._discount_vars[int(dg.id)] = tk.BooleanVar(value=(int(dg.id) in selected_ids))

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
            mail_val = row["email"] if "email" in keys else (row["mail"] if "mail" in keys else "")
            self.v_email.set(str(mail_val or ""))
            if "sendung_aktiv" in keys:
                self.v_aktiv.set(bool(int(row["sendung_aktiv"] or 0)))
        finally:
            conn.close()

    def _build_ui(self) -> None:
        frm = ttk.Frame(self, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)

        contact_box = ttk.LabelFrame(frm, text="Kontaktdaten", padding=8)
        contact_box.grid(row=0, column=0, sticky="ew", pady=(0, 8))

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
            ttk.Label(contact_box, text=label).grid(row=idx, column=0, sticky=tk.W, pady=2, padx=(0, 8))
            ttk.Entry(contact_box, textvariable=var, width=42).grid(row=idx, column=1, sticky=tk.EW, pady=2)

        chk_row = len(fields)
        ttk.Checkbutton(contact_box, text="Aktiv für Versand / Serienbrief", variable=self.v_aktiv).grid(
            row=chk_row, column=1, sticky=tk.W, pady=(6, 2)
        )

        disc_box = ttk.LabelFrame(frm, text="Rabattgruppen & Skonto (transparente Wirkung auf 100,00 €)", padding=8)
        disc_box.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        disc_box.columnconfigure(0, weight=1)

        chk_wrap = ttk.Frame(disc_box)
        chk_wrap.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        if not self._discount_groups:
            ttk.Label(chk_wrap, text="Keine aktiven Rabattgruppen angelegt (0 %).", foreground="#64748b").pack(
                anchor=tk.W
            )
        else:
            for idx, dg in enumerate(self._discount_groups):
                if dg.id is None:
                    continue
                var = self._discount_vars[int(dg.id)]
                pct_txt = f"{to_decimal(dg.prozent).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)} %"
                typ_tag = "Skonto" if dg.typ.upper() == "SKONTO" else "Rabatt"
                lbl = f"{dg.name} ({typ_tag}, {pct_txt})"
                cb = ttk.Checkbutton(chk_wrap, text=lbl, variable=var, command=self._refresh_discount_table)
                cb.grid(row=idx // 2, column=idx % 2, sticky=tk.W, padx=(0, 12), pady=2)

        cols = ("order", "name", "type", "rate", "effect")
        self.disc_tree = ttk.Treeview(disc_box, columns=cols, show="headings", height=4)
        self.disc_tree.heading("order", text="Reihenfolge")
        self.disc_tree.heading("name", text="Bezeichnung")
        self.disc_tree.heading("type", text="Art")
        self.disc_tree.heading("rate", text="Satz")
        self.disc_tree.heading("effect", text="Zwischensumme (100 €)")

        self.disc_tree.column("order", width=78, anchor=tk.CENTER, stretch=False)
        self.disc_tree.column("name", width=170, anchor=tk.W, stretch=True)
        self.disc_tree.column("type", width=75, anchor=tk.CENTER, stretch=False)
        self.disc_tree.column("rate", width=75, anchor=tk.E, stretch=False)
        self.disc_tree.column("effect", width=125, anchor=tk.E, stretch=False)
        self.disc_tree.grid(row=1, column=0, sticky="ew")

        ttk.Label(disc_box, textvariable=self.v_summary, foreground="#1e293b", font=("Segoe UI", 9, "bold")).grid(
            row=2, column=0, sticky=tk.W, pady=(6, 0)
        )

        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, sticky=tk.E, pady=(4, 0))
        ttk.Button(btns, text="Abbrechen", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="Speichern", command=self._save).pack(side=tk.RIGHT)

    def _refresh_discount_table(self) -> None:
        if not hasattr(self, "disc_tree"):
            return
        self.disc_tree.delete(*self.disc_tree.get_children())

        selected = [
            dg
            for dg in self._discount_groups
            if dg.id is not None and self._discount_vars.get(int(dg.id), tk.BooleanVar(value=False)).get()
        ]
        selected.sort(key=lambda d: (0 if d.typ.upper() == "RABATT" else 1, d.reihenfolge, d.name))

        running_net = Decimal("100.0000")
        discount_factor = Decimal("1")
        skonto_pct = Decimal("0.00")

        for dg in selected:
            pct = to_decimal(dg.prozent).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
            typ = dg.typ.upper()
            if typ == "SKONTO":
                skonto_pct = (skonto_pct + pct).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
                skonto_net = (running_net * (Decimal("1") - (pct / Decimal("100")))).quantize(
                    EUR_QUANT, rounding=ROUND_HALF_UP
                )
                effect_txt = f"{skonto_net} € (Bedingung)"
            else:
                step = Decimal("1") - (pct / Decimal("100"))
                discount_factor *= step
                running_net = (running_net * step).quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)
                effect_txt = f"{running_net.quantize(EUR_QUANT, rounding=ROUND_HALF_UP)} €"

            self.disc_tree.insert(
                "",
                tk.END,
                values=(
                    str(dg.reihenfolge),
                    dg.name,
                    "Skonto" if typ == "SKONTO" else "Rabatt",
                    f"-{pct} %",
                    effect_txt,
                ),
            )

        eff_pct = (
            ((Decimal("1") - discount_factor) * Decimal("100")).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
            if discount_factor != Decimal("1")
            else Decimal("0.00")
        )
        net_disp = running_net.quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
        self.v_summary.set(
            f"Effektiv gesamt: -{eff_pct} % (Netto: {net_disp} €) · Skonto: -{skonto_pct} % (Zahlungsbedingung)"
        )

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
            "mail": self.v_email.get().strip(),
            "sendung_aktiv": 1 if self.v_aktiv.get() else 0,
        }
        for col, val in mapping.items():
            if col in self._columns:
                payload[col] = val

        selected_ids = [
            int(dg.id)
            for dg in self._discount_groups
            if dg.id is not None and self._discount_vars.get(int(dg.id), tk.BooleanVar(value=False)).get()
        ]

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

        try:
            save_customer_discount_groups(self.db_path, saved_id, selected_ids)
        except Exception as exc:
            messagebox.showerror(
                "Rabattgruppen-Fehler",
                f"Kontakt gespeichert, aber Rabattgruppen konnten nicht aktualisiert werden:\n{exc}",
                parent=self,
            )
            return

        if self.on_saved:
            self.on_saved(saved_id)
        self.destroy()


class StammdatenView(ttk.Frame):
    """Kontaktverwaltung (Stammdaten) mit Kopf-Filtern, Editor, Gruppen-Dialog und klappbarem Detail-Panel."""

    COLUMNS = ["kundennummer", "firma", "nachname", "vorname"]
    HEADERS = {
        "kundennummer": "Kundennummer",
        "firma": "Firma",
        "nachname": "Nachname",
        "vorname": "Vorname",
    }
    WIDTHS = {
        "kundennummer": 130,
        "firma": 300,
        "nachname": 160,
        "vorname": 120,
    }
    MINWIDTHS = {
        "kundennummer": 55,
        "firma": 80,
        "nachname": 55,
        "vorname": 55,
    }

    def __init__(
        self,
        parent: tk.Misc,
        db_path: Optional[Path] = None,
        get_db_path: Optional[Callable[[], Optional[Path]]] = None,
        on_data_changed: Optional[Callable[[], None]] = None,
        on_positions_for_doc: Optional[Callable[[int, list[CustomerPriceItem]], None]] = None,
        on_status: Optional[Callable[[str], None]] = None,
        get_read_only: Optional[Callable[[], bool]] = None,
        on_groups_changed: Optional[Callable[[], None]] = None,
        get_versand_puffer: Optional[Callable[[], Any]] = None,
        on_versand_puffer_changed: Optional[Callable[[], None]] = None,
        **kwargs,
    ) -> None:
        super().__init__(parent, padding=6)
        self._static_db_path = Path(db_path) if db_path is not None else None
        self._get_db_path = get_db_path
        self.on_data_changed = on_data_changed or kwargs.get("on_changed")
        self.on_positions_for_doc = on_positions_for_doc
        self.on_status = on_status
        self._get_read_only = get_read_only
        self.on_groups_changed = on_groups_changed
        self._get_versand_puffer = get_versand_puffer
        self.on_versand_puffer_changed = on_versand_puffer_changed
        self.read_only = bool(get_read_only()) if callable(get_read_only) else False

        self.all_rows: list[dict[str, str]] = []
        self.details_by_id: dict[int, dict[str, str]] = {}
        self.filtered_rows: list[dict[str, str]] = []
        self._write_widgets: list[tk.Widget] = []
        self._manual_col_widths: dict[str, int] = {}
        self._drag_col: Optional[str] = None
        self._drag_start_x: int = 0
        self._drag_start_w: int = 0
        self._detail_visible: bool = True

        self._ensure_schema_safe()
        self._build_ui()
        self.reload()

    @property
    def db_path(self) -> Path:
        if callable(self._get_db_path):
            p = self._get_db_path()
            if p is not None:
                return Path(p)
        if self._static_db_path is not None:
            return self._static_db_path
        raise ValueError("Kein Datenbankpfad (db_path oder get_db_path) übergeben.")

    def _has_db(self) -> bool:
        try:
            p = self.db_path
            return bool(p and p.exists())
        except Exception:
            return False

    def set_db_path(self, db_path: Path) -> None:
        self._static_db_path = Path(db_path)
        self._get_db_path = None
        self.reload()

    def _emit_status(self, msg: str) -> None:
        self.status_var.set(msg)
        if callable(self.on_status):
            self.on_status(msg)

    def _connect(self, read_only: bool = False) -> sqlite3.Connection:
        return connect_sqlite(self.db_path, read_only=read_only)

    def _ensure_schema_safe(self) -> None:
        if not self._has_db():
            return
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

        data_btn = ttk.Menubutton(toolbar, text="Daten")
        data_menu = tk.Menu(data_btn, tearoff=False)
        data_menu.add_command(label="Neu laden", command=self.reload)
        data_menu.add_command(label="Gruppen verwalten…", command=self._open_groups_dialog)
        data_menu.add_separator()
        data_menu.add_command(label="CSV exportieren…", command=self._export_csv)
        data_btn["menu"] = data_menu
        data_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_toggle_detail = ttk.Button(toolbar, text="Details ausblenden", command=self._toggle_detail_panel)
        self.btn_toggle_detail.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_reset_filters = ttk.Button(toolbar, text="Filter zurücksetzen")
        self.btn_reset_filters.pack(side=tk.RIGHT)

        self.paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        self.paned.grid(row=1, column=0, sticky="nsew")

        table_wrap = ttk.Frame(self.paned)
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
                stretch=False,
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
        self.tree.bind("<<TreeviewSelect>>", lambda _e: self._refresh_detail_panel())
        self.tree.bind("<Double-1>", lambda _e: self._edit_selected())
        self.tree.bind("<ButtonPress-1>", self._on_tree_press, add="+")
        self.tree.bind("<B1-Motion>", self._on_tree_drag, add="+")
        self.tree.bind("<ButtonRelease-1>", self._on_tree_release, add="+")

        ysb = ttk.Scrollbar(table_wrap, orient=tk.VERTICAL, command=self.tree.yview)
        xsb = ttk.Scrollbar(table_wrap, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")

        self.detail_panel = ttk.Frame(self.paned, padding=(8, 0, 0, 0), width=310)
        self.detail_panel.columnconfigure(0, weight=1)
        self._build_detail_panel(self.detail_panel)

        self.paned.add(table_wrap, weight=3)
        self.paned.add(self.detail_panel, weight=1)

        self.status_var = tk.StringVar(value="Bereit.")
        ttk.Label(self, textvariable=self.status_var, foreground="#444444").grid(
            row=2, column=0, sticky="w", pady=(4, 0)
        )

    def _build_detail_panel(self, parent: ttk.Frame) -> None:
        hdr = ttk.Frame(parent)
        hdr.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        hdr.columnconfigure(0, weight=1)
        ttk.Label(hdr, text="Kontakt & Kundentyp", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Button(hdr, text="×", width=3, command=self._toggle_detail_panel).grid(row=0, column=1, sticky="e")

        contact_box = ttk.LabelFrame(parent, text="Kontaktdaten", padding=8)
        contact_box.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        contact_box.columnconfigure(1, weight=1)

        self._detail_vars: dict[str, tk.StringVar] = {
            "firma": tk.StringVar(value="–"),
            "person": tk.StringVar(value="–"),
            "adresse": tk.StringVar(value="–"),
            "telefon": tk.StringVar(value="–"),
            "fax": tk.StringVar(value="–"),
            "email": tk.StringVar(value="–"),
            "versand": tk.StringVar(value="–"),
            "typ": tk.StringVar(value="–"),
            "kategorie": tk.StringVar(value="–"),
            "region": tk.StringVar(value="–"),
            "hinweis": tk.StringVar(value="–"),
            "rabatte_info": tk.StringVar(value="–"),
            "preise_info": tk.StringVar(value="–"),
            "historie_info": tk.StringVar(value="–"),
        }

        contact_rows = [
            ("Firma:", "firma"),
            ("Person:", "person"),
            ("Adresse:", "adresse"),
            ("Telefon:", "telefon"),
            ("Fax:", "fax"),
            ("E-Mail:", "email"),
            ("Versand:", "versand"),
        ]
        for idx, (lbl, key) in enumerate(contact_rows):
            ttk.Label(contact_box, text=lbl, foreground="#475569").grid(row=idx, column=0, sticky="nw", pady=1, padx=(0, 6))
            ttk.Label(contact_box, textvariable=self._detail_vars[key], wraplength=210, justify=tk.LEFT).grid(
                row=idx, column=1, sticky="w", pady=1
            )

        type_box = ttk.LabelFrame(parent, text="Kundentyp & Einordnung", padding=8)
        type_box.grid(row=2, column=0, sticky="ew", pady=(0, 8))
        type_box.columnconfigure(1, weight=1)

        type_rows = [
            ("Klasse / Typ:", "typ"),
            ("Kategorie:", "kategorie"),
            ("Region:", "region"),
            ("Hinweis:", "hinweis"),
        ]
        for idx, (lbl, key) in enumerate(type_rows):
            ttk.Label(type_box, text=lbl, foreground="#475569").grid(row=idx, column=0, sticky="nw", pady=1, padx=(0, 6))
            ttk.Label(type_box, textvariable=self._detail_vars[key], wraplength=210, justify=tk.LEFT).grid(
                row=idx, column=1, sticky="w", pady=1
            )

        meta_box = ttk.LabelFrame(parent, text="Rabatte, Preise & Historie", padding=8)
        meta_box.grid(row=3, column=0, sticky="ew")
        meta_box.columnconfigure(1, weight=1)

        ttk.Label(meta_box, text="Rabatte:", foreground="#475569").grid(row=0, column=0, sticky="nw", pady=1, padx=(0, 6))
        ttk.Label(meta_box, textvariable=self._detail_vars["rabatte_info"], wraplength=210, justify=tk.LEFT).grid(
            row=0, column=1, sticky="w", pady=1
        )
        ttk.Label(meta_box, text="Positionen:", foreground="#475569").grid(row=1, column=0, sticky="nw", pady=1, padx=(0, 6))
        ttk.Label(meta_box, textvariable=self._detail_vars["preise_info"], wraplength=210, justify=tk.LEFT).grid(
            row=1, column=1, sticky="w", pady=1
        )
        ttk.Label(meta_box, text="Letzte Buchung:", foreground="#475569").grid(row=2, column=0, sticky="nw", pady=1, padx=(0, 6))
        ttk.Label(meta_box, textvariable=self._detail_vars["historie_info"], wraplength=210, justify=tk.LEFT).grid(
            row=2, column=1, sticky="w", pady=1
        )

    def _toggle_detail_panel(self) -> None:
        if self._detail_visible:
            self.paned.forget(self.detail_panel)
            self._detail_visible = False
            self.btn_toggle_detail.configure(text="Details einblenden")
        else:
            self.paned.add(self.detail_panel, weight=1)
            self._detail_visible = True
            self.btn_toggle_detail.configure(text="Details ausblenden")
            self._refresh_detail_panel()

    def _load_price_history_badge(self, conn: sqlite3.Connection, kid: int) -> tuple[str, str, str]:
        rabatte_txt = "keine (0 %)"
        pos_txt = "nicht erfasst"
        hist_txt = "keine Buchung"
        try:
            groups = load_customer_discount_groups(self.db_path, kid)
            if groups:
                rabatte_txt = ", ".join(f"{g.name} (-{g.prozent} %)" for g in groups)
        except Exception:
            pass
        try:
            tbls = {
                str(r["name"])
                for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
            }
            if "kunden_preise" in tbls:
                row = conn.execute(
                    "SELECT COUNT(*) AS cnt FROM kunden_preise WHERE kunde_id=?",
                    (kid,),
                ).fetchone()
                cnt = int(row["cnt"] or 0) if row else 0
                pos_txt = f"{cnt} Position(en)" if cnt > 0 else "0 Positionen"
            if "preis_historie" in tbls:
                h_cols = {str(r["name"]) for r in conn.execute("PRAGMA table_info(preis_historie)").fetchall()}
                order_col = "id DESC" if "id" in h_cols else "rowid DESC"
                h_row = conn.execute(
                    f"SELECT * FROM preis_historie WHERE kunde_id=? ORDER BY {order_col} LIMIT 1",
                    (kid,),
                ).fetchone()
                if h_row:
                    keys = set(h_row.keys())
                    jahr = str(h_row["jahr"] or "").strip() if "jahr" in keys else ""
                    quelle = str(h_row["quelle"] or "").strip() if "quelle" in keys else ""
                    parts = [p for p in (jahr, quelle) if p]
                    hist_txt = " · ".join(parts) if parts else "vorhanden"
        except Exception:
            pass
        return rabatte_txt, pos_txt, hist_txt

    def _refresh_detail_panel(self) -> None:
        if not self._detail_visible or not self._has_db():
            return
        kid = self._selected_id()
        if kid is None or kid not in self.details_by_id:
            for v in self._detail_vars.values():
                v.set("–")
            return

        d = self.details_by_id[kid]
        self._detail_vars["firma"].set(d.get("firma") or "–")
        self._detail_vars["person"].set(d.get("person") or "–")
        addr_line1 = d.get("strasse") or ""
        addr_line2 = " ".join(p for p in (d.get("plz"), d.get("ort")) if p)
        adresse = "\n".join(p for p in (addr_line1, addr_line2) if p) or "–"
        self._detail_vars["adresse"].set(adresse)
        self._detail_vars["telefon"].set(d.get("telefon") or "–")
        self._detail_vars["fax"].set(d.get("fax") or "–")
        self._detail_vars["email"].set(d.get("email") or "–")
        self._detail_vars["versand"].set("Aktiv" if d.get("aktiv") == "1" else "Inaktiv")

        klasse = d.get("klasse_code") or ""
        typ_label = f"Klasse {klasse}" if klasse else "Standard"
        self._detail_vars["typ"].set(typ_label)
        self._detail_vars["kategorie"].set(d.get("kategorie") or "–")
        self._detail_vars["region"].set(d.get("region") or "–")
        self._detail_vars["hinweis"].set(d.get("hinweis") or "–")

        conn = self._connect(read_only=True)
        try:
            rabatte_txt, pos_txt, hist_txt = self._load_price_history_badge(conn, kid)
        finally:
            conn.close()
        self._detail_vars["rabatte_info"].set(rabatte_txt)
        self._detail_vars["preise_info"].set(pos_txt)
        self._detail_vars["historie_info"].set(hist_txt)

    def _col_from_x(self, x: int) -> Optional[str]:
        col_id = self.tree.identify_column(x)
        if not col_id or not col_id.startswith("#"):
            return None
        try:
            idx = int(col_id[1:]) - 1
        except ValueError:
            return None
        if 0 <= idx < len(self.COLUMNS):
            return self.COLUMNS[idx]
        return None

    def _on_tree_press(self, event: tk.Event) -> None:
        if self.tree.identify_region(event.x, event.y) == "separator":
            col = self._col_from_x(event.x - 4) or self._col_from_x(event.x)
            if col:
                self._drag_col = col
                self._drag_start_x = event.x
                self._drag_start_w = int(self.tree.column(col, "width"))
                self.header_filter.suppress_next_click()
        else:
            self._drag_col = None

    def _on_tree_drag(self, event: tk.Event) -> None:
        if not self._drag_col:
            return
        delta = event.x - self._drag_start_x
        min_w = self.MINWIDTHS.get(self._drag_col, 50)
        new_w = max(min_w, self._drag_start_w + delta)
        self.tree.column(self._drag_col, width=new_w)
        self._manual_col_widths[self._drag_col] = new_w

    def _on_tree_release(self, _event: tk.Event) -> None:
        if self._drag_col:
            col = self._drag_col
            try:
                self._manual_col_widths[col] = int(self.tree.column(col, "width"))
            except (tk.TclError, ValueError):
                pass
            self._drag_col = None

    def reload(self, select_id: Optional[int] = None) -> None:
        if callable(self._get_read_only):
            self.set_read_only(bool(self._get_read_only()))
        if not self._has_db():
            self.all_rows = []
            self.details_by_id = {}
            self._apply_filters(select_id=select_id)
            return

        conn = self._connect(read_only=True)
        try:
            rows = conn.execute("SELECT * FROM kunden ORDER BY firma COLLATE NOCASE, id").fetchall()
        finally:
            conn.close()

        loaded: list[dict[str, str]] = []
        details: dict[int, dict[str, str]] = {}
        for r in rows:
            keys = set(r.keys())
            kid = int(r["id"])
            extern_key = str(r["extern_key"] or "").strip() if "extern_key" in keys else ""
            kundennummer = extern_key or str(kid)
            firma = str(r["firma"] or "").strip() if "firma" in keys else ""

            nachname = str(r["nachname"] or "").strip() if "nachname" in keys else ""
            vorname = str(r["vorname"] or "").strip() if "vorname" in keys else ""
            person_raw = str(r["person"] or "").strip() if "person" in keys else ""
            if not nachname and not vorname and person_raw:
                nachname, vorname = _split_person_name(person_raw)
            person_display = person_raw or " ".join(p for p in (vorname, nachname) if p)

            mail_val = r["email"] if "email" in keys else (r["mail"] if "mail" in keys else "")
            details[kid] = {
                "firma": firma,
                "person": person_display,
                "strasse": str(r["strasse"] or "").strip() if "strasse" in keys else "",
                "plz": str(r["plz"] or "").strip() if "plz" in keys else "",
                "ort": str(r["ort"] or "").strip() if "ort" in keys else "",
                "telefon": str(r["telefon"] or "").strip() if "telefon" in keys else "",
                "fax": str(r["fax"] or "").strip() if "fax" in keys else "",
                "email": str(mail_val or "").strip(),
                "aktiv": str(int(r["sendung_aktiv"] or 0)) if "sendung_aktiv" in keys else "1",
                "klasse_code": str(r["klasse_code"] or "").strip() if "klasse_code" in keys else "",
                "kategorie": str(r["kategorie"] or "").strip() if "kategorie" in keys else "",
                "region": str(r["region"] or "").strip() if "region" in keys else "",
                "hinweis": str(r["hinweis"] or "").strip() if "hinweis" in keys else "",
            }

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
        self.details_by_id = details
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
        self._emit_status(f"Angezeigt: {len(self.filtered_rows)} / {len(self.all_rows)} Kontakte")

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

        for col, width in self._manual_col_widths.items():
            try:
                self.tree.column(col, width=width)
            except tk.TclError:
                pass

        if target_iid and self.tree.exists(target_iid):
            self.tree.selection_set(target_iid)
            self.tree.see(target_iid)
        elif self.filtered_rows:
            self.tree.selection_set(self.filtered_rows[0]["id"])

        self._refresh_detail_panel()

    def _selected_id(self) -> Optional[int]:
        sel = self.tree.selection()
        if not sel:
            return None
        try:
            return int(sel[0])
        except ValueError:
            return None

    def _open_groups_dialog(self) -> None:
        if not self._has_db():
            messagebox.showinfo("Hinweis", "Keine data.db verbunden.", parent=self.winfo_toplevel())
            return

        dlg = tk.Toplevel(self.winfo_toplevel())
        dlg.title("Empfänger-Gruppen verwalten")
        dlg.transient(self.winfo_toplevel())
        dlg.geometry("620x380")

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)

        tree = ttk.Treeview(frm, columns=("id", "name", "desc"), show="headings", height=10)
        tree.heading("id", text="ID")
        tree.heading("name", text="Gruppenname")
        tree.heading("desc", text="Beschreibung")
        tree.column("id", width=55, anchor=tk.CENTER, stretch=False)
        tree.column("name", width=210, anchor=tk.W)
        tree.column("desc", width=310, anchor=tk.W)
        tree.pack(fill=tk.BOTH, expand=True)

        def reload_groups() -> None:
            tree.delete(*tree.get_children())
            conn = self._connect(read_only=True)
            try:
                rows = conn.execute("SELECT id, name, beschreibung FROM groups ORDER BY name COLLATE NOCASE").fetchall()
            finally:
                conn.close()
            for r in rows:
                tree.insert("", tk.END, iid=str(r["id"]), values=(r["id"], r["name"], r["beschreibung"] or ""))

        reload_groups()

        edit = ttk.Frame(frm, padding=(0, 8, 0, 0))
        edit.pack(fill=tk.X)
        v_name = tk.StringVar()
        v_desc = tk.StringVar()
        ttk.Entry(edit, textvariable=v_name, width=26).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Entry(edit, textvariable=v_desc, width=34).pack(side=tk.LEFT, padx=(0, 6))

        def on_sel(_e=None) -> None:
            sel = tree.selection()
            if not sel:
                return
            vals = tree.item(sel[0], "values")
            v_name.set(str(vals[1]))
            v_desc.set(str(vals[2]))

        tree.bind("<<TreeviewSelect>>", on_sel)

        def save_group() -> None:
            if self.read_only:
                messagebox.showwarning("Nur lesend", "data.db ist im Read-Only-Modus gesperrt.", parent=dlg)
                return
            name = v_name.get().strip()
            if not name:
                return
            conn = self._connect(read_only=False)
            try:
                with conn:
                    conn.execute(
                        """
                        INSERT INTO groups(name, beschreibung) VALUES(?, ?)
                        ON CONFLICT(name) DO UPDATE SET beschreibung=excluded.beschreibung
                        """,
                        (name, v_desc.get().strip()),
                    )
            finally:
                conn.close()
            reload_groups()
            if callable(self.on_groups_changed):
                self.on_groups_changed()

        def del_group() -> None:
            if self.read_only:
                messagebox.showwarning("Nur lesend", "data.db ist im Read-Only-Modus gesperrt.", parent=dlg)
                return
            sel = tree.selection()
            if not sel:
                return
            gid = int(sel[0])
            conn = self._connect(read_only=False)
            try:
                with conn:
                    conn.execute("DELETE FROM groups WHERE id=?", (gid,))
            finally:
                conn.close()
            v_name.set("")
            v_desc.set("")
            reload_groups()
            if callable(self.on_groups_changed):
                self.on_groups_changed()

        ttk.Button(edit, text="Speichern", command=save_group).pack(side=tk.RIGHT)
        ttk.Button(edit, text="Löschen", command=del_group).pack(side=tk.RIGHT, padx=(0, 4))
        ttk.Button(edit, text="Schließen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(0, 4))
        dlg.grab_set()

    def _new_contact(self) -> None:
        if self.read_only or not self._has_db():
            return
        _ContactEditorDialog(
            parent=self.winfo_toplevel(),
            db_path=self.db_path,
            kunde_id=None,
            on_saved=self._after_save,
        )

    def _edit_selected(self) -> None:
        if self.read_only or not self._has_db():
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
        if callable(self.on_versand_puffer_changed):
            self.on_versand_puffer_changed()

    def _delete_selected(self) -> None:
        if self.read_only or not self._has_db():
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
        if callable(self.on_versand_puffer_changed):
            self.on_versand_puffer_changed()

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
