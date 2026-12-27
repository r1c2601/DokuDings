from __future__ import annotations

import sqlite3
import tkinter as tk
import traceback
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from tkinter import messagebox, ttk
from typing import Callable, Optional

from brief_engine import write_log
from csv_studio_dialog import CsvStudioDialog
from db_core import connect_sqlite
from price_calc_engine import CustomerPriceItem, ensure_price_schema, load_customer_discount_groups
from price_recalc_dialog import PriceRecalcDialog
from ui_theme import FlatScrollbar, PALETTE


@dataclass
class VersandPuffer:
    """Trennung zwischen normalem Serienbrief ('standard') und Preisänderungs-Versand ('price_change')."""

    mode: str = "standard"
    price_change_customers: list[dict[str, object]] = field(default_factory=list)

    def set_price_change(self, customers: list[dict[str, object]]) -> None:
        self.price_change_customers = list(customers)
        self.mode = "price_change" if self.price_change_customers else "standard"

    def upsert_price_change_entry(self, entry: dict[str, object]) -> None:
        kid = entry.get("id")
        if kid is None:
            self.price_change_customers.append(entry)
        else:
            replaced = False
            for idx, existing in enumerate(self.price_change_customers):
                if existing.get("id") == kid:
                    self.price_change_customers[idx] = entry
                    replaced = True
                    break
            if not replaced:
                self.price_change_customers.append(entry)
        self.mode = "price_change" if self.price_change_customers else "standard"

    def clear_price_change(self) -> None:
        self.price_change_customers.clear()
        self.mode = "standard"


class _PriceTabHeaderFilter:
    """Excel-ähnliche Kopfmenü-Filter + Sortierung für die Kundenpreis-Übersicht."""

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


class PreiseAnpassungenTab(ttk.Frame):
    """Eigener Tab für Preisberechnung, Vormerken in den VersandPuffer und Sprung zum Preis-Serienbrief."""

    COLUMNS = ["id", "firma", "klasse", "alt", "steigerung", "neu", "diff", "vorgemerkt"]
    HEADERS = {
        "id": "ID",
        "firma": "Firma / Kunde",
        "klasse": "Klasse",
        "alt": "Alt (€)",
        "steigerung": "Steigerung %",
        "neu": "Neu (€)",
        "diff": "Diff (€)",
        "vorgemerkt": "Vorgemerkt",
    }

    def __init__(
        self,
        parent: tk.Misc,
        get_db_path: Callable[[], Optional[Path]],
        get_read_only: Optional[Callable[[], bool]] = None,
        puffer: Optional[VersandPuffer] = None,
        on_after_recalc: Optional[Callable[[], None]] = None,
        on_open_mail_tab: Optional[Callable[[str], None]] = None,
        on_unlock_request: Optional[Callable[[tk.Misc], bool]] = None,
    ) -> None:
        super().__init__(parent, padding=8)
        self.get_db_path = get_db_path
        self.get_read_only = get_read_only or (lambda: False)
        self.puffer = puffer if puffer is not None else VersandPuffer()
        self.on_after_recalc = on_after_recalc
        self.on_open_mail_tab = on_open_mail_tab
        self.on_unlock_request = on_unlock_request

        self._rows: list[dict[str, object]] = []
        self._write_widgets: list[tk.Widget] = []
        self._detail_visible: bool = True

        self._build_ui()
        self.reload_data()

    def _connect(self, read_only: bool = False) -> sqlite3.Connection:
        db_path = self.get_db_path()
        if db_path is None:
            raise ValueError("Keine data.db verbunden.")
        return connect_sqlite(Path(db_path), read_only=read_only)

    def _register_write(self, widget: tk.Widget) -> tk.Widget:
        self._write_widgets.append(widget)
        return widget

    def set_read_only(self, read_only: bool) -> None:
        state = tk.DISABLED if read_only else tk.NORMAL
        for w in self._write_widgets:
            try:
                w.configure(state=state)
            except tk.TclError:
                pass

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        style = ttk.Style(self)
        style.configure("Compact.TMenubutton", padding=(7, 3))
        style.configure("Compact.TButton", padding=(7, 3))

        bar = ttk.LabelFrame(self, text="Aktionen", padding=8)
        bar.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        bar.columnconfigure(4, weight=1)

        ttk.Label(bar, text="Zieljahr:").grid(row=0, column=0, sticky="w", padx=(0, 4))
        self.var_jahr = tk.StringVar(value="2027")
        ttk.Entry(bar, textvariable=self.var_jahr, width=8, justify="right").grid(
            row=0, column=1, sticky="w", padx=(0, 10)
        )

        ttk.Label(bar, text="Tarif (%):").grid(row=0, column=2, sticky="w", padx=(0, 4))
        self.var_tarif = tk.StringVar(value="5.0")
        ttk.Entry(bar, textvariable=self.var_tarif, width=7, justify="right").grid(
            row=0, column=3, sticky="w", padx=(0, 12)
        )

        left_btns = ttk.Frame(bar)
        left_btns.grid(row=0, column=4, sticky="w")

        btn_recalc = ttk.Button(
            left_btns,
            text="Neuberechnung öffnen…",
            style="Primary.TButton",
            command=self._open_recalc,
        )
        btn_recalc.pack(side=tk.LEFT, padx=(0, 6))
        self._register_write(btn_recalc)

        actions_btn = ttk.Menubutton(left_btns, text="Aktionen", style="Compact.TMenubutton")
        self.actions_menu = tk.Menu(actions_btn, tearoff=False, postcommand=self._rebuild_actions_menu)
        actions_btn["menu"] = self.actions_menu
        actions_btn.pack(side=tk.LEFT, padx=(0, 6))

        btn_prod_db = ttk.Button(
            left_btns,
            text="Produkt-DB",
            style="Compact.TButton",
            command=lambda: self._open_recalc("products"),
        )
        btn_prod_db.pack(side=tk.LEFT)
        self._register_write(btn_prod_db)

        right_box = ttk.Frame(bar)
        right_box.grid(row=0, column=5, sticky="e")

        self.mode_var = tk.StringVar(value="Vorgemerkt: 0")
        ttk.Label(right_box, textvariable=self.mode_var, style="Muted.TLabel").pack(side=tk.LEFT, padx=(0, 10))

        btn_mail = ttk.Button(
            right_box, text="Zum Preis-Serienbrief", style="Compact.TButton", command=self._go_to_mail_tab
        )
        btn_mail.pack(side=tk.LEFT)

        self.paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        self.paned.grid(row=1, column=0, sticky="nsew")

        table_frame = ttk.LabelFrame(self.paned, text="Kundenpreis-Übersicht", padding=6)
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(1, weight=1)

        filter_row = ttk.Frame(table_frame)
        filter_row.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))

        ttk.Label(filter_row, text="Suche:").pack(side=tk.LEFT, padx=(0, 4))
        self.var_search = tk.StringVar()
        ent_search = ttk.Entry(filter_row, textvariable=self.var_search, width=24)
        ent_search.pack(side=tk.LEFT, padx=(0, 8))
        ent_search.bind("<KeyRelease>", lambda _e: self._render_tree())

        self.var_only_changed = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            filter_row,
            text="Nur geänderte (Δ ≠ 0)",
            variable=self.var_only_changed,
            command=self._render_tree,
        ).pack(side=tk.LEFT, padx=(0, 8))

        self.btn_toggle_detail = ttk.Button(
            filter_row, text="Details ausblenden", command=self._toggle_detail_panel
        )
        self.btn_toggle_detail.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_reset_filters = ttk.Button(filter_row, text="Filter zurücksetzen")
        self.btn_reset_filters.pack(side=tk.RIGHT)

        self.tree = ttk.Treeview(
            table_frame,
            columns=self.COLUMNS,
            show="headings",
            selectmode="extended",
        )
        widths = {
            "id": 58,
            "firma": 205,
            "klasse": 65,
            "alt": 88,
            "steigerung": 96,
            "neu": 88,
            "diff": 88,
            "vorgemerkt": 88,
        }
        for col in self.COLUMNS:
            anchor = tk.W if col == "firma" else tk.E if col in ("alt", "steigerung", "neu", "diff") else tk.CENTER
            self.tree.heading(col, text=self.HEADERS[col])
            self.tree.column(col, width=widths[col], minwidth=52, anchor=anchor, stretch=False)

        self.header_filter = _PriceTabHeaderFilter(
            tree=self.tree,
            columns=self.COLUMNS,
            headers=self.HEADERS,
            text_columns={"id", "firma"},
            on_change=self._render_tree,
        )
        self.header_filter.register_reset_button(self.btn_reset_filters)
        self.btn_reset_filters.configure(command=self._reset_filters)

        self.tree.tag_configure("changed", background="#ecfdf5")
        self.tree.tag_configure("staged", background="#fef9c3")

        self.tree.grid(row=1, column=0, sticky="nsew")
        self.tree.bind("<<TreeviewSelect>>", lambda _e: self._refresh_detail_panel())

        ysb = FlatScrollbar(table_frame, orient="vertical", command=self.tree.yview)
        xsb = FlatScrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=1, column=1, sticky="ns")
        xsb.grid(row=2, column=0, sticky="ew")

        self.detail_panel = ttk.Frame(self.paned, padding=(8, 0, 0, 0), width=290)
        self.detail_panel.columnconfigure(0, weight=1)
        self._build_detail_panel(self.detail_panel)

        self.paned.add(table_frame, weight=3)
        self.paned.add(self.detail_panel, weight=1)

        self.refresh_buffer_status()

    def _build_detail_panel(self, parent: ttk.Frame) -> None:
        hdr = ttk.Frame(parent)
        hdr.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        hdr.columnconfigure(0, weight=1)
        ttk.Label(hdr, text="Kunden-Detail", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Button(hdr, text="×", width=3, command=self._toggle_detail_panel).grid(row=0, column=1, sticky="e")

        box = ttk.LabelFrame(parent, text="Preis & Vormerkung", padding=8)
        box.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        box.columnconfigure(1, weight=1)

        self._detail_vars: dict[str, tk.StringVar] = {
            "kunde": tk.StringVar(value="–"),
            "klasse": tk.StringVar(value="–"),
            "alt": tk.StringVar(value="–"),
            "neu": tk.StringVar(value="–"),
            "diff": tk.StringVar(value="–"),
            "vorgemerkt": tk.StringVar(value="–"),
            "rabatte": tk.StringVar(value="–"),
            "positionen": tk.StringVar(value="–"),
            "historie": tk.StringVar(value="–"),
        }

        rows_spec = [
            ("Kunde:", "kunde"),
            ("Klasse:", "klasse"),
            ("Alt:", "alt"),
            ("Neu:", "neu"),
            ("Differenz:", "diff"),
            ("Vorgemerkt:", "vorgemerkt"),
            ("Rabatte/Skonto:", "rabatte"),
            ("Positionen:", "positionen"),
            ("Letzte Buchung:", "historie"),
        ]
        for idx, (lbl, key) in enumerate(rows_spec):
            ttk.Label(box, text=lbl, style="Muted.TLabel").grid(row=idx, column=0, sticky="nw", pady=2, padx=(0, 6))
            ttk.Label(box, textvariable=self._detail_vars[key], wraplength=185, justify=tk.LEFT).grid(
                row=idx, column=1, sticky="w", pady=2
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

    def _refresh_detail_panel(self) -> None:
        if not self._detail_visible:
            return
        sel = self.tree.selection()
        if not sel:
            for v in self._detail_vars.values():
                v.set("–")
            return
        try:
            kid = int(sel[0])
        except ValueError:
            return

        rec = next((r for r in self._rows if int(r["id"]) == kid), None)
        if not rec:
            return

        staged_ids = {int(x["id"]) for x in self.puffer.price_change_customers if "id" in x}
        self._detail_vars["kunde"].set(f"{rec['firma']} (#{kid})")
        self._detail_vars["klasse"].set(str(rec["klasse"] or "–"))
        self._detail_vars["alt"].set(f"{float(rec['alt']):.2f} €")
        self._detail_vars["neu"].set(f"{float(rec['neu']):.2f} €")
        self._detail_vars["diff"].set(f"{float(rec['diff']):+.2f} €")
        self._detail_vars["vorgemerkt"].set("Ja (Preisänderung)" if kid in staged_ids else "Nein")

        db_path = self.get_db_path()
        if not db_path or not Path(db_path).exists():
            self._detail_vars["rabatte"].set("–")
            self._detail_vars["positionen"].set("–")
            self._detail_vars["historie"].set("–")
            return

        rab_txt = "keine (0 %)"
        try:
            groups = load_customer_discount_groups(Path(db_path), kid)
            if groups:
                rab_txt = ", ".join(f"{g.name} (-{g.prozent} %)" for g in groups)
        except Exception:
            pass
        self._detail_vars["rabatte"].set(rab_txt)

        pos_txt = "nicht erfasst"
        hist_txt = "keine Buchung"
        conn = self._connect(read_only=True)
        try:
            tbls = {str(r["name"]) for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
            if "kunden_preise" in tbls:
                row = conn.execute("SELECT COUNT(*) AS cnt FROM kunden_preise WHERE kunde_id=?", (kid,)).fetchone()
                cnt = int(row["cnt"] or 0) if row else 0
                pos_txt = f"{cnt} Position(en)" if cnt > 0 else "0 Positionen"
            if "preis_historie" in tbls:
                h_row = conn.execute(
                    "SELECT jahr, quelle FROM preis_historie WHERE kunde_id=? ORDER BY id DESC LIMIT 1",
                    (kid,),
                ).fetchone()
                if h_row:
                    parts = [p for p in (str(h_row["jahr"] or "").strip(), str(h_row["quelle"] or "").strip()) if p]
                    hist_txt = " · ".join(parts) if parts else "vorhanden"
        except Exception:
            pass
        finally:
            conn.close()
        self._detail_vars["positionen"].set(pos_txt)
        self._detail_vars["historie"].set(hist_txt)

    def refresh_buffer_status(self) -> None:
        cnt = len(self.puffer.price_change_customers)
        suffix = " (Preisänderung)" if self.puffer.mode == "price_change" and cnt > 0 else ""
        self.mode_var.set(f"Vorgemerkt: {cnt}{suffix}")
        self._render_tree()

    def _reset_filters(self) -> None:
        self.var_search.set("")
        self.var_only_changed.set(False)
        self.header_filter.clear_all()

    def reload_data(self) -> None:
        db_path = self.get_db_path()
        if db_path is None or not Path(db_path).exists():
            self._rows = []
            self._render_tree()
            return

        is_ro = bool(self.get_read_only()) if callable(self.get_read_only) else False
        conn = self._connect(read_only=is_ro)
        try:
            if not is_ro:
                with conn:
                    ensure_price_schema(conn)
            cols = {str(r["name"]) for r in conn.execute("PRAGMA table_info(kunden)").fetchall()}
            steig_expr = "COALESCE(steigerung_prozent, 0)" if "steigerung_prozent" in cols else "0"
            alt_expr = "COALESCE(alter_preis, 0)" if "alter_preis" in cols else "0"
            neu_expr = "COALESCE(neuer_preis, 0)" if "neuer_preis" in cols else "0"
            diff_expr = "COALESCE(differenz, 0)" if "differenz" in cols else "0"
            klasse_expr = "COALESCE(klasse_code, '')" if "klasse_code" in cols else "''"

            rows = conn.execute(
                f"""
                SELECT id, COALESCE(firma, '') AS firma,
                       {klasse_expr} AS klasse,
                       {alt_expr} AS alt_preis,
                       {steig_expr} AS steigerung,
                       {neu_expr} AS neuer_preis,
                       {diff_expr} AS differenz
                FROM kunden
                ORDER BY firma COLLATE NOCASE, id
                """
            ).fetchall()
        finally:
            conn.close()

        self._rows = [
            {
                "id": int(r["id"]),
                "firma": str(r["firma"]),
                "klasse": str(r["klasse"]),
                "alt": float(r["alt_preis"] or 0.0),
                "steigerung": float(r["steigerung"] or 0.0),
                "neu": float(r["neuer_preis"] or 0.0),
                "diff": float(r["differenz"] or 0.0),
            }
            for r in rows
        ]
        self._render_tree()

    def _render_tree(self) -> None:
        staged_ids = {int(x["id"]) for x in self.puffer.price_change_customers if "id" in x}
        needle = self.var_search.get().strip().lower()
        only_changed = bool(self.var_only_changed.get())

        candidates: list[tuple[dict[str, object], dict[str, str], list[str]]] = []
        for r in self._rows:
            kid = int(r["id"])
            diff = float(r["diff"])
            is_changed = abs(diff) > 1e-6
            is_staged = kid in staged_ids

            if only_changed and not is_changed:
                continue
            if needle and needle not in str(r["firma"]).lower() and needle not in str(kid):
                continue

            disp = {
                "id": str(kid),
                "firma": str(r["firma"]),
                "klasse": str(r["klasse"]),
                "alt": f"{float(r['alt']):.2f}",
                "steigerung": f"{float(r['steigerung']):.2f}",
                "neu": f"{float(r['neu']):.2f}",
                "diff": f"{diff:+.2f}",
                "vorgemerkt": "Ja" if is_staged else "Nein",
            }
            if not self.header_filter.matches(disp):
                continue

            tags: list[str] = []
            if is_staged:
                tags.append("staged")
            elif is_changed:
                tags.append("changed")
            candidates.append((r, disp, tags))

        sort_col = self.header_filter.sort_col
        if sort_col:
            numeric_cols = {"id", "klasse", "alt", "steigerung", "neu", "diff"}

            def sort_key(entry: tuple[dict[str, object], dict[str, str], list[str]]):
                rec, disp, _ = entry
                if sort_col in numeric_cols:
                    try:
                        return Decimal(str(rec.get(sort_col, "0")).replace(",", "."))
                    except Exception:
                        return Decimal("0")
                return disp.get(sort_col, "").lower()

            candidates.sort(key=sort_key, reverse=self.header_filter.sort_desc)

        prev_sel = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        for r, disp, tags in candidates:
            kid = int(r["id"])
            self.tree.insert(
                "",
                tk.END,
                iid=str(kid),
                values=(
                    disp["id"],
                    disp["firma"],
                    disp["klasse"],
                    disp["alt"],
                    disp["steigerung"],
                    disp["neu"],
                    disp["diff"],
                    disp["vorgemerkt"],
                ),
                tags=tags,
            )

        if prev_sel and self.tree.exists(prev_sel[0]):
            self.tree.selection_set(prev_sel[0])
        elif candidates:
            self.tree.selection_set(str(candidates[0][0]["id"]))
        self._refresh_detail_panel()

    def _rebuild_actions_menu(self) -> None:
        m = self.actions_menu
        m.delete(0, tk.END)
        ro = bool(self.get_read_only())
        st = tk.DISABLED if ro else tk.NORMAL
        m.add_command(label="Geänderte vormerken", command=self._stage_changed, state=st)
        m.add_command(label="Markierte vormerken", command=self._stage_selected, state=st)
        m.add_command(label="Auswahl leeren", command=self._clear_buffer, state=st)
        m.add_separator()
        m.add_command(label="Produkt-DB…", command=lambda: self._open_recalc("products"), state=st)
        m.add_command(label="Rabatt- & Skontogruppen…", command=lambda: self._open_recalc("discounts"), state=st)
        m.add_command(label="MwSt.-Sätze verwalten…", command=lambda: self._open_recalc("vat"), state=st)
        m.add_separator()
        m.add_command(label="CSV Studio (Katalog Import)…", command=lambda: self._open_catalog_studio("import"), state=st)
        m.add_command(label="CSV Studio (Katalog Export)…", command=lambda: self._open_catalog_studio("export"))
        m.add_command(label="Neu laden", command=self.reload_data)
        m.add_separator()
        lock_lbl = "DaBa entsperren… (PIN TTMMJJ)" if ro else "DaBa sperren"
        m.add_command(label=lock_lbl, command=self._request_unlock_toggle)

    def _request_unlock_toggle(self) -> None:
        if callable(self.on_unlock_request):
            if self.on_unlock_request(self.winfo_toplevel()):
                self.reload_data()

    def _open_catalog_studio(self, mode: str) -> None:
        db_path = self.get_db_path()
        if not db_path or not Path(db_path).exists():
            messagebox.showinfo("Hinweis", "Keine data.db verbunden.", parent=self.winfo_toplevel())
            return
        CsvStudioDialog(
            parent=self.winfo_toplevel(),
            db_path=Path(db_path),
            table_name="katalog",
            mode=mode,
            get_read_only=self.get_read_only,
            on_unlock_request=self.on_unlock_request,
            on_completed=lambda _m, _n: self._after_recalc(),
        )

    def _stage_changed(self) -> None:
        if self.get_read_only():
            messagebox.showinfo(
                "Nur lesend",
                "Bitte data.db im Tab „Profil, Pfade & Logos“ für diese Sitzung entsperren.",
                parent=self.winfo_toplevel(),
            )
            return
        selected = {int(iid) for iid in self.tree.selection()}
        if selected:
            candidates = [r for r in self._rows if int(r["id"]) in selected and abs(float(r["diff"])) > 1e-6]
        else:
            candidates = [r for r in self._rows if abs(float(r["diff"])) > 1e-6]

        if not candidates:
            messagebox.showinfo("Hinweis", "Keine geänderten Kunden zum Vormerken gefunden.", parent=self.winfo_toplevel())
            return

        self.puffer.set_price_change(candidates)
        self.refresh_buffer_status()
        messagebox.showinfo(
            "Vorgemerkt",
            f"{len(candidates)} geänderte Kunden für den Preisänderungs-Serienbrief vorgemerkt.",
            parent=self.winfo_toplevel(),
        )

    def _stage_selected(self) -> None:
        if self.get_read_only():
            messagebox.showinfo(
                "Nur lesend",
                "Bitte data.db im Tab „Profil, Pfade & Logos“ für diese Sitzung entsperren.",
                parent=self.winfo_toplevel(),
            )
            return
        selected = {int(iid) for iid in self.tree.selection()}
        if not selected:
            messagebox.showinfo("Hinweis", "Bitte zuerst mindestens einen Kunden markieren.", parent=self.winfo_toplevel())
            return
        candidates = [r for r in self._rows if int(r["id"]) in selected]
        self.puffer.set_price_change(candidates)
        self.refresh_buffer_status()

    def _stage_positions_from_dialog(self, kunde_id: int, items: list[CustomerPriceItem]) -> None:
        base_row = next((dict(r) for r in self._rows if int(r["id"]) == int(kunde_id)), None)
        if base_row is None:
            base_row = {
                "id": int(kunde_id),
                "firma": f"Kunde #{kunde_id}",
                "klasse": "",
                "alt": 0.0,
                "steigerung": 0.0,
                "neu": 0.0,
                "diff": 0.0,
            }
        base_row["positions"] = [
            {
                "id": it.id,
                "label": it.position_label,
                "gruppe_code": it.gruppe_code,
                "katalog_id": it.katalog_id,
                "base_price": str(it.base_price),
                "kunden_delta_pct": str(it.kunden_delta_pct),
                "mwst_pct": str(it.mwst_pct),
                "brutto_aktiv": it.brutto_aktiv,
            }
            for it in items
        ]
        self.puffer.upsert_price_change_entry(base_row)
        self.refresh_buffer_status()

    def _clear_buffer(self) -> None:
        if self.get_read_only():
            messagebox.showinfo(
                "Nur lesend",
                "Bitte data.db im Tab „Profil, Pfade & Logos“ für diese Sitzung entsperren.",
                parent=self.winfo_toplevel(),
            )
            return
        self.puffer.clear_price_change()
        self.refresh_buffer_status()

    def _open_recalc(self, subview: Optional[str] = None) -> None:
        if self.get_read_only():
            messagebox.showinfo(
                "Nur lesend",
                "Bitte data.db im Tab „Profil, Pfade & Logos“ für diese Sitzung entsperren.",
                parent=self.winfo_toplevel(),
            )
            return
        db_path = self.get_db_path()
        if db_path is None:
            messagebox.showinfo("Hinweis", "Keine data.db verbunden.", parent=self.winfo_toplevel())
            return
        try:
            tarif = float((self.var_tarif.get() or "0").replace(",", "."))
        except ValueError:
            tarif = 0.0

        try:
            target_year = self.var_jahr.get().strip()
            write_log(
                "INFO",
                f"Öffne PriceRecalcDialog | db={db_path} | jahr={target_year} | tarif={tarif}",
            )
            dlg = PriceRecalcDialog(
                parent=self.winfo_toplevel(),
                db_path=Path(db_path),
                default_tarif_pct=tarif,
                target_year=target_year,
                on_completed=self._after_recalc,
                on_positions_for_doc=self._stage_positions_from_dialog,
                get_read_only=self.get_read_only,
                on_unlock_request=self.on_unlock_request,
            )
            if subview in ("products", "catalog"):
                for attr in ("_open_products_dialog", "_open_catalog_dialog"):
                    if hasattr(dlg, attr):
                        dlg.after(60, getattr(dlg, attr))
                        break
            elif subview == "discounts":
                for attr in ("_open_discount_groups_dialog", "_open_groups_dialog"):
                    if hasattr(dlg, attr):
                        dlg.after(60, getattr(dlg, attr))
                        break
            elif subview == "vat" and hasattr(dlg, "_open_vat_rates_dialog"):
                dlg.after(60, dlg._open_vat_rates_dialog)
            dlg.wait_window()
        except Exception as exc:
            tb = traceback.format_exc()
            write_log("ERROR", f"PriceRecalcDialog konnte nicht geöffnet werden: {exc}\n{tb}")
            messagebox.showerror(
                "Fehler bei Neuberechnung",
                f"Der Dialog konnte nicht geöffnet werden:\n{exc}\n\nDetails stehen in pc.log.",
                parent=self.winfo_toplevel(),
            )

    def _after_recalc(self) -> None:
        self.reload_data()
        if self.on_after_recalc:
            self.on_after_recalc()

    def _go_to_mail_tab(self) -> None:
        if self.on_open_mail_tab:
            self.on_open_mail_tab("price_change")
