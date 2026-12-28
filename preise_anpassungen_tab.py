from __future__ import annotations

import sqlite3
import tkinter as tk
import traceback
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from tkinter import messagebox, ttk
from typing import Callable, Optional

from brief_engine import write_log
from csv_studio_dialog import CsvStudioDialog
from db_core import connect_sqlite
from price_calc_engine import (
    CALC_EUR_QUANT,
    CustomerPriceItem,
    PCT_QUANT,
    RATE_PCT_QUANT,
    ensure_price_schema,
    load_catalog_items,
    load_customer_discount_groups,
    load_price_groups,
    load_vat_rates,
    to_decimal,
)
from price_recalc_dialog import PriceRecalcDialog
from ui_theme import FlatScrollbar, PALETTE

VAT_INHERIT_OPTIONS = ["Kunde (Standard)", "Ja", "Nein"]


def _brutto_flag_to_option(flag: Optional[bool]) -> str:
    if flag is None:
        return "Kunde (Standard)"
    return "Ja" if flag else "Nein"


def _option_to_brutto_flag(opt: str) -> Optional[bool]:
    if opt == "Ja":
        return True
    if opt == "Nein":
        return False
    return None


def _format_db_date(raw: object) -> str:
    txt = str(raw or "").strip()
    if not txt:
        return ""
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(txt[:19], fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    return txt[:10]


def _classify_position_art(kat_art: object, grp_art: object, grp_code: object) -> str:
    for candidate in (kat_art, grp_art):
        val = str(candidate or "").strip().lower()
        if val in ("dienstleistung", "dl", "service"):
            return "dienstleistung"
        if val in ("produkt", "product", "artikel", "ware"):
            return "produkt"
    code = str(grp_code or "").strip().upper()
    if code.startswith("DG"):
        return "dienstleistung"
    return "produkt"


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
    """Excel-ähnliche Kopfmenü-Filter + Sortierung für die Kunden-Übersicht."""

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
    """Master-Detail-Tab für Kundenübersicht, zugeordnete Produkte/DL, Schnellbearbeitung und Versand-Vormerkung."""

    COLUMNS = ["firma", "person", "prod_cnt", "dl_cnt", "vorgemerkt"]
    HEADERS = {
        "firma": "Firma / Kunde",
        "person": "Ansprechpartner",
        "prod_cnt": "Prod.",
        "dl_cnt": "DL",
        "vorgemerkt": "Vorgemerkt",
    }

    POS_COLUMNS = ["label", "art", "gruppe", "basis", "delta", "mwst"]
    POS_HEADERS = {
        "label": "Bezeichnung",
        "art": "Art",
        "gruppe": "Gruppe",
        "basis": "Basis (€)",
        "delta": "Kunde Δ%",
        "mwst": "MwSt.",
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
        self._positions_by_kunde: dict[int, list[dict[str, object]]] = {}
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
        style.configure("SubtleFlat.TButton", padding=(8, 2), relief="flat", borderwidth=0)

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

        table_frame = ttk.LabelFrame(self.paned, text="Kunden-Übersicht", padding=6)
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(1, weight=1)

        filter_row = ttk.Frame(table_frame)
        filter_row.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))

        ttk.Label(filter_row, text="Suche:").pack(side=tk.LEFT, padx=(0, 4))
        self.var_search = tk.StringVar()
        ent_search = ttk.Entry(filter_row, textvariable=self.var_search, width=22)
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
            "firma": 210,
            "person": 150,
            "prod_cnt": 58,
            "dl_cnt": 52,
            "vorgemerkt": 88,
        }
        for col in self.COLUMNS:
            anchor = tk.W if col in ("firma", "person") else tk.CENTER
            self.tree.heading(col, text=self.HEADERS[col])
            self.tree.column(
                col,
                width=widths[col],
                minwidth=48 if col in ("prod_cnt", "dl_cnt") else 80,
                anchor=anchor,
                stretch=(col == "firma"),
            )

        self.header_filter = _PriceTabHeaderFilter(
            tree=self.tree,
            columns=self.COLUMNS,
            headers=self.HEADERS,
            text_columns={"firma", "person"},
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

        self.detail_panel = ttk.Frame(self.paned, padding=(8, 0, 0, 0), width=470)
        self.detail_panel.columnconfigure(0, weight=1)
        self.detail_panel.rowconfigure(2, weight=1)
        self._build_detail_panel(self.detail_panel)

        self.paned.add(table_frame, weight=2)
        self.paned.add(self.detail_panel, weight=3)

        self.refresh_buffer_status()

    def _build_detail_panel(self, parent: ttk.Frame) -> None:
        hdr = ttk.Frame(parent)
        hdr.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        hdr.columnconfigure(0, weight=1)
        ttk.Label(hdr, text="Kunden-Detail", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Button(hdr, text="×", width=3, command=self._toggle_detail_panel).grid(row=0, column=1, sticky="e")

        box = ttk.LabelFrame(parent, text="Kunden-Rahmendaten", padding=8)
        box.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        box.columnconfigure(1, weight=1)

        self._detail_vars: dict[str, tk.StringVar] = {
            "kunde": tk.StringVar(value="–"),
            "ort": tk.StringVar(value="–"),
            "mail": tk.StringVar(value="–"),
            "mwst_std": tk.StringVar(value="–"),
            "rabatte": tk.StringVar(value="–"),
            "skonto": tk.StringVar(value="–"),
            "historie": tk.StringVar(value="–"),
        }

        rows_spec = [
            ("Kunde:", "kunde"),
            ("Ort:", "ort"),
            ("E-Mail:", "mail"),
            ("MwSt.-Standard:", "mwst_std"),
            ("Rabatte:", "rabatte"),
            ("Skonto:", "skonto"),
            ("Letzte Buchung:", "historie"),
        ]
        for idx, (lbl, key) in enumerate(rows_spec):
            ttk.Label(box, text=lbl, style="Muted.TLabel").grid(row=idx, column=0, sticky="nw", pady=2, padx=(0, 8))
            ttk.Label(box, textvariable=self._detail_vars[key], wraplength=340, justify=tk.LEFT).grid(
                row=idx, column=1, sticky="w", pady=2
            )

        self.pos_box = ttk.LabelFrame(parent, text="Produkte & Dienstleistungen", padding=6)
        self.pos_box.grid(row=2, column=0, sticky="nsew")
        self.pos_box.columnconfigure(0, weight=1)
        self.pos_box.rowconfigure(0, weight=1)

        self.pos_tree = ttk.Treeview(
            self.pos_box,
            columns=self.POS_COLUMNS,
            show="headings",
            selectmode="browse",
        )
        pos_widths = {
            "label": 175,
            "art": 74,
            "gruppe": 66,
            "basis": 82,
            "delta": 78,
            "mwst": 102,
        }
        for col in self.POS_COLUMNS:
            anchor = tk.W if col in ("label", "gruppe") else tk.E if col in ("basis", "delta") else tk.CENTER
            self.pos_tree.heading(col, text=self.POS_HEADERS[col])
            self.pos_tree.column(
                col,
                width=pos_widths[col],
                minwidth=55,
                anchor=anchor,
                stretch=(col == "label"),
            )

        self.pos_tree.grid(row=0, column=0, sticky="nsew")
        self.pos_tree.bind("<Double-1>", self._on_pos_double_click)
        self.pos_tree.bind("<Button-3>", self._on_pos_context_menu)

        pysb = FlatScrollbar(self.pos_box, orient="vertical", command=self.pos_tree.yview)
        pxsb = FlatScrollbar(self.pos_box, orient="horizontal", command=self.pos_tree.xview)
        self.pos_tree.configure(yscrollcommand=pysb.set, xscrollcommand=pxsb.set)
        pysb.grid(row=0, column=1, sticky="ns")
        pxsb.grid(row=1, column=0, sticky="ew")

        pos_footer = ttk.Frame(self.pos_box)
        pos_footer.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(5, 0))

        self.btn_pos_remove = ttk.Button(
            pos_footer,
            text="- Produkt",
            style="SubtleFlat.TButton",
            command=self._quick_remove_product,
        )
        self.btn_pos_remove.pack(side=tk.RIGHT, padx=(4, 0))
        self._register_write(self.btn_pos_remove)

        self.btn_pos_add = ttk.Button(
            pos_footer,
            text="+ Produkt",
            style="SubtleFlat.TButton",
            command=self._quick_add_product,
        )
        self.btn_pos_add.pack(side=tk.RIGHT)
        self._register_write(self.btn_pos_add)

    def _selected_customer_record(self) -> Optional[dict[str, object]]:
        sel = self.tree.selection()
        if not sel:
            return None
        try:
            kid = int(sel[0])
        except ValueError:
            return None
        return next((r for r in self._rows if int(r["id"]) == kid), None)

    def _selected_position_record(self) -> Optional[dict[str, object]]:
        rec = self._selected_customer_record()
        if not rec:
            return None
        psel = self.pos_tree.selection()
        if not psel:
            return None
        try:
            pos_id = int(psel[0])
        except ValueError:
            return None
        for pos in self._positions_by_kunde.get(int(rec["id"]), []):
            if int(pos["id"]) == pos_id:
                return pos
        return None

    def _guard_write_ready(self) -> Optional[Path]:
        if self.get_read_only():
            messagebox.showinfo(
                "Nur lesend",
                "Bitte data.db zuerst entsperren (Aktionen → DaBa entsperren…).",
                parent=self.winfo_toplevel(),
            )
            return None
        db_path = self.get_db_path()
        if not db_path or not Path(db_path).exists():
            messagebox.showinfo("Hinweis", "Keine data.db verbunden.", parent=self.winfo_toplevel())
            return None
        return Path(db_path)

    def _on_pos_double_click(self, event: tk.Event) -> None:
        if self.pos_tree.identify_region(event.x, event.y) not in ("cell", "tree"):
            return
        iid = self.pos_tree.identify_row(event.y)
        if not iid:
            return
        self.pos_tree.selection_set(iid)
        self._edit_customer_condition_dialog()

    def _on_pos_context_menu(self, event: tk.Event) -> None:
        iid = self.pos_tree.identify_row(event.y)
        if iid:
            self.pos_tree.selection_set(iid)
        ro = bool(self.get_read_only())
        st_write = tk.DISABLED if ro else tk.NORMAL
        has_pos = bool(iid) and (self._selected_position_record() is not None)
        st_pos = tk.NORMAL if (has_pos and not ro) else tk.DISABLED

        menu = tk.Menu(self.pos_tree, tearoff=False)
        menu.add_command(
            label="Kundenkondition ändern…",
            command=self._edit_customer_condition_dialog,
            state=st_pos,
        )
        menu.add_command(
            label="Produkt ändern…",
            command=self._edit_position_product_dialog,
            state=st_pos,
        )
        menu.add_separator()
        menu.add_command(
            label="+ Produkt aus Katalog hinzufügen…",
            command=self._quick_add_product,
            state=st_write,
        )
        menu.add_command(
            label="- Produkt entfernen",
            command=self._quick_remove_product,
            state=st_pos,
        )
        menu.tk_popup(event.x_root, event.y_root)

    def _quick_add_product(self) -> None:
        db_path = self._guard_write_ready()
        if db_path is None:
            return
        rec = self._selected_customer_record()
        if not rec:
            messagebox.showinfo("Hinweis", "Bitte zuerst links einen Kunden auswählen.", parent=self.winfo_toplevel())
            return

        kid = int(rec["id"])
        firma = str(rec["firma"] or f"Kunde #{kid}")
        brutto_std = bool(rec.get("brutto_aktiv", False))

        cat_items = load_catalog_items(db_path, only_active=True)
        if not cat_items:
            messagebox.showinfo(
                "Katalog leer",
                "Im Katalog sind aktuell keine aktiven Produkte/Dienstleistungen vorhanden.",
                parent=self.winfo_toplevel(),
            )
            return

        cat_by_label = {
            f"{c.code} – {c.bezeichnung} ({'DL' if c.art == 'dienstleistung' else 'Prod.'} · {c.basis_preis:.2f} €)": c
            for c in cat_items
        }
        all_labels = list(cat_by_label.keys())

        dlg = tk.Toplevel(self.winfo_toplevel())
        dlg.title(f"+ Produkt hinzufügen – {firma}")
        dlg.transient(self.winfo_toplevel())
        dlg.resizable(False, False)
        dlg.configure(bg=PALETTE["bg_app"])

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        ttk.Label(frm, text="Katalog filtern:").grid(row=0, column=0, sticky="w", pady=(0, 4), padx=(0, 8))
        v_filter = tk.StringVar()
        ent_filter = ttk.Entry(frm, textvariable=v_filter, width=42)
        ent_filter.grid(row=0, column=1, sticky="ew", pady=(0, 4))

        ttk.Label(frm, text="Produkt / DL:").grid(row=1, column=0, sticky="w", pady=4, padx=(0, 8))
        v_cat = tk.StringVar(value=all_labels[0])
        cmb_cat = ttk.Combobox(frm, textvariable=v_cat, values=all_labels, state="readonly", width=44)
        cmb_cat.grid(row=1, column=1, sticky="ew", pady=4)

        v_info = tk.StringVar(value="")
        ttk.Label(frm, textvariable=v_info, style="Muted.TLabel").grid(
            row=2, column=1, sticky="w", pady=(0, 6)
        )

        ttk.Label(frm, text="Kunde Δ% (optional):").grid(row=3, column=0, sticky="w", pady=4, padx=(0, 8))
        v_delta = tk.StringVar(value="0.00")
        ttk.Entry(frm, textvariable=v_delta, width=12, justify="right").grid(row=3, column=1, sticky="w", pady=4)

        ttk.Label(frm, text="MwSt. aktiv:").grid(row=4, column=0, sticky="w", pady=4, padx=(0, 8))
        v_brutto = tk.StringVar(value=VAT_INHERIT_OPTIONS[0])
        ttk.Combobox(frm, textvariable=v_brutto, values=VAT_INHERIT_OPTIONS, state="readonly", width=18).grid(
            row=4, column=1, sticky="w", pady=4
        )

        def update_info(*_a) -> None:
            cat = cat_by_label.get(v_cat.get())
            if not cat:
                v_info.set("")
                return
            art_txt = "Dienstleistung" if cat.art == "dienstleistung" else "Produkt"
            std_txt = "Brutto" if brutto_std else "Netto"
            v_info.set(
                f"{art_txt} · Gruppe: {cat.gruppe_code or '–'} · Basis: {cat.basis_preis:.2f} € · "
                f"MwSt.: {cat.mwst_pct:.2f}% (Kunde-Std.: {std_txt})"
            )

        def on_filter(*_a) -> None:
            needle = v_filter.get().strip().lower()
            filtered = [lbl for lbl in all_labels if needle in lbl.lower()] if needle else all_labels
            cmb_cat["values"] = filtered
            if filtered and v_cat.get() not in filtered:
                v_cat.set(filtered[0])
            elif not filtered:
                v_cat.set("")
            update_info()

        v_filter.trace_add("write", on_filter)
        v_cat.trace_add("write", update_info)
        update_info()

        def do_add() -> None:
            cat = cat_by_label.get(v_cat.get())
            if not cat:
                messagebox.showwarning("Auswahl fehlt", "Bitte ein Produkt aus dem Katalog wählen.", parent=dlg)
                return
            delta_4 = to_decimal(v_delta.get(), "0").quantize(RATE_PCT_QUANT, rounding=ROUND_HALF_UP)
            brutto_flag = _option_to_brutto_flag(v_brutto.get())
            brutto_int = None if brutto_flag is None else (1 if brutto_flag else 0)
            basis_4 = to_decimal(cat.basis_preis, "0").quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)
            mwst_2 = to_decimal(cat.mwst_pct, "0").quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
            grp_code = (cat.gruppe_code or "").strip().upper() or None

            conn = self._connect(read_only=False)
            try:
                with conn:
                    row_sort = conn.execute(
                        "SELECT COALESCE(MAX(sort_order), 0) AS mx FROM kunden_preise WHERE kunde_id=?",
                        (kid,),
                    ).fetchone()
                    next_sort = int(row_sort["mx"] or 0) + 10
                    conn.execute(
                        """
                        INSERT INTO kunden_preise(
                            kunde_id, position_label, base_price, override_mode, override_raw,
                            gruppe_code, katalog_id, katalog_preis_snapshot,
                            kunden_delta_pct, sonder_delta_prozent, mwst_pct, brutto_aktiv, sort_order
                        )
                        VALUES(?, ?, ?, 'inherit', '', ?, ?, ?, ?, 0.0, ?, ?, ?)
                        """,
                        (
                            kid,
                            cat.bezeichnung,
                            float(basis_4),
                            grp_code,
                            cat.id,
                            float(basis_4),
                            float(delta_4),
                            float(mwst_2),
                            brutto_int,
                            next_sort,
                        ),
                    )
            except Exception as exc:
                messagebox.showerror("Schreibfehler", f"Produkt konnte nicht hinzugefügt werden:\n{exc}", parent=dlg)
                return
            finally:
                conn.close()

            dlg.destroy()
            self._after_recalc()

        bbar = ttk.Frame(frm)
        bbar.grid(row=5, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(bbar, text="Abbrechen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(bbar, text="Hinzufügen", style="Primary.TButton", command=do_add).pack(side=tk.RIGHT)

        ent_filter.focus_set()
        dlg.bind("<Return>", lambda _e: do_add())
        dlg.grab_set()

    def _quick_remove_product(self) -> None:
        db_path = self._guard_write_ready()
        if db_path is None:
            return
        rec = self._selected_customer_record()
        pos = self._selected_position_record()
        if not rec or not pos:
            messagebox.showinfo(
                "Hinweis",
                "Bitte zuerst rechts eine Position auswählen, die entfernt werden soll.",
                parent=self.winfo_toplevel(),
            )
            return

        kid = int(rec["id"])
        pos_id = int(pos["id"])
        label = str(pos["label"])
        firma = str(rec["firma"] or f"Kunde #{kid}")

        if not messagebox.askyesno(
            "Produkt entfernen",
            f"Soll „{label}“ wirklich bei „{firma}“ entfernt werden?\n\n(Der Katalog selbst bleibt unverändert.)",
            parent=self.winfo_toplevel(),
        ):
            return

        conn = self._connect(read_only=False)
        try:
            with conn:
                conn.execute("DELETE FROM kunden_preise WHERE id=? AND kunde_id=?", (pos_id, kid))
        except Exception as exc:
            messagebox.showerror("Schreibfehler", f"Position konnte nicht entfernt werden:\n{exc}", parent=self.winfo_toplevel())
            return
        finally:
            conn.close()

        self._after_recalc()

    def _edit_customer_condition_dialog(self) -> None:
        db_path = self._guard_write_ready()
        if db_path is None:
            return
        rec = self._selected_customer_record()
        pos = self._selected_position_record()
        if not rec or not pos:
            messagebox.showinfo(
                "Hinweis",
                "Bitte zuerst rechts eine Position auswählen.",
                parent=self.winfo_toplevel(),
            )
            return

        kid = int(rec["id"])
        pos_id = int(pos["id"])
        firma = str(rec["firma"] or f"Kunde #{kid}")
        brutto_std = bool(rec.get("brutto_aktiv", False))

        vat_rates = load_vat_rates(db_path, only_active=True)
        vat_labels = [f"{v.rate_pct:.2f}%" for v in vat_rates] or ["19.00%", "7.00%", "0.00%"]

        dlg = tk.Toplevel(self.winfo_toplevel())
        dlg.title(f"Kundenkondition ändern – {firma}")
        dlg.transient(self.winfo_toplevel())
        dlg.resizable(False, False)
        dlg.configure(bg=PALETTE["bg_app"])

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        ttk.Label(frm, text="Position:", style="Muted.TLabel").grid(row=0, column=0, sticky="w", pady=(0, 6), padx=(0, 8))
        ttk.Label(frm, text=str(pos["label"]), font=("Segoe UI", 9, "bold")).grid(
            row=0, column=1, sticky="w", pady=(0, 6)
        )

        v_basis = tk.StringVar(value=f"{float(pos['basis']):.4f}")
        v_delta = tk.StringVar(value=f"{float(pos['delta_pct']):.4f}")
        v_brutto = tk.StringVar(value=_brutto_flag_to_option(pos["brutto_aktiv"]))
        cur_mwst = f"{float(pos['mwst_pct']):.2f}%"
        if cur_mwst not in vat_labels:
            vat_labels.append(cur_mwst)
        v_mwst = tk.StringVar(value=cur_mwst)

        ttk.Label(frm, text="Basispreis (€):").grid(row=1, column=0, sticky="w", pady=4, padx=(0, 8))
        ent_basis = ttk.Entry(frm, textvariable=v_basis, width=14, justify="right")
        ent_basis.grid(row=1, column=1, sticky="w", pady=4)

        ttk.Label(frm, text="Kunde Δ% (Zu-/Abschlag):").grid(row=2, column=0, sticky="w", pady=4, padx=(0, 8))
        ent_delta = ttk.Entry(frm, textvariable=v_delta, width=14, justify="right")
        ent_delta.grid(row=2, column=1, sticky="w", pady=4)

        ttk.Label(frm, text="MwSt. aktiv:").grid(row=3, column=0, sticky="w", pady=4, padx=(0, 8))
        ttk.Combobox(frm, textvariable=v_brutto, values=VAT_INHERIT_OPTIONS, state="readonly", width=18).grid(
            row=3, column=1, sticky="w", pady=4
        )

        ttk.Label(frm, text="MwSt.-Satz:").grid(row=4, column=0, sticky="w", pady=4, padx=(0, 8))
        cmb_mwst = ttk.Combobox(frm, textvariable=v_mwst, values=vat_labels, width=12)
        cmb_mwst.grid(row=4, column=1, sticky="w", pady=4)

        ttk.Label(
            frm,
            text=f"Kunden-Standard: {'Brutto' if brutto_std else 'Netto'}",
            style="Muted.TLabel",
        ).grid(row=5, column=1, sticky="w", pady=(2, 6))

        def sync_vat_state(*_a) -> None:
            flag = _option_to_brutto_flag(v_brutto.get())
            eff = brutto_std if flag is None else flag
            cmb_mwst.configure(state="readonly" if eff else "disabled")

        v_brutto.trace_add("write", sync_vat_state)
        sync_vat_state()

        def do_save() -> None:
            basis_4 = to_decimal(v_basis.get(), "0").quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)
            delta_4 = to_decimal(v_delta.get(), "0").quantize(RATE_PCT_QUANT, rounding=ROUND_HALF_UP)
            mwst_2 = to_decimal(v_mwst.get().replace("%", ""), "0").quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
            brutto_flag = _option_to_brutto_flag(v_brutto.get())
            brutto_int = None if brutto_flag is None else (1 if brutto_flag else 0)
            snap_val = float(basis_4) if pos.get("katalog_id") is not None else None

            conn = self._connect(read_only=False)
            try:
                with conn:
                    conn.execute(
                        """
                        UPDATE kunden_preise
                        SET base_price=?, katalog_preis_snapshot=?, kunden_delta_pct=?, mwst_pct=?, brutto_aktiv=?
                        WHERE id=? AND kunde_id=?
                        """,
                        (float(basis_4), snap_val, float(delta_4), float(mwst_2), brutto_int, pos_id, kid),
                    )
            except Exception as exc:
                messagebox.showerror("Schreibfehler", f"Konditionen konnten nicht gespeichert werden:\n{exc}", parent=dlg)
                return
            finally:
                conn.close()

            dlg.destroy()
            self._after_recalc()

        bbar = ttk.Frame(frm)
        bbar.grid(row=6, column=0, columnspan=2, sticky="e", pady=(8, 0))
        ttk.Button(bbar, text="Abbrechen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(bbar, text="Speichern", style="Primary.TButton", command=do_save).pack(side=tk.RIGHT)

        ent_delta.focus_set()
        ent_delta.selection_range(0, tk.END)
        dlg.bind("<Return>", lambda _e: do_save())
        dlg.grab_set()

    def _edit_position_product_dialog(self) -> None:
        db_path = self._guard_write_ready()
        if db_path is None:
            return
        rec = self._selected_customer_record()
        pos = self._selected_position_record()
        if not rec or not pos:
            messagebox.showinfo(
                "Hinweis",
                "Bitte zuerst rechts eine Position auswählen.",
                parent=self.winfo_toplevel(),
            )
            return

        kid = int(rec["id"])
        pos_id = int(pos["id"])
        firma = str(rec["firma"] or f"Kunde #{kid}")

        cat_items = load_catalog_items(db_path, only_active=True)
        cat_by_label = {
            f"{c.code} – {c.bezeichnung} ({'DL' if c.art == 'dienstleistung' else 'Prod.'} · {c.basis_preis:.2f} €)": c
            for c in cat_items
        }
        cat_labels = ["(Aktuelles Produkt behalten)"] + list(cat_by_label.keys())
        group_codes = [""] + [g.code for g in load_price_groups(db_path, only_active=False)]

        dlg = tk.Toplevel(self.winfo_toplevel())
        dlg.title(f"Produkt ändern – {firma}")
        dlg.transient(self.winfo_toplevel())
        dlg.resizable(False, False)
        dlg.configure(bg=PALETTE["bg_app"])

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        ttk.Label(frm, text="Aus Katalog ersetzen:").grid(row=0, column=0, sticky="w", pady=4, padx=(0, 8))
        v_cat = tk.StringVar(value=cat_labels[0])
        ttk.Combobox(frm, textvariable=v_cat, values=cat_labels, state="readonly", width=44).grid(
            row=0, column=1, sticky="ew", pady=4
        )

        v_label = tk.StringVar(value=str(pos["label"]))
        v_grp = tk.StringVar(value=str(pos["gruppe"] or ""))
        v_basis = tk.StringVar(value=f"{float(pos['basis']):.4f}")
        v_keep_cond = tk.BooleanVar(value=True)
        selected_cat_id: dict[str, Optional[int]] = {"id": pos.get("katalog_id")}
        selected_mwst: dict[str, float] = {"val": float(pos["mwst_pct"])}

        ttk.Label(frm, text="Bezeichnung:").grid(row=1, column=0, sticky="w", pady=4, padx=(0, 8))
        ttk.Entry(frm, textvariable=v_label, width=38).grid(row=1, column=1, sticky="ew", pady=4)

        ttk.Label(frm, text="Gruppe:").grid(row=2, column=0, sticky="w", pady=4, padx=(0, 8))
        ttk.Combobox(frm, textvariable=v_grp, values=group_codes, width=14).grid(row=2, column=1, sticky="w", pady=4)

        ttk.Label(frm, text="Basispreis (€):").grid(row=3, column=0, sticky="w", pady=4, padx=(0, 8))
        ttk.Entry(frm, textvariable=v_basis, width=14, justify="right").grid(row=3, column=1, sticky="w", pady=4)

        ttk.Checkbutton(
            frm,
            text="Kundenkondition (Δ% & MwSt.-Override) beibehalten",
            variable=v_keep_cond,
        ).grid(row=4, column=1, sticky="w", pady=(4, 6))

        def on_cat_change(*_a) -> None:
            cat = cat_by_label.get(v_cat.get())
            if not cat:
                return
            selected_cat_id["id"] = cat.id
            selected_mwst["val"] = float(cat.mwst_pct)
            v_label.set(cat.bezeichnung)
            v_grp.set(cat.gruppe_code or "")
            v_basis.set(f"{cat.basis_preis:.4f}")

        v_cat.trace_add("write", on_cat_change)

        def do_save() -> None:
            new_lbl = v_label.get().strip() or str(pos["label"])
            new_grp = v_grp.get().strip().upper() or None
            basis_4 = to_decimal(v_basis.get(), "0").quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)
            kat_id = selected_cat_id["id"]
            snap_val = float(basis_4) if kat_id is not None else None
            mwst_2 = to_decimal(selected_mwst["val"], "0").quantize(PCT_QUANT, rounding=ROUND_HALF_UP)

            conn = self._connect(read_only=False)
            try:
                with conn:
                    if v_keep_cond.get():
                        conn.execute(
                            """
                            UPDATE kunden_preise
                            SET position_label=?, gruppe_code=?, katalog_id=?,
                                katalog_preis_snapshot=?, base_price=?, mwst_pct=?
                            WHERE id=? AND kunde_id=?
                            """,
                            (new_lbl, new_grp, kat_id, snap_val, float(basis_4), float(mwst_2), pos_id, kid),
                        )
                    else:
                        conn.execute(
                            """
                            UPDATE kunden_preise
                            SET position_label=?, gruppe_code=?, katalog_id=?,
                                katalog_preis_snapshot=?, base_price=?,
                                kunden_delta_pct=0.0, sonder_delta_prozent=0.0, mwst_pct=?, brutto_aktiv=NULL
                            WHERE id=? AND kunde_id=?
                            """,
                            (new_lbl, new_grp, kat_id, snap_val, float(basis_4), float(mwst_2), pos_id, kid),
                        )
            except Exception as exc:
                messagebox.showerror("Schreibfehler", f"Produkt konnte nicht geändert werden:\n{exc}", parent=dlg)
                return
            finally:
                conn.close()

            dlg.destroy()
            self._after_recalc()

        bbar = ttk.Frame(frm)
        bbar.grid(row=5, column=0, columnspan=2, sticky="e", pady=(8, 0))
        ttk.Button(bbar, text="Abbrechen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(bbar, text="Speichern", style="Primary.TButton", command=do_save).pack(side=tk.RIGHT)

        dlg.bind("<Return>", lambda _e: do_save())
        dlg.grab_set()

    def _toggle_detail_panel(self) -> None:
        if self._detail_visible:
            self.paned.forget(self.detail_panel)
            self._detail_visible = False
            self.btn_toggle_detail.configure(text="Details einblenden")
        else:
            self.paned.add(self.detail_panel, weight=3)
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
            self.pos_box.configure(text="Produkte & Dienstleistungen")
            self.pos_tree.delete(*self.pos_tree.get_children())
            return
        try:
            kid = int(sel[0])
        except ValueError:
            return

        rec = next((r for r in self._rows if int(r["id"]) == kid), None)
        if not rec:
            return

        plz = str(rec.get("plz") or "").strip()
        ort = str(rec.get("ort") or "").strip()
        ort_txt = " ".join(p for p in (plz, ort) if p) or "–"
        mail_txt = str(rec.get("mail") or "").strip() or "– (fehlt)"
        brutto_std = bool(rec.get("brutto_aktiv", False))

        self._detail_vars["kunde"].set(str(rec["firma"] or "–"))
        self._detail_vars["ort"].set(ort_txt)
        self._detail_vars["mail"].set(mail_txt)
        self._detail_vars["mwst_std"].set("Brutto" if brutto_std else "Netto")

        prev_pos_sel = self.pos_tree.selection()
        positions = self._positions_by_kunde.get(kid, [])
        self.pos_box.configure(text=f"Produkte & Dienstleistungen ({len(positions)})")
        self.pos_tree.delete(*self.pos_tree.get_children())
        for pos in positions:
            art_disp = "DL" if pos["art"] == "dienstleistung" else "Produkt"
            basis_val = float(pos["basis"])
            delta_val = float(pos["delta_pct"])
            pos_brutto = pos["brutto_aktiv"]
            eff_brutto = brutto_std if pos_brutto is None else bool(pos_brutto)
            mwst_pct = float(pos["mwst_pct"])
            mwst_txt = f"{mwst_pct:.2f}% (Brutto)" if eff_brutto else "Netto"
            self.pos_tree.insert(
                "",
                tk.END,
                iid=str(pos["id"]),
                values=(
                    str(pos["label"]),
                    art_disp,
                    str(pos["gruppe"] or "–"),
                    f"{basis_val:.2f}",
                    f"{delta_val:+.2f}%",
                    mwst_txt,
                ),
            )
        if prev_pos_sel and self.pos_tree.exists(prev_pos_sel[0]):
            self.pos_tree.selection_set(prev_pos_sel[0])

        db_path = self.get_db_path()
        if not db_path or not Path(db_path).exists():
            self._detail_vars["rabatte"].set("–")
            self._detail_vars["skonto"].set("–")
            self._detail_vars["historie"].set("–")
            return

        rab_list: list[str] = []
        skonto_list: list[str] = []
        try:
            groups = load_customer_discount_groups(Path(db_path), kid)
            for g in groups:
                entry_txt = f"{g.name} (-{g.prozent} %)"
                if str(g.typ or "").upper() == "SKONTO":
                    skonto_list.append(entry_txt)
                else:
                    rab_list.append(entry_txt)
        except Exception:
            pass
        self._detail_vars["rabatte"].set(", ".join(rab_list) if rab_list else "keine")
        self._detail_vars["skonto"].set(", ".join(skonto_list) if skonto_list else "keines")

        hist_txt = "keine Buchung"
        conn = self._connect(read_only=True)
        try:
            tbls = {str(r["name"]) for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
            if "preis_historie" in tbls:
                h_cols = {str(r["name"]) for r in conn.execute("PRAGMA table_info(preis_historie)").fetchall()}
                date_expr = "erstellt_am" if "erstellt_am" in h_cols else "'' AS erstellt_am"
                h_row = conn.execute(
                    f"SELECT jahr, {date_expr} FROM preis_historie WHERE kunde_id=? ORDER BY id DESC LIMIT 1",
                    (kid,),
                ).fetchone()
                if h_row:
                    jahr_str = str(h_row["jahr"] or "").strip()
                    date_str = _format_db_date(h_row["erstellt_am"])
                    parts = [p for p in (jahr_str, date_str) if p]
                    hist_txt = " · ".join(parts) if parts else "vorhanden"
        except Exception:
            pass
        finally:
            conn.close()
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

    def _load_positions_cache(self, conn: sqlite3.Connection) -> dict[int, list[dict[str, object]]]:
        grouped: dict[int, list[dict[str, object]]] = {}
        tbls = {str(r["name"]) for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        if "kunden_preise" not in tbls:
            return grouped

        kp_cols = {str(r["name"]) for r in conn.execute("PRAGMA table_info(kunden_preise)").fetchall()}
        has_kat = "katalog" in tbls and "katalog_id" in kp_cols
        has_pg = "preis_gruppen" in tbls and "gruppe_code" in kp_cols

        grp_expr = "kp.gruppe_code" if "gruppe_code" in kp_cols else "NULL AS gruppe_code"
        kat_id_expr = "kp.katalog_id" if "katalog_id" in kp_cols else "NULL AS katalog_id"
        snap_expr = (
            "COALESCE(kp.katalog_preis_snapshot, kp.base_price, 0)"
            if "katalog_preis_snapshot" in kp_cols
            else "COALESCE(kp.base_price, 0)"
        )
        delta_expr = "COALESCE(kp.kunden_delta_pct, 0)" if "kunden_delta_pct" in kp_cols else "0"
        sonder_expr = "COALESCE(kp.sonder_delta_prozent, 0)" if "sonder_delta_prozent" in kp_cols else "0"
        mwst_expr = "COALESCE(kp.mwst_pct, 0)" if "mwst_pct" in kp_cols else "0"
        brutto_expr = "kp.brutto_aktiv" if "brutto_aktiv" in kp_cols else "NULL"

        kat_art_expr = "k.art AS kat_art" if has_kat else "NULL AS kat_art"
        kat_grp_expr = "k.gruppe_code AS kat_grp" if has_kat else "NULL AS kat_grp"
        pg_art_expr = "pg.art AS pg_art" if has_pg else "NULL AS pg_art"

        joins = []
        if has_kat:
            joins.append("LEFT JOIN katalog k ON k.id = kp.katalog_id")
        if has_pg:
            joins.append("LEFT JOIN preis_gruppen pg ON UPPER(pg.code) = UPPER(kp.gruppe_code)")
        join_sql = "\n".join(joins)

        rows = conn.execute(
            f"""
            SELECT kp.id,
                   kp.kunde_id,
                   COALESCE(kp.position_label, 'Position') AS position_label,
                   {grp_expr},
                   {kat_id_expr},
                   {snap_expr} AS basis_preis,
                   {delta_expr} AS delta_pct,
                   {sonder_expr} AS sonder_delta_prozent,
                   {mwst_expr} AS mwst_pct,
                   {brutto_expr} AS brutto_aktiv,
                   {kat_art_expr},
                   {kat_grp_expr},
                   {pg_art_expr}
            FROM kunden_preise kp
            {join_sql}
            ORDER BY kp.kunde_id, kp.sort_order, kp.id
            """
        ).fetchall()

        for r in rows:
            kid = int(r["kunde_id"])
            grp_code = str(r["gruppe_code"] or r["kat_grp"] or "").strip().upper()
            art = _classify_position_art(r["kat_art"], r["pg_art"], grp_code)
            brutto_raw = r["brutto_aktiv"]
            grouped.setdefault(kid, []).append(
                {
                    "id": int(r["id"]),
                    "katalog_id": int(r["katalog_id"]) if r["katalog_id"] is not None else None,
                    "label": str(r["position_label"] or "Position"),
                    "art": art,
                    "gruppe": grp_code,
                    "basis": float(r["basis_preis"] or 0.0),
                    "delta_pct": float(r["delta_pct"] or 0.0),
                    "sonder_delta_prozent": float(r["sonder_delta_prozent"] or 0.0),
                    "mwst_pct": float(r["mwst_pct"] or 0.0),
                    "brutto_aktiv": None if brutto_raw is None else bool(brutto_raw),
                }
            )
        return grouped

    def reload_data(self) -> None:
        db_path = self.get_db_path()
        if db_path is None or not Path(db_path).exists():
            self._rows = []
            self._positions_by_kunde = {}
            self._render_tree()
            return

        is_ro = bool(self.get_read_only()) if callable(self.get_read_only) else False
        conn = self._connect(read_only=is_ro)
        try:
            if not is_ro:
                with conn:
                    ensure_price_schema(conn)
            cols = {str(r["name"]) for r in conn.execute("PRAGMA table_info(kunden)").fetchall()}
            person_expr = "COALESCE(person, '')" if "person" in cols else "''"
            plz_expr = "COALESCE(plz, '')" if "plz" in cols else "''"
            ort_expr = "COALESCE(ort, '')" if "ort" in cols else "''"
            if "mail" in cols and "email" in cols:
                mail_expr = "COALESCE(NULLIF(TRIM(mail), ''), NULLIF(TRIM(email), ''), '')"
            elif "mail" in cols:
                mail_expr = "COALESCE(mail, '')"
            elif "email" in cols:
                mail_expr = "COALESCE(email, '')"
            else:
                mail_expr = "''"
            brutto_expr = "COALESCE(brutto_aktiv, 0)" if "brutto_aktiv" in cols else "0"
            steig_expr = "COALESCE(steigerung_prozent, 0)" if "steigerung_prozent" in cols else "0"
            alt_expr = "COALESCE(alter_preis, 0)" if "alter_preis" in cols else "0"
            neu_expr = "COALESCE(neuer_preis, 0)" if "neuer_preis" in cols else "0"
            diff_expr = "COALESCE(differenz, 0)" if "differenz" in cols else "0"
            klasse_expr = "COALESCE(klasse_code, '')" if "klasse_code" in cols else "''"

            rows = conn.execute(
                f"""
                SELECT id,
                       COALESCE(firma, '') AS firma,
                       {person_expr} AS person,
                       {plz_expr} AS plz,
                       {ort_expr} AS ort,
                       {mail_expr} AS mail,
                       {brutto_expr} AS brutto_aktiv,
                       {klasse_expr} AS klasse,
                       {alt_expr} AS alt_preis,
                       {steig_expr} AS steigerung,
                       {neu_expr} AS neuer_preis,
                       {diff_expr} AS differenz
                FROM kunden
                ORDER BY firma COLLATE NOCASE, id
                """
            ).fetchall()
            self._positions_by_kunde = self._load_positions_cache(conn)
        finally:
            conn.close()

        self._rows = []
        for r in rows:
            kid = int(r["id"])
            positions = self._positions_by_kunde.get(kid, [])
            prod_cnt = sum(1 for p in positions if p["art"] != "dienstleistung")
            dl_cnt = sum(1 for p in positions if p["art"] == "dienstleistung")
            self._rows.append(
                {
                    "id": kid,
                    "firma": str(r["firma"]),
                    "person": str(r["person"]),
                    "plz": str(r["plz"]),
                    "ort": str(r["ort"]),
                    "mail": str(r["mail"]),
                    "brutto_aktiv": bool(r["brutto_aktiv"]),
                    "prod_cnt": prod_cnt,
                    "dl_cnt": dl_cnt,
                    "klasse": str(r["klasse"]),
                    "alt": float(r["alt_preis"] or 0.0),
                    "steigerung": float(r["steigerung"] or 0.0),
                    "neu": float(r["neuer_preis"] or 0.0),
                    "diff": float(r["differenz"] or 0.0),
                }
            )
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
            if needle:
                haystack = f"{r['firma']} {r['person']} {r['ort']} {kid}".lower()
                if needle not in haystack:
                    continue

            disp = {
                "firma": str(r["firma"]),
                "person": str(r["person"]),
                "prod_cnt": str(int(r["prod_cnt"])),
                "dl_cnt": str(int(r["dl_cnt"])),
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
            numeric_cols = {"prod_cnt", "dl_cnt"}

            def sort_key(entry: tuple[dict[str, object], dict[str, str], list[str]]):
                rec, disp, _ = entry
                if sort_col in numeric_cols:
                    try:
                        return Decimal(str(rec.get(sort_col, "0")))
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
                    disp["firma"],
                    disp["person"],
                    disp["prod_cnt"],
                    disp["dl_cnt"],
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
                "sonder_delta_prozent": str(it.sonder_delta_prozent),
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
```[cite: 10]

Damit hast du jetzt alle drei Dateien komplett beisammen. Wenn beim Testen oder Bauen noch was hakt, sag einfach Bescheid!
