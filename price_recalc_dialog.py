from __future__ import annotations

import csv
import inspect
import os
import re
import sqlite3
import tkinter as tk
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from tkinter import messagebox, ttk
from types import SimpleNamespace
from typing import Callable, Optional

from db_core import connect_sqlite
from price_calc_engine import (
    CustomerPriceItem,
    PriceGroup,
    QualityTier,
    compute_item_effective_pct,
    compute_item_new_price_decimal,
    ensure_price_schema,
    load_customer_prices,
    load_price_groups,
    to_decimal,
)

BANNER_BG = "#d97706"
BANNER_FG = "#ffffff"

MODE_TO_DE = {
    "inherit": "Gruppen- / Stufen-Standard",
    "pct": "Fester %",
    "ratio": "Anteil / Bruch",
}
DE_TO_MODE = {v: k for k, v in MODE_TO_DE.items()}

AMPEL_STYLES = {
    "green": {"bg": "#15803d", "active": "#166534", "fg": "#ffffff"},
    "yellow": {"bg": "#b45309", "active": "#92400e", "fg": "#ffffff"},
    "red": {"bg": "#b91c1c", "active": "#991b1b", "fg": "#ffffff"},
}


def _make_quality_tier(
    code: str,
    label: str,
    mode: str = "inherit",
    value_raw: str = "",
    sort_order: int = 0,
):
    try:
        params = inspect.signature(QualityTier).parameters
        kwargs = {}
        if "code" in params:
            kwargs["code"] = code
        if "label" in params:
            kwargs["label"] = label
        if "mode" in params:
            kwargs["mode"] = mode
        if "value_raw" in params:
            kwargs["value_raw"] = value_raw
        if "sort_order" in params:
            kwargs["sort_order"] = sort_order
        return QualityTier(**kwargs)
    except Exception:
        return SimpleNamespace(
            code=code,
            label=label,
            mode=mode,
            value_raw=value_raw,
            sort_order=sort_order,
        )


def _tier_value_raw(tier: object) -> str:
    for attr in ("value_raw", "raw_value", "wert", "value_pct"):
        if hasattr(tier, attr):
            val = getattr(tier, attr)
            if val is not None:
                return str(val)
    return ""


class _HoverTooltip:
    def __init__(self, widget: tk.Misc) -> None:
        self.widget = widget
        self.tip: Optional[tk.Toplevel] = None
        self.text = ""
        widget.bind("<Enter>", self._show, add="+")
        widget.bind("<Leave>", self._hide, add="+")

    def set_text(self, text: str) -> None:
        self.text = text
        if self.tip is not None:
            for child in self.tip.winfo_children():
                if isinstance(child, tk.Label):
                    child.configure(text=text)

    def _show(self, _event: tk.Event) -> None:
        if not self.text or self.tip is not None:
            return
        x = self.widget.winfo_rootx()
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
        tip = tk.Toplevel(self.widget)
        tip.wm_overrideredirect(True)
        tip.wm_geometry(f"+{x}+{y}")
        lbl = tk.Label(
            tip,
            text=self.text,
            background="#1f2937",
            foreground="#f9fafb",
            relief=tk.SOLID,
            borderwidth=1,
            padx=8,
            pady=5,
            justify=tk.LEFT,
            font=("Segoe UI", 9),
        )
        lbl.pack()
        self.tip = tip

    def _hide(self, _event: tk.Event) -> None:
        if self.tip is not None:
            self.tip.destroy()
            self.tip = None


class TreeviewHeaderFilter:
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
            if col == "chk":
                continue
            self.tree.heading(col, text=f"{headers[col]} ▾", command=lambda c=col: self.open_menu(c))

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
        label = f"Alle Filter löschen ({cnt})" if cnt > 0 else "Alle Filter löschen"
        for btn in self._reset_buttons:
            btn.configure(text=label, state=state)

    def _update_headers(self) -> None:
        for col in self.columns:
            if col == "chk":
                continue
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
        ent = ttk.Entry(frm, textvariable=var, width=28)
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


class _CustomerPreviewRow:
    def __init__(
        self,
        kunde_id: int,
        extern_key: str,
        firma: str,
        person: str,
        ort: str,
        klasse_code: int,
        tier_code: str,
        kunden_preis: Decimal,
        alter_preis: Decimal,
        neuer_preis: Decimal,
        differenz: Decimal,
        sendung_aktiv: int,
        pos_count: int = 0,
        changed_pos_count: int = 0,
    ) -> None:
        self.kunde_id = kunde_id
        self.extern_key = extern_key
        self.firma = firma
        self.person = person
        self.ort = ort
        self.klasse_code = klasse_code
        self.tier_code = tier_code
        self.kunden_preis = kunden_preis
        self.alter_preis = alter_preis
        self.neuer_preis = neuer_preis
        self.differenz = differenz
        self.sendung_aktiv = sendung_aktiv
        self.pos_count = pos_count
        self.changed_pos_count = changed_pos_count


class PriceRecalcDialog(tk.Toplevel):
    def __init__(
        self,
        parent: tk.Misc,
        db_path: Path,
        default_tarif_pct: Optional[float] = None,
        target_year: Optional[str] = None,
        on_completed: Optional[Callable[[], None]] = None,
        on_positions_for_doc: Optional[Callable[[int, list[CustomerPriceItem]], None]] = None,
    ) -> None:
        super().__init__(parent)
        self.db_path = Path(db_path)
        self._init_tarif_pct = default_tarif_pct
        self._init_target_year = (target_year or "").strip()
        self.on_completed = on_completed
        self.on_positions_for_doc = on_positions_for_doc

        self.title("Neuberechnung Preise !!!Achtung!!!")
        self.transient(parent)
        self.geometry("1180x760")
        self.minsize(880, 560)

        self.rows_data: list[_CustomerPreviewRow] = []
        self.filtered_rows: list[_CustomerPreviewRow] = []
        self.checked_vars: dict[int, tk.BooleanVar] = {}
        self.pass_vars: dict[int, tk.BooleanVar] = {}
        self.tiers_cache: list = []
        self.groups_cache: list[PriceGroup] = []
        self.group_rate_vars: dict[str, tk.StringVar] = {}
        self.prices_map: dict[int, list[CustomerPriceItem]] = {}
        self._start_state = "yellow"
        self._start_reason = "Noch nicht geprüft."

        self._build_ui()
        self.deiconify()
        self.lift()
        self.update_idletasks()
        self.update()

        try:
            self._ensure_schema_ready()
            self._load_groups_and_build_inputs()
            self._refresh_from_db(keep_checks=False)
        except Exception as exc:
            self.status_var.set(f"Fehler beim Initialisieren: {exc}")
            self._refresh_start_ampel()
            messagebox.showerror(
                "Fehler beim Öffnen",
                f"Neuberechnung konnte nicht vollständig geladen werden:\n{exc}",
                parent=self,
            )

        self.after(20, self._focus_dialog)

    def _focus_dialog(self) -> None:
        if not self.winfo_exists():
            return
        try:
            self.lift()
            self.focus_force()
            self.grab_set()
        except tk.TclError:
            pass
        self.update_idletasks()

    def _open_db(self, read_only: bool = False) -> sqlite3.Connection:
        return connect_sqlite(self.db_path, read_only=read_only)

    def _ensure_schema_ready(self) -> None:
        conn = self._open_db(read_only=False)
        try:
            with conn:
                ensure_price_schema(conn)
        finally:
            conn.close()

    def _load_all_customer_prices_map(self) -> dict[int, list[CustomerPriceItem]]:
        grouped: dict[int, list[CustomerPriceItem]] = {}
        conn = self._open_db(read_only=True)
        try:
            cols = {str(r["name"]) for r in conn.execute("PRAGMA table_info(kunden_preise)").fetchall()}
            grp_expr = "gruppe_code" if "gruppe_code" in cols else "NULL AS gruppe_code"
            rows = conn.execute(
                f"""
                SELECT id, kunde_id, position_label, base_price, override_mode, override_raw,
                       {grp_expr}, sort_order
                FROM kunden_preise
                ORDER BY kunde_id, sort_order, id
                """
            ).fetchall()
            for r in rows:
                kid = int(r["kunde_id"])
                grp_raw = r["gruppe_code"]
                grp_code = str(grp_raw).strip().upper() if grp_raw else None
                grouped.setdefault(kid, []).append(
                    CustomerPriceItem(
                        id=int(r["id"]),
                        kunde_id=kid,
                        position_label=str(r["position_label"] or "Position"),
                        base_price=to_decimal(r["base_price"], "0"),
                        override_mode=str(r["override_mode"] or "inherit"),
                        override_raw=str(r["override_raw"] or ""),
                        sort_order=int(r["sort_order"] or 0),
                        gruppe_code=grp_code,
                    )
                )
        finally:
            conn.close()
        return grouped

    def _save_customer_prices_direct(self, kunde_id: int, items: list[CustomerPriceItem]) -> None:
        conn = self._open_db(read_only=False)
        try:
            with conn:
                conn.execute("DELETE FROM kunden_preise WHERE kunde_id=?", (kunde_id,))
                for idx, it in enumerate(items, start=1):
                    sort_val = int(it.sort_order or idx * 10)
                    grp_code = (it.gruppe_code or "").strip().upper() or None
                    conn.execute(
                        """
                        INSERT INTO kunden_preise(
                            kunde_id, position_label, base_price, last_base_price,
                            override_mode, override_raw, gruppe_code, sort_order
                        )
                        VALUES(?, ?, ?, NULL, ?, ?, ?, ?)
                        """,
                        (
                            kunde_id,
                            str(it.position_label or f"Position {idx}"),
                            float(it.base_price),
                            str(it.override_mode or "inherit"),
                            str(it.override_raw or ""),
                            grp_code,
                            sort_val,
                        ),
                    )
        finally:
            conn.close()

    def _build_ui(self) -> None:
        banner = tk.Frame(self, bg=BANNER_BG, padx=12, pady=7)
        banner.pack(fill=tk.X)
        tk.Label(
            banner,
            text="ACHTUNG: Neuberechnung & Buchung – Direkte Prozentsätze pro PG/DG (Decimal, Rundung am Ende).",
            bg=BANNER_BG,
            fg=BANNER_FG,
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill=tk.X)

        row1 = ttk.Frame(self, padding=(10, 8, 10, 4))
        row1.pack(fill=tk.X)

        ttk.Label(row1, text="Zieljahr:").pack(side=tk.LEFT)
        default_year = self._init_target_year if re.fullmatch(r"\d{4}", self._init_target_year) else str(datetime.now().year + 1)
        self.v_year = tk.StringVar(value=default_year)
        ttk.Entry(row1, textvariable=self.v_year, width=7).pack(side=tk.LEFT, padx=(4, 10))

        ttk.Label(row1, text="Fallback ohne Gruppe (%):").pack(side=tk.LEFT)
        init_fallback = "0.0" if self._init_tarif_pct is None else str(self._init_tarif_pct)
        self.v_tariff = tk.StringVar(value=init_fallback)
        ttk.Entry(row1, textvariable=self.v_tariff, width=8).pack(side=tk.LEFT, padx=(4, 10))

        ttk.Button(row1, text="Aktualisieren", command=lambda: self._refresh_from_db(keep_checks=True)).pack(
            side=tk.LEFT, padx=(0, 6)
        )
        ttk.Button(row1, text="Vorschau", command=self._recalc_preview).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(row1, text="Geänderte vormerken", command=self._bookmark_changed_customers).pack(
            side=tk.LEFT, padx=(0, 6)
        )

        opts_btn = ttk.Menubutton(row1, text="Optionen ▾")
        opts_menu = tk.Menu(opts_btn, tearoff=False)
        opts_menu.add_command(label="PG / DG-Gruppen verwalten…", command=self._open_groups_dialog)
        opts_menu.add_command(label="Qualitäts-Kompass…", command=self._open_compass_dialog)
        opts_menu.add_command(label="Bestandspreise (1–40+)…", command=self._open_customer_prices_dialog)
        opts_menu.add_separator()
        opts_menu.add_command(label="Gefilterte markieren", command=lambda: self._set_filtered_checks(True))
        opts_menu.add_command(label="Gefilterte abwählen", command=lambda: self._set_filtered_checks(False))
        opts_menu.add_separator()
        opts_menu.add_command(label="Markierte: Weiterreichen Ja", command=lambda: self._bulk_set_pass(True))
        opts_menu.add_command(label="Markierte: Weiterreichen Nein", command=lambda: self._bulk_set_pass(False))
        opts_btn["menu"] = opts_menu
        opts_btn.pack(side=tk.LEFT)

        self.btn_clear_filters = ttk.Button(row1, text="Alle Filter löschen")
        self.btn_clear_filters.pack(side=tk.RIGHT)

        self.v_year.trace_add("write", lambda *_a: self._refresh_start_ampel())
        self.v_tariff.trace_add("write", lambda *_a: self._refresh_start_ampel())

        self.groups_bar = ttk.LabelFrame(self, text="Gruppen-Prozentsätze (direkt, z. B. 1.5663 / 2.4563)", padding=(10, 4, 10, 6))
        self.groups_bar.pack(fill=tk.X, padx=10, pady=(0, 4))
        self._groups_inner = ttk.Frame(self.groups_bar)
        self._groups_inner.pack(fill=tk.X)

        row2 = ttk.Frame(self, padding=(10, 2, 10, 6))
        row2.pack(fill=tk.X)

        ttk.Button(row2, text="Gefilterte ☑", command=lambda: self._set_filtered_checks(True)).pack(
            side=tk.LEFT, padx=(0, 4)
        )
        ttk.Button(row2, text="Auswahl ☐", command=lambda: self._set_filtered_checks(False)).pack(
            side=tk.LEFT, padx=(0, 10)
        )

        ttk.Button(row2, text="Weiterreichen Ja", command=lambda: self._bulk_set_pass(True)).pack(
            side=tk.LEFT, padx=(0, 4)
        )
        ttk.Button(row2, text="Weiterreichen Nein", command=lambda: self._bulk_set_pass(False)).pack(
            side=tk.LEFT, padx=(0, 12)
        )

        ttk.Label(row2, text="Stufe (Masse):").pack(side=tk.LEFT)
        self.v_bulk_tier = tk.StringVar(value="")
        self.cmb_bulk_tier = ttk.Combobox(row2, textvariable=self.v_bulk_tier, state="readonly", width=20)
        self.cmb_bulk_tier.pack(side=tk.LEFT, padx=(4, 4))
        ttk.Button(row2, text="Anwenden", command=self._bulk_set_tier).pack(side=tk.LEFT)

        style = AMPEL_STYLES["yellow"]
        self.start_btn = tk.Button(
            row2,
            text="Start",
            command=self._run_four_phase,
            bg=style["bg"],
            activebackground=style["active"],
            fg=style["fg"],
            activeforeground=style["fg"],
            relief=tk.FLAT,
            padx=16,
            pady=4,
            font=("Segoe UI", 9, "bold"),
            cursor="hand2",
        )
        self.start_btn.pack(side=tk.RIGHT, padx=(8, 0))
        self.start_tooltip = _HoverTooltip(self.start_btn)

        ttk.Button(row2, text="Schließen", command=self.destroy).pack(side=tk.RIGHT)

        pane = ttk.PanedWindow(self, orient=tk.VERTICAL)
        pane.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 4))

        wrap = ttk.Frame(pane)
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(0, weight=1)

        cols = ["chk", "id", "firma", "person", "ort", "klasse", "stufe", "pos", "alt", "neu", "diff", "aktiv", "weiter"]
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="browse")
        headers = {
            "chk": "☑",
            "id": "ID",
            "firma": "Firma",
            "person": "Person",
            "ort": "Ort",
            "klasse": "Kl.",
            "stufe": "Stufe",
            "pos": "Pos. (Δ)",
            "alt": "Alt (€)",
            "neu": "Neu (€)",
            "diff": "Diff (€)",
            "aktiv": "Aktiv",
            "weiter": "Weiterreichen",
        }
        widths = {
            "chk": 42,
            "id": 65,
            "firma": 215,
            "person": 140,
            "ort": 120,
            "klasse": 60,
            "stufe": 150,
            "pos": 90,
            "alt": 90,
            "neu": 90,
            "diff": 85,
            "aktiv": 65,
            "weiter": 105,
        }
        for c in cols:
            self.tree.heading(c, text=headers[c])
            anchor = tk.CENTER if c == "chk" else (tk.E if c in ("alt", "neu", "diff") else tk.W)
            self.tree.column(c, width=widths[c], anchor=anchor, stretch=False)

        self.header_filter = TreeviewHeaderFilter(
            tree=self.tree,
            columns=cols,
            headers=headers,
            text_columns={"id", "firma", "person", "ort", "alt", "neu", "diff"},
            on_change=self._apply_filters,
        )
        self.header_filter.register_reset_button(self.btn_clear_filters)
        self.btn_clear_filters.configure(command=self.header_filter.clear_all)

        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<<TreeviewSelect>>", lambda _e: self._render_positions_panel())
        self.tree.bind("<Button-1>", self._on_tree_click)
        self.tree.bind("<Button-3>", self._on_tree_context_menu)

        ysb = ttk.Scrollbar(wrap, orient=tk.VERTICAL, command=self.tree.yview)
        xsb = ttk.Scrollbar(wrap, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        pane.add(wrap, weight=3)

        pos_box = ttk.LabelFrame(pane, text="Positionen des gewählten Kunden (für Dokument-Übernahme)", padding=6)
        pos_box.columnconfigure(0, weight=1)
        pos_box.rowconfigure(1, weight=1)

        pos_top = ttk.Frame(pos_box)
        pos_top.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        self.pos_info_var = tk.StringVar(value="Kein Kunde ausgewählt.")
        ttk.Label(pos_top, textvariable=self.pos_info_var, foreground="#444444").pack(side=tk.LEFT)
        ttk.Button(pos_top, text="Positionen bearbeiten…", command=self._open_customer_prices_dialog).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(pos_top, text="Geänderte ins Dokument…", command=self._send_changed_positions_to_doc).pack(
            side=tk.RIGHT
        )

        pcols = ("nr", "label", "grp", "base", "mode", "raw", "eff", "new", "diff", "status")
        self.pos_tree = ttk.Treeview(pos_box, columns=pcols, show="headings", height=5, selectmode="browse")
        self.pos_tree.tag_configure("changed_pos", background="#fef3c7", foreground="#78350f")
        for c, h, w in (
            ("nr", "#", 40),
            ("label", "Position / Dienstleistung", 210),
            ("grp", "Gruppe", 85),
            ("base", "Basis (€)", 90),
            ("mode", "Modus", 145),
            ("raw", "% / Bruch", 85),
            ("eff", "Eff. %", 85),
            ("new", "Neu (€)", 90),
            ("diff", "Diff (€)", 85),
            ("status", "Änderung", 100),
        ):
            self.pos_tree.heading(c, text=h)
            self.pos_tree.column(c, width=w, anchor=tk.E if c in ("base", "eff", "new", "diff") else tk.W)
        self.pos_tree.grid(row=1, column=0, sticky="nsew")

        pysb = ttk.Scrollbar(pos_box, orient=tk.VERTICAL, command=self.pos_tree.yview)
        self.pos_tree.configure(yscrollcommand=pysb.set)
        pysb.grid(row=1, column=1, sticky="ns")
        pane.add(pos_box, weight=1)

        self.status_var = tk.StringVar(value="Bereit.")
        ttk.Label(self, textvariable=self.status_var, padding=(10, 2, 10, 8), foreground="#444444").pack(
            anchor=tk.W
        )

    def _load_groups_and_build_inputs(self) -> None:
        prev_vals = {k: v.get() for k, v in self.group_rate_vars.items()}
        self.groups_cache = load_price_groups(self.db_path, only_active=True)
        self.group_rate_vars.clear()

        for child in self._groups_inner.winfo_children():
            child.destroy()

        if not self.groups_cache:
            ttk.Label(self._groups_inner, text="Keine aktiven PG/DG-Gruppen vorhanden.").pack(side=tk.LEFT)
            return

        col_idx = 0
        for grp in self.groups_cache:
            code = grp.code.strip().upper()
            initial = prev_vals.get(code, f"{grp.default_pct}")
            var = tk.StringVar(value=initial)
            var.trace_add("write", lambda *_a: self._refresh_start_ampel())
            self.group_rate_vars[code] = var

            art_tag = "PG" if grp.art == "produkt" else "DG"
            ttk.Label(self._groups_inner, text=f"{code} ({art_tag}):").grid(
                row=0, column=col_idx * 2, sticky="w", padx=(0 if col_idx == 0 else 8, 2)
            )
            ttk.Entry(self._groups_inner, textvariable=var, width=8).grid(
                row=0, column=col_idx * 2 + 1, sticky="w"
            )
            col_idx += 1

        ttk.Button(self._groups_inner, text="Gruppen…", command=self._open_groups_dialog).grid(
            row=0, column=col_idx * 2, sticky="e", padx=(14, 0)
        )

    def _current_group_rates_pct(self) -> dict[str, Decimal]:
        rates: dict[str, Decimal] = {}
        for code, var in self.group_rate_vars.items():
            rates[code.strip().upper()] = to_decimal(var.get(), "0")
        return rates

    def _changed_items_for_row(
        self,
        row: _CustomerPreviewRow,
        tariff: Decimal,
        tier: object,
        group_rates: Optional[dict[str, Decimal]] = None,
    ) -> list[CustomerPriceItem]:
        rates = group_rates if group_rates is not None else self._current_group_rates_pct()
        changed: list[CustomerPriceItem] = []
        for it in self.prices_map.get(row.kunde_id, []):
            eff = compute_item_effective_pct(it, tier, tariff, group_rates_pct=rates)
            neu = compute_item_new_price_decimal(it.base_price, eff)
            if (neu - it.base_price) != Decimal("0.00"):
                changed.append(it)
        return changed

    def _bookmark_changed_customers(self) -> None:
        if not self.on_positions_for_doc:
            messagebox.showinfo("Hinweis", "Kein Versand-Puffer an diesen Dialog angebunden.", parent=self)
            return
        checked = self._checked_rows()
        pool = checked if checked else list(self.rows_data)
        tariff = to_decimal(self.v_tariff.get(), "0")
        tiers = self._tiers_map()
        rates = self._current_group_rates_pct()

        bookmarked = 0
        for r in pool:
            tier = tiers.get(r.tier_code) or _make_quality_tier(code=r.tier_code, label=r.tier_code)
            changed_items = self._changed_items_for_row(r, tariff, tier, group_rates=rates)
            if r.differenz != Decimal("0.00") or changed_items:
                self.on_positions_for_doc(r.kunde_id, changed_items)
                bookmarked += 1

        if bookmarked == 0:
            messagebox.showinfo("Hinweis", "Keine geänderten Kunden zum Vormerken gefunden.", parent=self)
            return

        scope = "markierten" if checked else "allen"
        self.status_var.set(f"{bookmarked} geänderte Kunden ({scope}) für Preis-Serienbrief vorgemerkt.")
        messagebox.showinfo(
            "Vorgemerkt",
            f"{bookmarked} geänderte Kunde(n) wurden in den Preisänderungs-Puffer übernommen.",
            parent=self,
        )

    def _row_to_display_dict(self, r: _CustomerPreviewRow) -> dict[str, str]:
        tiers = self._tiers_map()
        tier_obj = tiers.get(r.tier_code)
        tier_label = str(getattr(tier_obj, "label", r.tier_code)) if tier_obj else r.tier_code
        weiter_txt = "Ja" if (self.pass_vars.get(r.kunde_id) and self.pass_vars[r.kunde_id].get()) else "Nein"
        pos_txt = f"{r.pos_count} ({r.changed_pos_count} Δ)" if r.pos_count else "-"
        return {
            "id": str(r.kunde_id),
            "firma": r.firma or r.extern_key,
            "person": r.person,
            "ort": r.ort,
            "klasse": str(r.klasse_code),
            "stufe": tier_label,
            "pos": pos_txt,
            "alt": f"{r.alter_preis:.2f}",
            "neu": f"{r.neuer_preis:.2f}",
            "diff": f"{r.differenz:+.2f}",
            "aktiv": "Ja" if r.sendung_aktiv else "Nein",
            "weiter": weiter_txt,
        }

    def _refresh_from_db(self, keep_checks: bool = True) -> None:
        self.configure(cursor="watch")
        try:
            prev_checked = {k: v.get() for k, v in self.checked_vars.items()} if keep_checks else {}
            prev_pass = {k: v.get() for k, v in self.pass_vars.items()} if keep_checks else {}
            self._load_groups_and_build_inputs()
            self._load_tiers()
            self._sync_tier_combos()
            self._load_customers(prev_checked, prev_pass)
            self._recalc_preview()
        finally:
            self.configure(cursor="")

    def _sync_tier_combos(self) -> None:
        labels = [f"{getattr(t, 'label', getattr(t, 'code', ''))}" for t in self.tiers_cache]
        self.cmb_bulk_tier["values"] = labels
        if labels and self.v_bulk_tier.get() not in labels:
            self.v_bulk_tier.set(labels[0])

    def _evaluate_start_readiness(self) -> tuple[str, str]:
        errors: list[str] = []
        warnings: list[str] = []

        year_raw = self.v_year.get().strip()
        if not re.fullmatch(r"\d{4}", year_raw):
            errors.append("Zieljahr muss eine 4-stellige Zahl sein (z. B. 2027).")
        else:
            year_val = int(year_raw)
            current_year = datetime.now().year
            if year_val < current_year:
                warnings.append(f"Zieljahr {year_val} liegt in der Vergangenheit.")
            elif year_val == current_year:
                warnings.append(f"Zieljahr {year_val} entspricht dem laufenden Jahr.")

        tariff_raw = self.v_tariff.get().strip().replace(",", ".")
        if not re.fullmatch(r"[+-]?\d+(\.\d+)?", tariff_raw):
            errors.append("Fallback ohne Gruppe (%) enthält ungültige Zeichen.")
        else:
            try:
                tariff_val = Decimal(tariff_raw)
                if tariff_val < Decimal("-100") or tariff_val > Decimal("500"):
                    errors.append("Fallback ohne Gruppe (%) liegt außerhalb (-100 bis 500).")
            except InvalidOperation:
                errors.append("Fallback ohne Gruppe (%) ist keine gültige Zahl.")

        for code, var in self.group_rate_vars.items():
            raw = var.get().strip().replace(",", ".")
            if not raw:
                continue
            if not re.fullmatch(r"[+-]?\d+(\.\d+)?", raw):
                errors.append(f"Gruppe {code} hat einen ungültigen Prozentwert.")

        if not self.rows_data:
            errors.append("Keine Kundendaten geladen.")
        else:
            selected_count = sum(
                1 for r in self.rows_data if self.pass_vars.get(r.kunde_id) and self.pass_vars[r.kunde_id].get()
            )
            if selected_count == 0:
                warnings.append("Kein Kunde auf „Weiterreichen: Ja“ gesetzt – es wird nichts gebucht.")

        if errors:
            return "red", "Blockiert (Rot):\n• " + "\n• ".join(errors)
        if warnings:
            return "yellow", "Hinweis (Gelb – Start möglich):\n• " + "\n• ".join(warnings)
        return "green", "Bereit (Grün): Alle Angaben sind gültig und vollständig."

    def _refresh_start_ampel(self) -> None:
        state, reason = self._evaluate_start_readiness()
        self._start_state = state
        self._start_reason = reason
        style = AMPEL_STYLES.get(state, AMPEL_STYLES["yellow"])
        self.start_btn.configure(
            bg=style["bg"],
            activebackground=style["active"],
            fg=style["fg"],
            activeforeground=style["fg"],
        )
        self.start_tooltip.set_text(reason)

    def _tiers_map(self) -> dict[str, object]:
        return {str(getattr(t, "code", "")): t for t in self.tiers_cache}

    def _label_to_tier_code(self, label: str) -> Optional[str]:
        for t in self.tiers_cache:
            code = str(getattr(t, "code", ""))
            lbl = str(getattr(t, "label", code))
            if lbl == label or code == label:
                return code
        return None

    def _load_tiers(self) -> None:
        conn = self._open_db(read_only=True)
        try:
            rows = conn.execute(
                "SELECT code, label, mode, value_raw, sort_order FROM qualitaets_stufen ORDER BY sort_order, code"
            ).fetchall()
            self.tiers_cache = [
                _make_quality_tier(
                    code=str(r["code"]),
                    label=str(r["label"]),
                    mode=str(r["mode"] or "inherit"),
                    value_raw=str(r["value_raw"] or ""),
                    sort_order=int(r["sort_order"] or 0),
                )
                for r in rows
            ]
        finally:
            conn.close()

    def _load_customers(
        self,
        prev_checked: Optional[dict[int, bool]] = None,
        prev_pass: Optional[dict[int, bool]] = None,
    ) -> None:
        prev_checked = prev_checked or {}
        prev_pass = prev_pass or {}
        conn = self._open_db(read_only=True)
        try:
            rows = conn.execute(
                """
                SELECT id, extern_key, firma, person, ort, klasse_code, qualitaet_code,
                       alter_preis, neuer_preis, differenz, sendung_aktiv
                FROM kunden
                ORDER BY firma COLLATE NOCASE, id
                """
            ).fetchall()
        finally:
            conn.close()

        self.rows_data.clear()
        self.checked_vars.clear()
        self.pass_vars.clear()
        for r in rows:
            kid = int(r["id"])
            k_preis = to_decimal(r["alter_preis"], "0")
            row = _CustomerPreviewRow(
                kunde_id=kid,
                extern_key=str(r["extern_key"] or ""),
                firma=str(r["firma"] or ""),
                person=str(r["person"] or ""),
                ort=str(r["ort"] or ""),
                klasse_code=int(r["klasse_code"] or 1),
                tier_code=str(r["qualitaet_code"] or "PREMIUM"),
                kunden_preis=k_preis,
                alter_preis=k_preis,
                neuer_preis=to_decimal(r["neuer_preis"], "0"),
                differenz=to_decimal(r["differenz"], "0"),
                sendung_aktiv=int(r["sendung_aktiv"] or 0),
            )
            self.rows_data.append(row)
            self.checked_vars[kid] = tk.BooleanVar(value=prev_checked.get(kid, False))
            self.pass_vars[kid] = tk.BooleanVar(value=prev_pass.get(kid, False))

    def _selected_row(self) -> Optional[_CustomerPreviewRow]:
        sel = self.tree.selection()
        if not sel:
            return None
        kid = int(sel[0])
        for r in self.rows_data:
            if r.kunde_id == kid:
                return r
        return None

    def _checked_rows(self) -> list[_CustomerPreviewRow]:
        return [r for r in self.rows_data if self.checked_vars.get(r.kunde_id) and self.checked_vars[r.kunde_id].get()]

    def _set_filtered_checks(self, enabled: bool) -> None:
        for r in self.filtered_rows:
            var = self.checked_vars.get(r.kunde_id)
            if var:
                var.set(enabled)
        self._render_tree()
        self._refresh_start_ampel()

    def _bulk_set_pass(self, enabled: bool) -> None:
        targets = self._checked_rows()
        if not targets:
            messagebox.showinfo(
                "Keine Markierung",
                "Bitte vorn über die Checkboxen (oder „Gefilterte ☑“) zuerst Kunden markieren.",
                parent=self,
            )
            return
        for r in targets:
            self.pass_vars[r.kunde_id].set(enabled)
        self._apply_filters()
        self.status_var.set(f"{len(targets)} markierte Kunden auf Weiterreichen={'Ja' if enabled else 'Nein'} gesetzt.")

    def _bulk_set_tier(self) -> None:
        targets = self._checked_rows()
        if not targets:
            messagebox.showinfo(
                "Keine Markierung",
                "Bitte vorn über die Checkboxen zuerst die Kunden markieren, deren Stufe geändert werden soll.",
                parent=self,
            )
            return
        target_code = self._label_to_tier_code(self.v_bulk_tier.get().strip())
        if not target_code:
            return
        conn = self._open_db(read_only=False)
        try:
            with conn:
                for r in targets:
                    conn.execute("UPDATE kunden SET qualitaet_code=? WHERE id=?", (target_code, r.kunde_id))
                    r.tier_code = target_code
        finally:
            conn.close()
        self._recalc_preview()
        self.status_var.set(f"Stufe für {len(targets)} markierte Kunden auf „{self.v_bulk_tier.get()}“ gesetzt.")

    def _set_row_tier(self, row: _CustomerPreviewRow, tier_code: str) -> None:
        conn = self._open_db(read_only=False)
        try:
            with conn:
                conn.execute("UPDATE kunden SET qualitaet_code=? WHERE id=?", (tier_code, row.kunde_id))
        finally:
            conn.close()
        row.tier_code = tier_code
        self._recalc_preview()

    def _recalc_preview(self) -> None:
        self.configure(cursor="watch")
        try:
            fallback_pct = to_decimal(self.v_tariff.get(), "0")
            rates = self._current_group_rates_pct()
            tiers = self._tiers_map()
            self.prices_map = self._load_all_customer_prices_map()

            for r in self.rows_data:
                tier = tiers.get(r.tier_code) or _make_quality_tier(code=r.tier_code, label=r.tier_code)
                items = self.prices_map.get(r.kunde_id, [])
                r.pos_count = len(items)
                changed_cnt = 0
                pos_old_sum = Decimal("0.00")
                pos_new_sum = Decimal("0.00")

                for it in items:
                    eff = compute_item_effective_pct(it, tier, fallback_pct, group_rates_pct=rates)
                    neu_it = compute_item_new_price_decimal(it.base_price, eff)
                    pos_old_sum += it.base_price
                    pos_new_sum += neu_it
                    if (neu_it - it.base_price) != Decimal("0.00"):
                        changed_cnt += 1

                r.changed_pos_count = changed_cnt
                r.alter_preis = r.kunden_preis.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

                if items:
                    r.neuer_preis = pos_new_sum.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                else:
                    dummy = CustomerPriceItem(
                        id=None,
                        kunde_id=r.kunde_id,
                        position_label="Basis",
                        base_price=r.alter_preis,
                        override_mode="inherit",
                        override_raw="",
                        sort_order=10,
                    )
                    eff = compute_item_effective_pct(dummy, tier, fallback_pct, group_rates_pct=rates)
                    r.neuer_preis = compute_item_new_price_decimal(r.alter_preis, eff)

                r.differenz = (r.neuer_preis - r.alter_preis).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

            self._apply_filters()
        finally:
            self.configure(cursor="")

    def _apply_filters(self) -> None:
        out = [r for r in self.rows_data if self.header_filter.matches(self._row_to_display_dict(r))]

        sort_col = self.header_filter.sort_col
        if sort_col:
            numeric_cols = {"id", "klasse", "alt", "neu", "diff"}

            def sort_key(r: _CustomerPreviewRow):
                val = self._row_to_display_dict(r).get(sort_col, "")
                if sort_col in numeric_cols:
                    try:
                        return Decimal(val.replace("+", ""))
                    except Exception:
                        return Decimal("0")
                return val.lower()

            out.sort(key=sort_key, reverse=self.header_filter.sort_desc)

        self.filtered_rows = out
        self._render_tree()
        self._refresh_start_ampel()
        checked_cnt = len(self._checked_rows())
        pass_cnt = sum(1 for r in self.rows_data if self.pass_vars.get(r.kunde_id) and self.pass_vars[r.kunde_id].get())
        self.status_var.set(
            f"Angezeigt: {len(self.filtered_rows)} / {len(self.rows_data)} Kunden · "
            f"Markiert: {checked_cnt} · Weiterreichen Ja: {pass_cnt}"
        )

    def _render_tree(self) -> None:
        prev_sel = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        for r in self.filtered_rows:
            d = self._row_to_display_dict(r)
            chk_txt = "☑" if (self.checked_vars.get(r.kunde_id) and self.checked_vars[r.kunde_id].get()) else "☐"
            self.tree.insert(
                "",
                tk.END,
                iid=str(r.kunde_id),
                values=(
                    chk_txt,
                    d["id"],
                    d["firma"],
                    d["person"],
                    d["ort"],
                    d["klasse"],
                    d["stufe"],
                    d["pos"],
                    d["alt"],
                    d["neu"],
                    d["diff"],
                    d["aktiv"],
                    d["weiter"],
                ),
            )
        if prev_sel and self.tree.exists(prev_sel[0]):
            self.tree.selection_set(prev_sel[0])
        elif self.filtered_rows:
            self.tree.selection_set(str(self.filtered_rows[0].kunde_id))
        self._render_positions_panel()

    def _render_positions_panel(self) -> None:
        self.pos_tree.delete(*self.pos_tree.get_children())
        row = self._selected_row()
        if not row:
            self.pos_info_var.set("Kein Kunde ausgewählt.")
            return

        fallback_pct = to_decimal(self.v_tariff.get(), "0")
        rates = self._current_group_rates_pct()
        tier = self._tiers_map().get(row.tier_code) or _make_quality_tier(code=row.tier_code, label=row.tier_code)
        items = self.prices_map.get(row.kunde_id, [])
        if not items:
            self.pos_info_var.set(
                f"{row.firma or row.extern_key}: Keine Einzelpositionen in kunden_preise (Kopfpreis {row.alter_preis:.2f} €)."
            )
            return

        changed_total = 0
        for idx, it in enumerate(items, start=1):
            eff = compute_item_effective_pct(it, tier, fallback_pct, group_rates_pct=rates)
            neu = compute_item_new_price_decimal(it.base_price, eff)
            diff = (neu - it.base_price).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            is_changed = diff != Decimal("0.00")
            if is_changed:
                changed_total += 1
            self.pos_tree.insert(
                "",
                tk.END,
                values=(
                    idx,
                    it.position_label,
                    it.gruppe_code or "-",
                    f"{it.base_price:.2f}",
                    MODE_TO_DE.get(it.override_mode, it.override_mode),
                    it.override_raw,
                    f"{eff:.4f}%",
                    f"{neu:.2f}",
                    f"{diff:+.2f}",
                    "Geändert" if is_changed else "Unverändert",
                ),
                tags=("changed_pos",) if is_changed else (),
            )

        self.pos_info_var.set(
            f"{row.firma or row.extern_key}: {len(items)} Position(en) · {changed_total} geändert"
        )

    def _send_changed_positions_to_doc(self) -> None:
        row = self._selected_row()
        if not row:
            return
        fallback_pct = to_decimal(self.v_tariff.get(), "0")
        rates = self._current_group_rates_pct()
        tier = self._tiers_map().get(row.tier_code) or _make_quality_tier(code=row.tier_code, label=row.tier_code)
        changed = self._changed_items_for_row(row, fallback_pct, tier, group_rates=rates)

        if not changed:
            messagebox.showinfo("Hinweis", "Bei diesem Kunden gibt es aktuell keine geänderten Positionen.", parent=self)
            return

        if self.on_positions_for_doc:
            self.on_positions_for_doc(row.kunde_id, changed)
        summary = "\n".join(f"• {it.position_label} ({it.base_price:.2f} €)" for it in changed[:12])
        messagebox.showinfo(
            "Dokument-Positionen",
            f"{len(changed)} geänderte Position(en) für {row.firma} vorgemerkt:\n\n{summary}",
            parent=self,
        )

    def _on_tree_click(self, event: tk.Event) -> None:
        if self.tree.identify_region(event.x, event.y) != "cell":
            return
        if self.tree.identify_column(event.x) != "#1":
            return
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        kid = int(iid)
        var = self.checked_vars.get(kid)
        if var:
            var.set(not var.get())
            self._render_tree()

    def _on_tree_context_menu(self, event: tk.Event) -> None:
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        self.tree.selection_set(iid)
        self._render_positions_panel()
        row = self._selected_row()
        if not row:
            return

        menu = tk.Menu(self, tearoff=False)
        pvar = self.pass_vars[row.kunde_id]
        menu.add_command(
            label="Weiterreichen: Nein" if pvar.get() else "Weiterreichen: Ja",
            command=lambda: (pvar.set(not pvar.get()), self._apply_filters()),
        )
        menu.add_command(label="Bestandspreise (1–40+)…", command=self._open_customer_prices_dialog)
        menu.add_command(label="Geänderte Positionen ins Dokument…", command=self._send_changed_positions_to_doc)

        if self.tiers_cache:
            tier_menu = tk.Menu(menu, tearoff=False)
            for t in self.tiers_cache:
                code = str(getattr(t, "code", ""))
                lbl = str(getattr(t, "label", code))
                tier_menu.add_command(label=lbl, command=lambda c=code: self._set_row_tier(row, c))
            menu.add_cascade(label="Stufe setzen", menu=tier_menu)

        menu.tk_popup(event.x_root, event.y_root)

    def _open_groups_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Produkt- & Dienstleistungsgruppen (PG / DG)")
        dlg.transient(self)
        dlg.geometry("760x360")

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)

        cols = ("code", "name", "art", "pct", "aktiv")
        tree = ttk.Treeview(frm, columns=cols, show="headings", height=10)
        for c, h, w in (
            ("code", "Code", 110),
            ("name", "Bezeichnung", 260),
            ("art", "Art", 130),
            ("pct", "Standard %", 120),
            ("aktiv", "Aktiv", 80),
        ):
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor=tk.W)
        tree.pack(fill=tk.BOTH, expand=True)

        all_groups = load_price_groups(self.db_path, only_active=False)
        for g in all_groups:
            tree.insert("", tk.END, iid=g.code, values=(g.code, g.name, g.art, str(g.default_pct), "Ja" if g.aktiv else "Nein"))

        edit_frm = ttk.Frame(frm, padding=(0, 8, 0, 0))
        edit_frm.pack(fill=tk.X)

        v_code = tk.StringVar()
        v_name = tk.StringVar()
        v_art = tk.StringVar(value="produkt")
        v_pct = tk.StringVar(value="0.0000")
        v_aktiv = tk.BooleanVar(value=True)

        ttk.Entry(edit_frm, textvariable=v_code, width=10).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Entry(edit_frm, textvariable=v_name, width=24).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Combobox(edit_frm, textvariable=v_art, values=["produkt", "dienstleistung"], state="readonly", width=15).pack(
            side=tk.LEFT, padx=(0, 4)
        )
        ttk.Entry(edit_frm, textvariable=v_pct, width=12).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Checkbutton(edit_frm, text="Aktiv", variable=v_aktiv).pack(side=tk.LEFT, padx=(0, 8))

        def on_sel(_e=None) -> None:
            sel = tree.selection()
            if not sel:
                return
            vals = tree.item(sel[0], "values")
            v_code.set(vals[0])
            v_name.set(vals[1])
            v_art.set(vals[2])
            v_pct.set(vals[3])
            v_aktiv.set(vals[4] == "Ja")

        tree.bind("<<TreeviewSelect>>", on_sel)

        def save_group() -> None:
            code = v_code.get().strip().upper()
            if not code:
                return
            name = v_name.get().strip() or code
            art = v_art.get().strip() or "dienstleistung"
            pct_dec = to_decimal(v_pct.get(), "0")
            aktiv_int = 1 if v_aktiv.get() else 0
            conn = self._open_db(read_only=False)
            try:
                with conn:
                    conn.execute(
                        """
                        INSERT INTO preis_gruppen(code, name, art, default_pct, aktiv, sort_order)
                        VALUES(?, ?, ?, ?, ?, 50)
                        ON CONFLICT(code) DO UPDATE SET
                            name=excluded.name, art=excluded.art,
                            default_pct=excluded.default_pct, aktiv=excluded.aktiv
                        """,
                        (code, name, art, float(pct_dec), aktiv_int),
                    )
            finally:
                conn.close()
            dlg.destroy()
            self._refresh_from_db(keep_checks=True)

        ttk.Button(edit_frm, text="Speichern", command=save_group).pack(side=tk.RIGHT)
        ttk.Button(edit_frm, text="Schließen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(0, 4))
        dlg.grab_set()

    def _open_compass_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Qualitäts-Kompass")
        dlg.transient(self)
        dlg.geometry("760x360")

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)

        cols = ("code", "label", "mode", "raw")
        tree = ttk.Treeview(frm, columns=cols, show="headings", height=10)
        for c, h, w in (
            ("code", "Code", 130),
            ("label", "Bezeichnung", 240),
            ("mode", "Modus", 160),
            ("raw", "% / Bruch", 130),
        ):
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor=tk.W)
        tree.pack(fill=tk.BOTH, expand=True)

        for t in self.tiers_cache:
            code = str(getattr(t, "code", ""))
            label = str(getattr(t, "label", code))
            mode = str(getattr(t, "mode", "inherit"))
            raw = _tier_value_raw(t)
            tree.insert("", tk.END, iid=code, values=(code, label, MODE_TO_DE.get(mode, mode), raw))

        edit_frm = ttk.Frame(frm, padding=(0, 8, 0, 0))
        edit_frm.pack(fill=tk.X)

        v_code = tk.StringVar()
        v_label = tk.StringVar()
        v_mode_de = tk.StringVar(value=MODE_TO_DE["pct"])
        v_raw = tk.StringVar()

        ttk.Entry(edit_frm, textvariable=v_code, width=14).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Entry(edit_frm, textvariable=v_label, width=24).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Combobox(
            edit_frm, textvariable=v_mode_de, values=list(MODE_TO_DE.values()), state="readonly", width=16
        ).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Entry(edit_frm, textvariable=v_raw, width=10).pack(side=tk.LEFT, padx=(0, 8))

        def on_sel(_e=None) -> None:
            sel = tree.selection()
            if not sel:
                return
            vals = tree.item(sel[0], "values")
            v_code.set(vals[0])
            v_label.set(vals[1])
            v_mode_de.set(vals[2])
            v_raw.set(vals[3])

        tree.bind("<<TreeviewSelect>>", on_sel)

        def save_tier() -> None:
            code = v_code.get().strip().upper()
            if not code:
                return
            label = v_label.get().strip() or code
            mode = DE_TO_MODE.get(v_mode_de.get(), "inherit")
            raw = v_raw.get().strip()
            pct_val = float(to_decimal(raw, "0"))
            conn = self._open_db(read_only=False)
            try:
                with conn:
                    conn.execute(
                        """
                        INSERT INTO qualitaets_stufen(code, label, mode, value_raw, value_pct, sort_order)
                        VALUES(?, ?, ?, ?, ?, 50)
                        ON CONFLICT(code) DO UPDATE SET
                            label=excluded.label, mode=excluded.mode,
                            value_raw=excluded.value_raw, value_pct=excluded.value_pct
                        """,
                        (code, label, mode, raw, pct_val),
                    )
            finally:
                conn.close()
            dlg.destroy()
            self._refresh_from_db(keep_checks=True)

        ttk.Button(edit_frm, text="Speichern", command=save_tier).pack(side=tk.RIGHT)
        ttk.Button(edit_frm, text="Schließen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(0, 4))
        dlg.grab_set()

    def _open_customer_prices_dialog(self) -> None:
        row = self._selected_row()
        if not row:
            messagebox.showinfo("Hinweis", "Bitte zuerst einen Kunden in der Tabelle auswählen.", parent=self)
            return

        fallback_pct = to_decimal(self.v_tariff.get(), "0")
        rates = self._current_group_rates_pct()
        tier = self._tiers_map().get(row.tier_code) or _make_quality_tier(code=row.tier_code, label=row.tier_code)
        group_codes = [""] + [g.code for g in load_price_groups(self.db_path, only_active=False)]

        items = [
            CustomerPriceItem(
                id=it.id,
                kunde_id=it.kunde_id,
                position_label=it.position_label,
                base_price=it.base_price,
                override_mode=it.override_mode,
                override_raw=it.override_raw,
                sort_order=it.sort_order,
                gruppe_code=it.gruppe_code,
            )
            for it in load_customer_prices(self.db_path, row.kunde_id)
        ]

        dlg = tk.Toplevel(self)
        dlg.title(f"Bestandspreise (1–40+) – {row.firma or row.extern_key}")
        dlg.transient(self)
        dlg.geometry("940x440")
        dlg.minsize(800, 360)

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(2, weight=1)

        top = ttk.Frame(frm)
        top.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        ttk.Label(top, text="Bezeichnung:").pack(side=tk.LEFT)
        v_lbl = tk.StringVar(value="Basispreis")
        ttk.Entry(top, textvariable=v_lbl, width=18).pack(side=tk.LEFT, padx=(4, 8))

        ttk.Label(top, text="Gruppe:").pack(side=tk.LEFT)
        v_grp = tk.StringVar(value="")
        ttk.Combobox(top, textvariable=v_grp, values=group_codes, width=9).pack(side=tk.LEFT, padx=(4, 8))

        ttk.Label(top, text="Preis (€):").pack(side=tk.LEFT)
        v_price = tk.StringVar(value=f"{row.kunden_preis:.2f}")
        ttk.Entry(top, textvariable=v_price, width=10).pack(side=tk.LEFT, padx=(4, 8))

        ttk.Label(top, text="Modus:").pack(side=tk.LEFT)
        v_mode_de = tk.StringVar(value=MODE_TO_DE["inherit"])
        ttk.Combobox(
            top, textvariable=v_mode_de, values=list(MODE_TO_DE.values()), state="readonly", width=18
        ).pack(side=tk.LEFT, padx=(4, 8))

        ttk.Label(top, text="% / Bruch:").pack(side=tk.LEFT)
        v_raw = tk.StringVar(value="")
        ttk.Entry(top, textvariable=v_raw, width=10).pack(side=tk.LEFT, padx=(4, 0))

        btns = ttk.Frame(frm)
        btns.grid(row=1, column=0, sticky="ew", pady=(0, 8))

        cols = ("idx", "label", "grp", "base", "mode", "raw", "eff", "new")
        tree = ttk.Treeview(frm, columns=cols, show="headings", height=8)
        for c, h, w in (
            ("idx", "#", 45),
            ("label", "Bezeichnung", 190),
            ("grp", "Gruppe", 85),
            ("base", "Basis (€)", 95),
            ("mode", "Modus", 145),
            ("raw", "% / Bruch", 95),
            ("eff", "Eff. %", 95),
            ("new", "Neu (€)", 95),
        ):
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor=tk.E if c in ("base", "eff", "new") else tk.W)
        tree.grid(row=2, column=0, sticky="nsew")

        def refresh_tree() -> None:
            tree.delete(*tree.get_children())
            for i, it in enumerate(items, start=1):
                eff = compute_item_effective_pct(it, tier, fallback_pct, group_rates_pct=rates)
                neu = compute_item_new_price_decimal(it.base_price, eff)
                tree.insert(
                    "",
                    tk.END,
                    iid=str(i - 1),
                    values=(
                        i,
                        it.position_label,
                        it.gruppe_code or "-",
                        f"{it.base_price:.2f}",
                        MODE_TO_DE.get(it.override_mode, it.override_mode),
                        it.override_raw,
                        f"{eff:.4f}%",
                        f"{neu:.2f}",
                    ),
                )

        def on_select(_e=None) -> None:
            sel = tree.selection()
            if not sel:
                return
            it = items[int(sel[0])]
            v_lbl.set(it.position_label)
            v_grp.set(it.gruppe_code or "")
            v_price.set(f"{it.base_price:.2f}")
            v_mode_de.set(MODE_TO_DE.get(it.override_mode, MODE_TO_DE["inherit"]))
            v_raw.set(it.override_raw)

        tree.bind("<<TreeviewSelect>>", on_select)
        refresh_tree()

        def current_mode_code() -> str:
            return DE_TO_MODE.get(v_mode_de.get(), "inherit")

        def add_pos() -> None:
            grp_val = v_grp.get().strip().upper() or None
            items.append(
                CustomerPriceItem(
                    id=None,
                    kunde_id=row.kunde_id,
                    position_label=v_lbl.get().strip() or f"Position {len(items) + 1}",
                    base_price=to_decimal(v_price.get()).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
                    override_mode=current_mode_code(),
                    override_raw=v_raw.get().strip(),
                    sort_order=(len(items) + 1) * 10,
                    gruppe_code=grp_val,
                )
            )
            refresh_tree()

        def update_pos() -> None:
            sel = tree.selection()
            if not sel:
                return
            it = items[int(sel[0])]
            it.position_label = v_lbl.get().strip() or it.position_label
            it.gruppe_code = v_grp.get().strip().upper() or None
            it.base_price = to_decimal(v_price.get()).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            it.override_mode = current_mode_code()
            it.override_raw = v_raw.get().strip()
            refresh_tree()

        def del_pos() -> None:
            sel = tree.selection()
            if not sel:
                return
            items.pop(int(sel[0]))
            refresh_tree()

        def save_all() -> None:
            sel = tree.selection()
            if sel:
                idx = int(sel[0])
                if 0 <= idx < len(items):
                    it = items[idx]
                    it.position_label = v_lbl.get().strip() or it.position_label
                    it.gruppe_code = v_grp.get().strip().upper() or None
                    it.base_price = to_decimal(v_price.get()).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    it.override_mode = current_mode_code()
                    it.override_raw = v_raw.get().strip()
            try:
                self._save_customer_prices_direct(row.kunde_id, items)
                dlg.destroy()
                self._recalc_preview()
                if self.on_completed:
                    self.on_completed()
            except Exception as exc:
                messagebox.showerror("Schreibfehler", f"Positionen konnten nicht gespeichert werden:\n{exc}", parent=dlg)

        ttk.Button(btns, text="+ Hinzufügen", command=add_pos).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(btns, text="Aktualisieren", command=update_pos).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(btns, text="- Entfernen", command=del_pos).pack(side=tk.LEFT)
        ttk.Button(btns, text="Abbrechen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="Speichern", command=save_all).pack(side=tk.RIGHT)
        dlg.grab_set()

    def _run_four_phase(self) -> None:
        self._refresh_start_ampel()
        if self._start_state == "red":
            messagebox.showerror("Start blockiert", self._start_reason, parent=self)
            return

        selected = [r for r in self.rows_data if self.pass_vars.get(r.kunde_id) and self.pass_vars[r.kunde_id].get()]
        if not selected:
            messagebox.showinfo("Hinweis", "Bitte mindestens einen Kunden auf „Weiterreichen: Ja“ setzen.", parent=self)
            return

        expected_pin = datetime.now().strftime("%d%m%y")
        pin_dlg = tk.Toplevel(self)
        pin_dlg.title("Admin-Guard (TTMMJJ)")
        pin_dlg.transient(self)
        pin_dlg.resizable(False, False)

        frm = ttk.Frame(pin_dlg, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frm, text="Bitte Tages-PIN (TTMMJJ) eingeben:").pack(anchor=tk.W, pady=(0, 6))
        v_pin = tk.StringVar()
        ent = ttk.Entry(frm, textvariable=v_pin, show="*", width=16)
        ent.pack(anchor=tk.W, pady=(0, 10))
        ent.focus_set()

        approved = {"ok": False}

        def check_pin() -> None:
            if v_pin.get().strip() == expected_pin:
                approved["ok"] = True
                pin_dlg.destroy()
            else:
                messagebox.showerror("Falscher PIN", "Die TTMMJJ-PIN stimmt nicht.", parent=pin_dlg)

        ttk.Button(frm, text="Bestätigen", command=check_pin).pack(side=tk.RIGHT)
        ttk.Button(frm, text="Abbrechen", command=pin_dlg.destroy).pack(side=tk.RIGHT, padx=(0, 6))
        ent.bind("<Return>", lambda _e: check_pin())
        pin_dlg.grab_set()
        pin_dlg.wait_window()

        if not approved["ok"]:
            return

        backup_dir = Path(os.environ.get("TEMP", ".")) / "DokuDings" / "precalc_backup"
        backup_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_file = backup_dir / f"precalc_min_{stamp}.csv"

        try:
            with backup_file.open("w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerow(["kunde_id", "alter_preis", "neuer_preis", "differenz", "qualitaet_code"])
                for r in selected:
                    writer.writerow([r.kunde_id, f"{r.alter_preis:.2f}", f"{r.neuer_preis:.2f}", f"{r.differenz:.2f}", r.tier_code])
        except Exception as exc:
            messagebox.showerror("Backup fehlgeschlagen", f"Konnte Backup nicht schreiben:\n{exc}", parent=self)
            return

        try:
            jahr = int(self.v_year.get().strip())
        except ValueError:
            jahr = datetime.now().year + 1

        fallback_pct = to_decimal(self.v_tariff.get(), "0")
        rates = self._current_group_rates_pct()
        tiers = self._tiers_map()

        eff_rows: list[tuple[_CustomerPreviewRow, float]] = []
        for r in selected:
            tier = tiers.get(r.tier_code) or _make_quality_tier(code=r.tier_code, label=r.tier_code)
            dummy = CustomerPriceItem(
                id=None,
                kunde_id=r.kunde_id,
                position_label="Basis",
                base_price=r.alter_preis,
                override_mode="inherit",
                override_raw="",
                sort_order=10,
            )
            eff = compute_item_effective_pct(dummy, tier, fallback_pct, group_rates_pct=rates)
            eff_rows.append((r, float(eff)))

        conn = self._open_db(read_only=False)
        try:
            with conn:
                for r, eff_val in eff_rows:
                    conn.execute(
                        """
                        UPDATE kunden
                        SET alter_preis=?, neuer_preis=?, differenz=?, qualitaet_code=?
                        WHERE id=?
                        """,
                        (float(r.alter_preis), float(r.neuer_preis), float(r.differenz), r.tier_code, r.kunde_id),
                    )
                    conn.execute(
                        """
                        INSERT INTO preis_historie(kunde_id, jahr, klasse_code, basis_preis, neuer_preis, prozent_angewendet, quelle)
                        VALUES(?,?,?,?,?,?,?)
                        """,
                        (
                            r.kunde_id,
                            jahr,
                            r.klasse_code,
                            float(r.alter_preis),
                            float(r.neuer_preis),
                            eff_val,
                            "precalc_4phase",
                        ),
                    )
        except Exception as exc:
            messagebox.showerror("Schreibfehler", f"Konnte nicht in die Datenbank schreiben:\n{exc}", parent=self)
            return
        finally:
            conn.close()

        self.status_var.set(f"4/4 abgeschlossen · Backup: {backup_file.name}")
        self._refresh_start_ampel()
        if self.on_completed:
            self.on_completed()
        messagebox.showinfo(
            "Abgeschlossen",
            f"{len(selected)} Kunde(n) für {jahr} gebucht.\nBackup: {backup_file}",
            parent=self,
        )
