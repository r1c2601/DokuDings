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
    CALC_EUR_QUANT,
    CatalogItem,
    CustomerPriceItem,
    EUR_QUANT,
    PriceGroup,
    QualityTier,
    RATE_PCT_QUANT,
    VatRate,
    compute_position_pricing_decimal,
    ensure_price_schema,
    load_catalog_items,
    load_customer_prices,
    load_price_groups,
    load_vat_rates,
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

VAT_INHERIT_OPTIONS = ["Kunde (Standard)", "Ja", "Nein"]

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
        brutto_aktiv: bool = False,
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
        self.brutto_aktiv = brutto_aktiv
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
        self.geometry("1200x770")
        self.minsize(900, 560)

        self.rows_data: list[_CustomerPreviewRow] = []
        self.filtered_rows: list[_CustomerPreviewRow] = []
        self.checked_vars: dict[int, tk.BooleanVar] = {}
        self.pass_vars: dict[int, tk.BooleanVar] = {}
        self.tiers_cache: list = []
        self.groups_cache: list[PriceGroup] = []
        self.vat_cache: list[VatRate] = []
        self.catalog_cache: list[CatalogItem] = []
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
            kat_expr = "katalog_id" if "katalog_id" in cols else "NULL AS katalog_id"
            snap_expr = "katalog_preis_snapshot" if "katalog_preis_snapshot" in cols else "NULL AS katalog_preis_snapshot"
            delta_expr = "kunden_delta_pct" if "kunden_delta_pct" in cols else "0 AS kunden_delta_pct"
            mwst_expr = "mwst_pct" if "mwst_pct" in cols else "0 AS mwst_pct"
            brutto_expr = "brutto_aktiv" if "brutto_aktiv" in cols else "NULL AS brutto_aktiv"
            rows = conn.execute(
                f"""
                SELECT id, kunde_id, position_label, base_price, override_mode, override_raw,
                       {grp_expr}, {kat_expr}, {snap_expr}, {delta_expr}, {mwst_expr}, {brutto_expr},
                       sort_order
                FROM kunden_preise
                ORDER BY kunde_id, sort_order, id
                """
            ).fetchall()
            for r in rows:
                kid = int(r["kunde_id"])
                grp_code = str(r["gruppe_code"]).strip().upper() if r["gruppe_code"] else None
                kat_id = int(r["katalog_id"]) if r["katalog_id"] is not None else None
                snap = (
                    to_decimal(r["katalog_preis_snapshot"], "0").quantize(
                        CALC_EUR_QUANT, rounding=ROUND_HALF_UP
                    )
                    if r["katalog_preis_snapshot"] is not None
                    else None
                )
                brutto_raw = r["brutto_aktiv"]
                brutto_flag = None if brutto_raw is None else bool(brutto_raw)
                grouped.setdefault(kid, []).append(
                    CustomerPriceItem(
                        id=int(r["id"]),
                        kunde_id=kid,
                        position_label=str(r["position_label"] or "Position"),
                        base_price=to_decimal(r["base_price"], "0").quantize(
                            CALC_EUR_QUANT, rounding=ROUND_HALF_UP
                        ),
                        override_mode=str(r["override_mode"] or "inherit"),
                        override_raw=str(r["override_raw"] or ""),
                        sort_order=int(r["sort_order"] or 0),
                        gruppe_code=grp_code,
                        katalog_id=kat_id,
                        katalog_preis_snapshot=snap,
                        kunden_delta_pct=to_decimal(r["kunden_delta_pct"], "0"),
                        mwst_pct=to_decimal(r["mwst_pct"], "0"),
                        brutto_aktiv=brutto_flag,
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
                    brutto_int = None if it.brutto_aktiv is None else (1 if it.brutto_aktiv else 0)
                    snap_val = (
                        float(it.katalog_preis_snapshot)
                        if it.katalog_preis_snapshot is not None
                        else None
                    )
                    conn.execute(
                        """
                        INSERT INTO kunden_preise(
                            kunde_id, position_label, base_price, last_base_price,
                            override_mode, override_raw, gruppe_code,
                            katalog_id, katalog_preis_snapshot, kunden_delta_pct, mwst_pct, brutto_aktiv,
                            sort_order
                        )
                        VALUES(?, ?, ?, NULL, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            kunde_id,
                            str(it.position_label or f"Position {idx}"),
                            float(it.base_price),
                            str(it.override_mode or "inherit"),
                            str(it.override_raw or ""),
                            grp_code,
                            it.katalog_id,
                            snap_val,
                            float(it.kunden_delta_pct),
                            float(it.mwst_pct),
                            brutto_int,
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
            text="ACHTUNG: Neuberechnung & Buchung – Katalog-Snapshot, PG/DG-Gruppen, Kunden-Delta & MwSt. (4 Nachkommastellen intern).",
            bg=BANNER_BG,
            fg=BANNER_FG,
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill=tk.X)

        row1 = ttk.Frame(self, padding=(10, 8, 10, 4))
        row1.pack(fill=tk.X)

        ttk.Label(row1, text="Zieljahr:").pack(side=tk.LEFT)
        default_year = (
            self._init_target_year
            if re.fullmatch(r"\d{4}", self._init_target_year)
            else str(datetime.now().year + 1)
        )
        self.v_year = tk.StringVar(value=default_year)
        ttk.Entry(row1, textvariable=self.v_year, width=7).pack(side=tk.LEFT, padx=(4, 10))

        ttk.Label(row1, text="Fallback ohne Gruppe (%):").pack(side=tk.LEFT)
        init_fallback = "0.0" if self._init_tarif_pct is None else str(self._init_tarif_pct)
        self.v_tariff = tk.StringVar(value=init_fallback)
        ttk.Entry(row1, textvariable=self.v_tariff, width=8).pack(side=tk.LEFT, padx=(4, 10))

        ttk.Button(
            row1, text="Aktualisieren", command=lambda: self._refresh_from_db(keep_checks=True)
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(row1, text="Vorschau", command=self._recalc_preview).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(row1, text="Geänderte vormerken", command=self._bookmark_changed_customers).pack(
            side=tk.LEFT, padx=(0, 6)
        )

        opts_btn = ttk.Menubutton(row1, text="Optionen ▾")
        opts_menu = tk.Menu(opts_btn, tearoff=False)
        opts_menu.add_command(label="Katalog verwalten…", command=self._open_catalog_dialog)
        opts_menu.add_command(label="PG / DG-Gruppen verwalten…", command=self._open_groups_dialog)
        opts_menu.add_command(label="MwSt.-Sätze verwalten…", command=self._open_vat_rates_dialog)
        opts_menu.add_command(label="Qualitäts-Kompass…", command=self._open_compass_dialog)
        opts_menu.add_separator()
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

        self.groups_bar = ttk.LabelFrame(
            self, text="Gruppen-Prozentsätze (direkt, z. B. 1.5663 / 2.4563)", padding=(10, 4, 10, 6)
        )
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
        self.cmb_bulk_tier.pack(side=tk.LEFT, padx=(4, 4
