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

from csv_studio_dialog import CsvStudioDialog
from db_core import connect_sqlite
from price_calc_engine import (
    CALC_EUR_QUANT,
    CatalogItem,
    CustomerPriceItem,
    DiscountGroup,
    EUR_QUANT,
    PCT_QUANT,
    PriceGroup,
    QualityTier,
    RATE_PCT_QUANT,
    VatRate,
    apply_catalog_price_update,
    compute_position_pricing_decimal,
    ensure_price_schema,
    load_catalog_items,
    load_customer_prices,
    load_discount_groups,
    load_price_groups,
    load_vat_rates,
    to_decimal,
)
from ui_theme import FlatScrollbar, PALETTE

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


def _attach_simple_sort(tree: ttk.Treeview, numeric_cols: set[str] | None = None) -> None:
    num_cols = numeric_cols or set()
    state: dict[str, bool] = {}

    def sort_by(col: str) -> None:
        desc = not state.get(col, False)
        state[col] = desc
        items = list(tree.get_children(""))

        def key_fn(iid: str):
            val = str(tree.set(iid, col)).replace("%", "").replace(",", ".").strip()
            if col in num_cols:
                try:
                    return (0, Decimal(val))
                except Exception:
                    return (1, Decimal("0"))
            return val.lower()

        items.sort(key=key_fn, reverse=desc)
        for idx, iid in enumerate(items):
            tree.move(iid, "", idx)

    for c in tree["columns"]:
        tree.heading(c, command=lambda col=c: sort_by(col))


def _enable_window_controls(win: tk.Toplevel) -> None:
    """Aktiviert Minimieren (_) und Maximieren (□) sauber mit Grab-Freigabe beim Ablegen."""

    def _check_unmap(event: tk.Event) -> None:
        if event.widget is not win:
            return

        def _release_if_iconic() -> None:
            try:
                if win.winfo_exists() and win.state() == "iconic":
                    win.grab_release()
            except tk.TclError:
                pass

        win.after(10, _release_if_iconic)

    def _check_map(event: tk.Event) -> None:
        if event.widget is not win:
            return

        def _regrab_if_normal() -> None:
            try:
                if win.winfo_exists() and win.state() != "iconic":
                    has_child = any(
                        isinstance(ch, tk.Toplevel) and ch.winfo_exists() and ch.winfo_viewable()
                        for ch in win.winfo_children()
                    )
                    if not has_child:
                        win.grab_set()
            except tk.TclError:
                pass

        win.after(20, _regrab_if_normal)

    win.bind("<Unmap>", _check_unmap, add="+")
    win.bind("<Map>", _check_map, add="+")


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
        top.configure(bg=PALETTE["bg_app"])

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
        ttk.Button(btns, text="OK", style="Primary.TButton", command=apply).pack(side=tk.RIGHT)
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
        get_read_only: Optional[Callable[[], bool]] = None,
        on_unlock_request: Optional[Callable[[tk.Misc], bool]] = None,
    ) -> None:
        super().__init__(parent)
        self.db_path = Path(db_path)
        self._init_tarif_pct = default_tarif_pct
        self._init_target_year = (target_year or "").strip()
        self.on_completed = on_completed
        self.on_positions_for_doc = on_positions_for_doc
        self.get_read_only = get_read_only
        self.on_unlock_request = on_unlock_request

        self.title("Neuberechnung Preise !!!Achtung!!!")
        # Kein self.transient(parent), damit unter Windows 11 Minimieren (_) & Maximieren (□) sichtbar bleiben
        self.geometry("1200x770")
        self.minsize(900, 560)
        self.configure(bg=PALETTE["bg_app"])
        _enable_window_controls(self)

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
        self.discounts_map: dict[int, list[DiscountGroup]] = {}
        self._start_state = "yellow"
        self._start_reason = "Noch nicht geprüft."
        self._bookmarked_customer_ids: set[int] = set()
        self._booked_in_session: bool = False
        self._pos_checked_by_kunde: dict[int, dict[str, bool]] = {}
        self._pos_master_var = tk.BooleanVar(value=True)
        self._booked_customer_ids: set[int] = set()
        self._rate_sync_after_id: Optional[str] = None
        self.protocol("WM_DELETE_WINDOW", self._request_close_dialog)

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

    def _pending_change_summary(self) -> tuple[int, int]:
        """Liefert (anzahl_vorgemerkter_kunden, anzahl_kunden_mit_vorschau_diff)."""
        preview_changed = sum(
            1
            for r in self.rows_data
            if (r.changed_pos_count > 0 if r.pos_count > 0 else r.differenz != Decimal("0.00"))
        )
        return len(self._bookmarked_customer_ids), preview_changed

    def _request_close_dialog(self) -> None:
        bookmarked_cnt, preview_cnt = self._pending_change_summary()
        if bookmarked_cnt <= 0 and preview_cnt <= 0:
            self.destroy()
            return

        dlg = tk.Toplevel(self)
        dlg.title("Warnung – Vorgang / Änderungen")
        dlg.transient(self)
        dlg.resizable(False, False)
        dlg.configure(bg=PALETTE["bg_app"])

        frm = ttk.Frame(dlg, padding=14)
        frm.pack(fill=tk.BOTH, expand=True)

        parts = []
        if bookmarked_cnt > 0:
            parts.append(f"• {bookmarked_cnt} Kunde(n) für den Preisänderungs-Versand vorgemerkt")
        if preview_cnt > 0:
            parts.append(f"• {preview_cnt} Kunde(n) mit berechneter Preisänderung in der Vorschau (noch nicht gebucht)")

        msg = (
            "Dies verwirft alle geänderten Daten (Vorschau, Haken-Auswahl und Vormerkungen).\n\n"
            + "\n".join(parts)
            + "\n\nBereits übernommene Werte in der Datenbank bleiben erhalten. "
            "Mit „Abbrechen“ bleibt der Dialog geöffnet."
        )
        ttk.Label(frm, text=msg, justify=tk.LEFT, wraplength=430).pack(anchor=tk.W, pady=(0, 14))

        btns = ttk.Frame(frm)
        btns.pack(fill=tk.X)

        def cancel_close() -> None:
            dlg.destroy()

        def force_close() -> None:
            dlg.destroy()
            if self.winfo_exists():
                self.destroy()

        ttk.Button(btns, text="Trotzdem schließen", style="Danger.TButton", command=force_close).pack(side=tk.RIGHT)
        ttk.Button(btns, text="Abbrechen", style="Primary.TButton", command=cancel_close).pack(
            side=tk.RIGHT, padx=(0, 8)
        )
        dlg.protocol("WM_DELETE_WINDOW", cancel_close)
        dlg.grab_set()
        dlg.wait_window()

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

    def _load_booked_customer_ids(self) -> set[int]:
        booked: set[int] = set()
        try:
            jahr_val = int(self.v_year.get().strip())
        except Exception:
            jahr_val = None
        conn = self._open_db(read_only=True)
        try:
            tbls = {
                str(r["name"])
                for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
            }
            if "preis_historie" not in tbls:
                return booked
            if jahr_val is not None:
                rows = conn.execute(
                    "SELECT DISTINCT kunde_id FROM preis_historie WHERE jahr = ?",
                    (jahr_val,),
                ).fetchall()
            else:
                rows = conn.execute("SELECT DISTINCT kunde_id FROM preis_historie").fetchall()
            booked = {int(r["kunde_id"]) for r in rows if r["kunde_id"] is not None}
        except Exception:
            pass
        finally:
            conn.close()
        return booked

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
            sonder_expr = "sonder_delta_prozent" if "sonder_delta_prozent" in cols else "0 AS sonder_delta_prozent"
            mwst_expr = "mwst_pct" if "mwst_pct" in cols else "0 AS mwst_pct"
            brutto_expr = "brutto_aktiv" if "brutto_aktiv" in cols else "NULL AS brutto_aktiv"
            rows = conn.execute(
                f"""
                SELECT id, kunde_id, position_label, base_price, override_mode, override_raw,
                       {grp_expr}, {kat_expr}, {snap_expr}, {delta_expr}, {sonder_expr}, {mwst_expr}, {brutto_expr},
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
                        sonder_delta_prozent=to_decimal(r["sonder_delta_prozent"], "0"),
                        mwst_pct=to_decimal(r["mwst_pct"], "0"),
                        brutto_aktiv=brutto_flag,
                    )
                )
        finally:
            conn.close()
        return grouped

    def _load_all_customer_discounts_map(self) -> dict[int, list[DiscountGroup]]:
        grouped: dict[int, list[DiscountGroup]] = {}
        conn = self._open_db(read_only=True)
        try:
            tbls = {
                str(r["name"])
                for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()
            }
            if "rabatt_gruppen" not in tbls or "kunde_rabatt_gruppen" not in tbls:
                return grouped
            rows = conn.execute(
                """
                SELECT krg.kunde_id, rg.id, rg.name, rg.typ, rg.prozent,
                       rg.reihenfolge, rg.aktiv, rg.beschreibung
                FROM kunde_rabatt_gruppen krg
                INNER JOIN rabatt_gruppen rg ON rg.id = krg.rabatt_gruppe_id
                WHERE rg.aktiv = 1
                ORDER BY krg.kunde_id,
                         CASE WHEN rg.typ = 'RABATT' THEN 0 ELSE 1 END,
                         rg.reihenfolge,
                         rg.name
                """
            ).fetchall()
            for r in rows:
                kid = int(r["kunde_id"])
                grouped.setdefault(kid, []).append(
                    DiscountGroup(
                        id=int(r["id"]),
                        name=str(r["name"]),
                        typ=str(r["typ"] or "RABATT").upper(),
                        prozent=to_decimal(r["prozent"], "0").quantize(
                            PCT_QUANT, rounding=ROUND_HALF_UP
                        ),
                        reihenfolge=int(r["reihenfolge"] or 100),
                        aktiv=bool(r["aktiv"]),
                        beschreibung=str(r["beschreibung"] or ""),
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
                            kunde_id, position_label, base_price,
                            override_mode, override_raw, gruppe_code,
                            katalog_id, katalog_preis_snapshot, kunden_delta_pct, sonder_delta_prozent, mwst_pct, brutto_aktiv,
                            sort_order
                        )
                        VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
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
                            float(it.sonder_delta_prozent),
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
            text="ACHTUNG: Neuberechnung & Buchung – Basispreis, Rabattgruppen (gestaffelt), Skonto (getrennt) & MwSt. (4 Nachkommastellen intern).",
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
        ttk.Entry(row1, textvariable=self.v_year, width=8, justify="right").pack(side=tk.LEFT, padx=(4, 10))

        ttk.Label(row1, text="Fallback ohne Gruppe (%):").pack(side=tk.LEFT)
        init_fallback = "0.0" if self._init_tarif_pct is None else str(self._init_tarif_pct)
        self.v_tariff = tk.StringVar(value=init_fallback)
        ttk.Entry(row1, textvariable=self.v_tariff, width=8, justify="right").pack(side=tk.LEFT, padx=(4, 10))

        ttk.Button(
            row1, text="Aktualisieren", command=lambda: self._refresh_from_db(keep_checks=True)
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(row1, text="Vorschau", command=self._recalc_preview).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(row1, text="Geänderte vormerken", command=self._bookmark_changed_customers).pack(
            side=tk.LEFT, padx=(0, 6)
        )

        opts_btn = ttk.Menubutton(row1, text="Optionen")
        opts_menu = tk.Menu(opts_btn, tearoff=False)
        opts_menu.add_command(label="Produkt-DB / Katalog…", command=self._open_products_dialog)
        opts_menu.add_command(label="CSV Studio (Katalog Import)…", command=lambda: self._open_catalog_studio("import"))
        opts_menu.add_command(label="CSV Studio (Katalog Export)…", command=lambda: self._open_catalog_studio("export"))
        opts_menu.add_command(label="Rabatt- & Skontogruppen…", command=self._open_discount_groups_dialog)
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
        opts_menu.add_separator()
        opts_menu.add_command(label="DaBa entsperren… (PIN TTMMJJ)", command=self._request_unlock_from_dialog)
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

        ttk.Button(row2, text="Schließen", command=self._request_close_dialog).pack(side=tk.RIGHT)

        pane = ttk.PanedWindow(self, orient=tk.VERTICAL)
        pane.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 4))

        wrap = ttk.Frame(pane)
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(0, weight=1)

        cols = [
            "chk", "id", "firma", "person", "ort", "klasse", "stufe",
            "pos", "alt", "neu", "diff", "mwst_std", "aktiv", "weiter",
        ]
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
            "mwst_std": "MwSt. Std.",
            "aktiv": "Aktiv",
            "weiter": "Weiterreichen",
        }
        widths = {
            "chk": 34,
            "id": 42,
            "firma": 168,
            "person": 118,
            "ort": 98,
            "klasse": 40,
            "stufe": 114,
            "pos": 72,
            "alt": 68,
            "neu": 68,
            "diff": 68,
            "mwst_std": 74,
            "aktiv": 48,
            "weiter": 96,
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

        ysb = FlatScrollbar(wrap, orient="vertical", command=self.tree.yview)
        xsb = FlatScrollbar(wrap, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        pane.add(wrap, weight=3)

        pos_box = ttk.LabelFrame(pane, text="Positionen des gewählten Kunden (für Dokument-Übernahme)", padding=6)
        pos_box.columnconfigure(0, weight=1)
        pos_box.rowconfigure(1, weight=1)

        pos_top = ttk.Frame(pos_box)
        pos_top.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        self.btn_pos_master = ttk.Button(
            pos_top,
            text="☑ Alle",
            width=8,
            command=self._toggle_pos_master_switch,
        )
        self.btn_pos_master.pack(side=tk.LEFT, padx=(0, 8))
        self.pos_info_var = tk.StringVar(value="Kein Kunde ausgewählt.")
        ttk.Label(pos_top, textvariable=self.pos_info_var, style="Muted.TLabel").pack(side=tk.LEFT)
        ttk.Button(pos_top, text="Positionen bearbeiten…", command=self._open_customer_prices_dialog).pack(
            side=tk.RIGHT, padx=(6, 0)
        )
        ttk.Button(pos_top, text="Geänderte ins Dokument…", command=self._send_changed_positions_to_doc).pack(
            side=tk.RIGHT
        )

        pcols = ("chk", "nr", "label", "grp", "base", "delta", "sonder", "vat", "eff", "new", "diff", "status")
        self.pos_tree = ttk.Treeview(pos_box, columns=pcols, show="headings", height=5, selectmode="browse")
        self.pos_tree.tag_configure("changed_pos", background="#fef3c7", foreground="#78350f")
        self.pos_tree.tag_configure("preview_changed", background="#fef2f2", foreground="#b91c1c")
        self.pos_tree.tag_configure("booked_changed", background="#ecfdf5", foreground="#15803d")
        self.pos_tree.tag_configure("unchecked_pos", foreground="#64748b")
        for c, h, w in (
            ("chk", "☑", 42),
            ("nr", "#", 36),
            ("label", "Position / Dienstleistung", 200),
            ("grp", "Gruppe", 70),
            ("base", "Basis (€)", 80),
            ("delta", "Kunde Δ%", 82),
            ("sonder", "Sonder Δ%", 86),
            ("vat", "MwSt.", 105),
            ("eff", "Grp. %", 78),
            ("new", "Ausgabe (€)", 88),
            ("diff", "Diff (€)", 76),
            ("status", "Skonto / Status", 130),
        ):
            self.pos_tree.heading(c, text=h)
            anchor = tk.CENTER if c == "chk" else (tk.E if c in ("base", "delta", "sonder", "eff", "new", "diff") else tk.W)
            self.pos_tree.column(c, width=w, anchor=anchor, stretch=(c == "label"))
        self.pos_tree.grid(row=1, column=0, sticky="nsew")
        self.pos_tree.bind("<Button-1>", self._on_pos_tree_click)

        pysb = FlatScrollbar(pos_box, orient="vertical", command=self.pos_tree.yview)
        self.pos_tree.configure(yscrollcommand=pysb.set)
        pysb.grid(row=1, column=1, sticky="ns")
        pane.add(pos_box, weight=1)

        self.status_var = tk.StringVar(value="Bereit.")
        ttk.Label(self, textvariable=self.status_var, style="Muted.TLabel", padding=(10, 2, 10, 8)).pack(
            anchor=tk.W
        )

    def _load_groups_and_build_inputs(self) -> None:
        prev_vals = {k: v.get() for k, v in self.group_rate_vars.items()}
        self.groups_cache = load_price_groups(self.db_path, only_active=True)
        self.vat_cache = load_vat_rates(self.db_path, only_active=True)
        self.catalog_cache = load_catalog_items(self.db_path, only_active=True)
        self.group_rate_vars.clear()

        for child in self._groups_inner.winfo_children():
            child.destroy()

        if not self.groups_cache:
            ttk.Label(self._groups_inner, text="Keine aktiven Gruppen vorhanden.").pack(side=tk.LEFT)
            return

        col_idx = 0
        for grp in self.groups_cache:
            code = grp.code.strip().upper()
            initial = prev_vals.get(code, f"{grp.default_pct}")
            var = tk.StringVar(value=initial)
            var.trace_add("write", lambda *_a: self._on_group_rate_changed())
            self.group_rate_vars[code] = var

            art_tag = "PG" if grp.art == "produkt" else "DG"
            ttk.Label(self._groups_inner, text=f"{code} ({art_tag}):").grid(
                row=0, column=col_idx * 2, sticky="w", padx=(0 if col_idx == 0 else 8, 2)
            )
            ttk.Entry(self._groups_inner, textvariable=var, width=8, justify="right").grid(
                row=0, column=col_idx * 2 + 1, sticky="w"
            )
            col_idx += 1

        ttk.Button(self._groups_inner, text="Rabattgruppen…", command=self._open_discount_groups_dialog).grid(
            row=0, column=col_idx * 2, sticky="e", padx=(14, 0)
        )

    def _current_group_rates_pct(self) -> dict[str, Decimal]:
        rates: dict[str, Decimal] = {}
        for code, var in self.group_rate_vars.items():
            rates[code.strip().upper()] = to_decimal(var.get(), "0")
        return rates

    def _on_group_rate_changed(self) -> None:
        self._refresh_start_ampel()
        if getattr(self, "_rate_sync_after_id", None):
            try:
                self.after_cancel(self._rate_sync_after_id)
            except Exception:
                pass
        self._rate_sync_after_id = self.after(120, self._recalc_preview)

    @staticmethod
    def _pos_key(item: CustomerPriceItem, idx: int) -> str:
        return f"id:{item.id}" if item.id is not None else f"idx:{idx}:{item.position_label}"

    def _get_pos_checks(self, kunde_id: int, items: list[CustomerPriceItem]) -> dict[str, bool]:
        store = self._pos_checked_by_kunde.setdefault(kunde_id, {})
        for idx, it in enumerate(items):
            key = self._pos_key(it, idx)
            if key not in store:
                store[key] = True
        return store

    def _sync_pos_master_button(self, kunde_id: int, items: list[CustomerPriceItem]) -> None:
        if not hasattr(self, "btn_pos_master"):
            return
        if not items:
            self.btn_pos_master.configure(text="☑ Alle", state=tk.DISABLED)
            return
        store = self._get_pos_checks(kunde_id, items)
        vals = [bool(store.get(self._pos_key(it, idx), True)) for idx, it in enumerate(items)]
        if all(vals):
            self.btn_pos_master.configure(text="☑ Alle", state=tk.NORMAL)
        elif not any(vals):
            self.btn_pos_master.configure(text="☐ Alle", state=tk.NORMAL)
        else:
            self.btn_pos_master.configure(text="◫ Alle", state=tk.NORMAL)

    def _toggle_pos_master_switch(self) -> None:
        row = self._selected_row()
        if not row:
            return
        items = self.prices_map.get(row.kunde_id, [])
        if not items:
            return
        store = self._get_pos_checks(row.kunde_id, items)
        vals = [bool(store.get(self._pos_key(it, idx), True)) for idx, it in enumerate(items)]
        # Mixed -> all on; all on -> all off; all off -> all on
        target = False if all(vals) else True
        for idx, it in enumerate(items):
            store[self._pos_key(it, idx)] = target
        self._recalc_preview()

    def _on_pos_tree_click(self, event: tk.Event) -> None:
        if self.pos_tree.identify_region(event.x, event.y) != "cell":
            return
        if self.pos_tree.identify_column(event.x) != "#1":
            return
        iid = self.pos_tree.identify_row(event.y)
        row = self._selected_row()
        if not iid or not row:
            return
        items = self.prices_map.get(row.kunde_id, [])
        store = self._get_pos_checks(row.kunde_id, items)
        cur = bool(store.get(iid, True))
        store[iid] = not cur
        self._recalc_preview()

    def _item_basis_4(self, item: CustomerPriceItem) -> Decimal:
        basis = item.katalog_preis_snapshot if item.katalog_preis_snapshot is not None else item.base_price
        return to_decimal(basis, "0").quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)

    def _changed_items_for_row(
        self,
        row: _CustomerPreviewRow,
        fallback_pct: Decimal,
        tier: object,
        group_rates: Optional[dict[str, Decimal]] = None,
    ) -> list[CustomerPriceItem]:
        rates = group_rates if group_rates is not None else self._current_group_rates_pct()
        disc = self.discounts_map.get(row.kunde_id, [])
        items = self.prices_map.get(row.kunde_id, [])
        store = self._get_pos_checks(row.kunde_id, items)
        changed: list[CustomerPriceItem] = []
        for idx, it in enumerate(items):
            if not bool(store.get(self._pos_key(it, idx), True)):
                continue
            res = compute_position_pricing_decimal(
                it,
                tier,
                fallback_pct,
                group_rates_pct=rates,
                customer_brutto_aktiv=row.brutto_aktiv,
                discount_groups=disc,
            )
            basis_disp = self._item_basis_4(it).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
            if (res.output_display - basis_disp) != Decimal("0.00"):
                changed.append(it)
        return changed

    def _bookmark_changed_customers(self) -> None:
        if not self.on_positions_for_doc:
            messagebox.showinfo("Hinweis", "Kein Versand-Puffer an diesen Dialog angebunden.", parent=self)
            return
        checked = self._checked_rows()
        pool = checked if checked else list(self.rows_data)
        fallback_pct = to_decimal(self.v_tariff.get(), "0")
        tiers = self._tiers_map()
        rates = self._current_group_rates_pct()

        bookmarked = 0
        for r in pool:
            tier = tiers.get(r.tier_code) or _make_quality_tier(code=r.tier_code, label=r.tier_code)
            changed_items = self._changed_items_for_row(r, fallback_pct, tier, group_rates=rates)
            has_items = bool(self.prices_map.get(r.kunde_id, []))
            is_changed = bool(changed_items) if has_items else (r.differenz != Decimal("0.00"))
            if is_changed:
                self.on_positions_for_doc(r.kunde_id, changed_items)
                self._bookmarked_customer_ids.add(r.kunde_id)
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
            "mwst_std": "Brutto" if r.brutto_aktiv else "Netto",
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
            cols = {str(r["name"]) for r in conn.execute("PRAGMA table_info(kunden)").fetchall()}
            brutto_expr = "brutto_aktiv" if "brutto_aktiv" in cols else "0 AS brutto_aktiv"
            rows = conn.execute(
                f"""
                SELECT id, extern_key, firma, person, ort, klasse_code, qualitaet_code,
                       alter_preis, neuer_preis, differenz, sendung_aktiv, {brutto_expr}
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
                brutto_aktiv=bool(r["brutto_aktiv"]),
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

    def _set_row_brutto_default(self, row: _CustomerPreviewRow, enabled: bool) -> None:
        conn = self._open_db(read_only=False)
        try:
            with conn:
                conn.execute("UPDATE kunden SET brutto_aktiv=? WHERE id=?", (1 if enabled else 0, row.kunde_id))
        finally:
            conn.close()
        row.brutto_aktiv = enabled
        self._recalc_preview()

    def _recalc_preview(self) -> None:
        self.configure(cursor="watch")
        try:
            fallback_pct = to_decimal(self.v_tariff.get(), "0")
            rates = self._current_group_rates_pct()
            tiers = self._tiers_map()
            self.prices_map = self._load_all_customer_prices_map()
            self.discounts_map = self._load_all_customer_discounts_map()
            self._booked_customer_ids = self._load_booked_customer_ids()

            for r in self.rows_data:
                tier = tiers.get(r.tier_code) or _make_quality_tier(code=r.tier_code, label=r.tier_code)
                items = self.prices_map.get(r.kunde_id, [])
                disc = self.discounts_map.get(r.kunde_id, [])
                store = self._get_pos_checks(r.kunde_id, items) if items else {}
                active_items = [
                    it for idx, it in enumerate(items) if bool(store.get(self._pos_key(it, idx), True))
                ]
                r.pos_count = len(active_items)
                changed_cnt = 0
                pos_old_sum = Decimal("0.00")
                pos_out_sum = Decimal("0.00")

                for it in active_items:
                    res = compute_position_pricing_decimal(
                        it,
                        tier,
                        fallback_pct,
                        group_rates_pct=rates,
                        customer_brutto_aktiv=r.brutto_aktiv,
                        discount_groups=disc,
                    )
                    basis_disp = self._item_basis_4(it).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
                    pos_old_sum += basis_disp
                    pos_out_sum += res.output_display
                    if (res.output_display - basis_disp) != Decimal("0.00"):
                        changed_cnt += 1

                r.changed_pos_count = changed_cnt

                if items:
                    r.alter_preis = pos_old_sum.quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
                    r.neuer_preis = pos_out_sum.quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
                else:
                    r.alter_preis = r.kunden_preis.quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
                    dummy = CustomerPriceItem(
                        id=None,
                        kunde_id=r.kunde_id,
                        position_label="Basis",
                        base_price=r.alter_preis,
                        override_mode="inherit",
                        override_raw="",
                        sort_order=10,
                        mwst_pct=Decimal("19.00"),
                        brutto_aktiv=None,
                    )
                    res = compute_position_pricing_decimal(
                        dummy,
                        tier,
                        fallback_pct,
                        group_rates_pct=rates,
                        customer_brutto_aktiv=r.brutto_aktiv,
                        discount_groups=disc,
                    )
                    r.neuer_preis = res.output_display

                r.differenz = (r.neuer_preis - r.alter_preis).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)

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
                    d["mwst_std"],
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
        disc = self.discounts_map.get(row.kunde_id, [])
        if not items:
            self.pos_info_var.set(
                f"{row.firma or row.extern_key}: Keine Einzelpositionen in kunden_preise (Kopfpreis {row.alter_preis:.2f} €)."
            )
            return

        store = self._get_pos_checks(row.kunde_id, items)
        self._sync_pos_master_button(row.kunde_id, items)
        changed_total = 0
        active_total = 0
        skonto_info = ""
        for idx, it in enumerate(items, start=1):
            pkey = self._pos_key(it, idx - 1)
            is_checked = bool(store.get(pkey, True))
            if is_checked:
                active_total += 1
            res = compute_position_pricing_decimal(
                it,
                tier,
                fallback_pct,
                group_rates_pct=rates,
                customer_brutto_aktiv=row.brutto_aktiv,
                discount_groups=disc,
            )
            basis_disp = self._item_basis_4(it).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
            diff = (res.output_display - basis_disp).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
            is_changed = diff != Decimal("0.00")
            if is_changed and is_checked:
                changed_total += 1
            is_booked = row.kunde_id in self._booked_customer_ids
            vat_txt = f"{res.vat_pct:.2f}% (Brutto)" if res.vat_applied else "Netto"
            if is_changed:
                status_txt = "Geändert" if is_booked else "Geändert (Vorschau)"
            else:
                status_txt = "Unverändert"
            if not is_checked:
                status_txt = f"Aus ({status_txt})"
            if res.skonto_pct > Decimal("0"):
                status_txt = f"{status_txt} · Skonto {res.skonto_pct}%"
                skonto_info = f" · Skonto (getrennt): -{res.skonto_pct}% (Zahlungsbedingung)"
            tags = []
            if is_changed and is_checked:
                tags.append("booked_changed" if is_booked else "preview_changed")
            if not is_checked:
                tags.append("unchecked_pos")
            self.pos_tree.insert(
                "",
                tk.END,
                iid=pkey,
                values=(
                    "☑" if is_checked else "☐",
                    idx,
                    it.position_label,
                    it.gruppe_code or "-",
                    f"{basis_disp:.2f}",
                    f"{res.kunden_delta_pct:+.4f}%",
                    f"{res.sonder_delta_prozent:+.4f}%",
                    vat_txt,
                    f"{res.group_pct:.4f}%",
                    f"{res.output_display:.2f}",
                    f"{diff:+.2f}",
                    status_txt,
                ),
                tags=tuple(tags),
            )

        self.pos_info_var.set(
            f"{row.firma or row.extern_key}: {len(items)} Position(en) · {changed_total} geändert · "
            f"Kunden-Standard: {'Brutto' if row.brutto_aktiv else 'Netto'}{skonto_info}"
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
            self._bookmarked_customer_ids.add(row.kunde_id)
        summary = "\n".join(
            f"• {it.position_label} ({self._item_basis_4(it):.2f} €)" for it in changed[:12]
        )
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
        menu.add_command(
            label="Kunden-Standard: Netto setzen" if row.brutto_aktiv else "Kunden-Standard: Brutto setzen",
            command=lambda: self._set_row_brutto_default(row, not row.brutto_aktiv),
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

    def _request_unlock_from_dialog(self) -> None:
        if callable(self.on_unlock_request):
            if self.on_unlock_request(self):
                self._refresh_from_db(keep_checks=True)

    def _open_catalog_studio(self, mode: str) -> None:
        CsvStudioDialog(
            parent=self,
            db_path=self.db_path,
            table_name="katalog",
            mode=mode,
            get_read_only=self.get_read_only or (lambda: False),
            on_unlock_request=self.on_unlock_request,
            on_completed=lambda _m, _n: self._refresh_from_db(keep_checks=True),
        )

    def _open_products_dialog(self) -> None:
        self._open_catalog_dialog()

    def _open_catalog_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Produkt-DB / Katalog (Basispreise)")
        # Kein dlg.transient(self), damit Minimieren (_) & Maximieren (□) erscheinen
        dlg.geometry("960x480")
        dlg.minsize(820, 420)
        dlg.configure(bg=PALETTE["bg_app"])
        _enable_window_controls(dlg)

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(0, weight=1)

        wrap = ttk.Frame(frm)
        wrap.grid(row=0, column=0, sticky="nsew")
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(0, weight=1)

        cols = ("code", "bez", "art", "grp", "basis", "mwst", "aktiv")
        tree = ttk.Treeview(wrap, columns=cols, show="headings", height=11)
        for c, h, w in (
            ("code", "Code", 105),
            ("bez", "Bezeichnung", 260),
            ("art", "Art", 120),
            ("grp", "Gruppe", 85),
            ("basis", "Netto-Basis", 115),
            ("mwst", "MwSt. %", 85),
            ("aktiv", "Aktiv", 75),
        ):
            tree.heading(c, text=h)
            tree.column(
                c,
                width=w,
                anchor=tk.E if c in ("basis", "mwst") else tk.W,
                stretch=(c == "bez"),
            )
        tree.grid(row=0, column=0, sticky="nsew")
        sb = FlatScrollbar(wrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        sb.grid(row=0, column=1, sticky="ns")
        _attach_simple_sort(tree, numeric_cols={"basis", "mwst"})

        items = load_catalog_items(self.db_path, only_active=False)
        for it in items:
            tree.insert(
                "",
                tk.END,
                iid=str(it.id or it.code),
                values=(
                    it.code,
                    it.bezeichnung,
                    it.art,
                    it.gruppe_code or "",
                    f"{it.basis_preis:.4f}",
                    f"{it.mwst_pct:.2f}",
                    "Ja" if it.aktiv else "Nein",
                ),
            )

        edit_box = ttk.LabelFrame(frm, text="Eintrag anlegen / bearbeiten", padding=8)
        edit_box.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        edit_box.columnconfigure(1, weight=1, minsize=180)

        v_code = tk.StringVar()
        v_bez = tk.StringVar()
        v_art = tk.StringVar(value="Produkt")
        grp_vals = [""] + [g.code for g in load_price_groups(self.db_path, only_active=False)]
        v_grp = tk.StringVar(value="")
        v_basis = tk.StringVar(value="0.0000")
        v_mwst = tk.StringVar(value="19.00")
        v_aktiv = tk.BooleanVar(value=True)

        ttk.Label(edit_box, text="Code").grid(row=0, column=0, sticky="w", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_code, width=12).grid(row=1, column=0, sticky="w", padx=(0, 6))

        ttk.Label(edit_box, text="Bezeichnung").grid(row=0, column=1, sticky="w", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_bez, width=26).grid(row=1, column=1, sticky="ew", padx=(0, 6))

        ttk.Label(edit_box, text="Art").grid(row=0, column=2, sticky="w", padx=(0, 6))
        ttk.Combobox(
            edit_box, textvariable=v_art, values=["Produkt", "Dienstleistung"], state="readonly", width=14
        ).grid(row=1, column=2, sticky="w", padx=(0, 6))

        ttk.Label(edit_box, text="Gruppe").grid(row=0, column=3, sticky="w", padx=(0, 6))
        ttk.Combobox(edit_box, textvariable=v_grp, values=grp_vals, width=9).grid(
            row=1, column=3, sticky="w", padx=(0, 6)
        )

        ttk.Label(edit_box, text="Basis (€)").grid(row=0, column=4, sticky="w", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_basis, width=11, justify="right").grid(
            row=1, column=4, sticky="w", padx=(0, 6)
        )

        ttk.Label(edit_box, text="MwSt. %").grid(row=0, column=5, sticky="w", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_mwst, width=8, justify="right").grid(
            row=1, column=5, sticky="w", padx=(0, 8)
        )

        ttk.Checkbutton(edit_box, text="Aktiv", variable=v_aktiv).grid(row=1, column=6, sticky="w")

        def on_sel(_e=None) -> None:
            sel = tree.selection()
            if not sel:
                return
            vals = tree.item(sel[0], "values")
            v_code.set(vals[0])
            v_bez.set(vals[1])
            art_raw = str(vals[2] or "").strip().lower()
            v_art.set("Dienstleistung" if art_raw in ("dienstleistung", "dl", "service") else "Produkt")
            v_grp.set(vals[3])
            v_basis.set(vals[4])
            v_mwst.set(vals[5])
            v_aktiv.set(vals[6] == "Ja")

        tree.bind("<<TreeviewSelect>>", on_sel)

        catalog_changed = {"flag": False}

        footer = ttk.Frame(edit_box)
        footer.grid(row=2, column=0, columnspan=7, sticky="ew", pady=(10, 0))

        lbl_cat_status = ttk.Label(footer, text="", style="Muted.TLabel")
        lbl_cat_status.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        def reload_catalog_tree(select_code: Optional[str] = None) -> None:
            tree.delete(*tree.get_children())
            updated_items = load_catalog_items(self.db_path, only_active=False)
            select_iid = None
            for it in updated_items:
                iid = str(it.id or it.code)
                art_disp = "Dienstleistung" if str(it.art or "").strip().lower() in ("dienstleistung", "dl", "service") else "Produkt"
                tree.insert(
                    "",
                    tk.END,
                    iid=iid,
                    values=(
                        it.code,
                        it.bezeichnung,
                        art_disp,
                        it.gruppe_code or "",
                        f"{it.basis_preis:.4f}",
                        f"{it.mwst_pct:.2f}",
                        "Ja" if it.aktiv else "Nein",
                    ),
                )
                if select_code and it.code.upper() == select_code.upper():
                    select_iid = iid
            if select_iid and tree.exists(select_iid):
                tree.selection_set(select_iid)
                tree.see(select_iid)

        def clear_catalog_inputs() -> None:
            tree.selection_remove(*tree.selection())
            v_code.set("")
            v_bez.set("")
            v_art.set("Produkt")
            v_grp.set("")
            v_basis.set("0.0000")
            v_mwst.set("19.00")
            v_aktiv.set(True)
            lbl_cat_status.configure(text="Bereit für das nächste Produkt.")

        def save_catalog(close_after: bool = False, clear_after: bool = False) -> None:
            code = v_code.get().strip().upper()
            if not code:
                messagebox.showwarning("Code fehlt", "Bitte einen Produkt-/Artikelcode eingeben.", parent=dlg)
                return
            bez = v_bez.get().strip() or code
            art_raw = v_art.get().strip().lower()
            art = "dienstleistung" if art_raw in ("dienstleistung", "dl", "service") else "produkt"
            grp = v_grp.get().strip().upper() or None
            basis = to_decimal(v_basis.get(), "0").quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)
            mwst = to_decimal(v_mwst.get(), "0").quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
            aktiv_int = 1 if v_aktiv.get() else 0
            reset_cnt = 0
            conn = self._open_db(read_only=False)
            try:
                with conn:
                    prev_cat = conn.execute("SELECT id, basis_preis FROM katalog WHERE code=?", (code,)).fetchone()
                    prev_basis = to_decimal(prev_cat["basis_preis"], "0") if prev_cat else None
                    conn.execute(
                        """
                        INSERT INTO katalog(code, bezeichnung, art, gruppe_code, basis_preis, mwst_pct, aktiv, sort_order)
                        VALUES(?, ?, ?, ?, ?, ?, ?, 50)
                        ON CONFLICT(code) DO UPDATE SET
                            bezeichnung=excluded.bezeichnung, art=excluded.art,
                            gruppe_code=excluded.gruppe_code, basis_preis=excluded.basis_preis,
                            mwst_pct=excluded.mwst_pct, aktiv=excluded.aktiv
                        """,
                        (code, bez, art, grp, float(basis), float(mwst), aktiv_int),
                    )
                    cat_row = conn.execute("SELECT id FROM katalog WHERE code=?", (code,)).fetchone()
                    if cat_row:
                        reset_cnt = apply_catalog_price_update(
                            conn, int(cat_row["id"]), basis, old_basis_price=prev_basis
                        )
            finally:
                conn.close()
            catalog_changed["flag"] = True
            reload_catalog_tree(select_code=code)
            if close_after:
                dlg.destroy()
                self._refresh_from_db(keep_checks=True)
            else:
                if clear_after:
                    clear_catalog_inputs()
                extra = f" · sonder_delta_% bei {reset_cnt} Pos. zurückgesetzt" if reset_cnt else ""
                lbl_cat_status.configure(
                    text=f"Gespeichert: {code} ({bez}){extra} – bereit für den nächsten Eintrag."
                )

        def close_catalog_dlg() -> None:
            was_changed = catalog_changed["flag"]
            dlg.destroy()
            if was_changed:
                self._refresh_from_db(keep_checks=True)

        dlg.protocol("WM_DELETE_WINDOW", close_catalog_dlg)

        btn_bar = ttk.Frame(footer)
        btn_bar.pack(side=tk.RIGHT)
        ttk.Button(btn_bar, text="Schließen", command=close_catalog_dlg).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(
            btn_bar, text="Speichern & schließen", style="Primary.TButton", command=lambda: save_catalog(True)
        ).pack(side=tk.RIGHT, padx=(4, 0))
        btn_save_next = tk.Button(
            btn_bar,
            text="✓ Speichern & nächstes",
            command=lambda: save_catalog(False, clear_after=True),
            bg="#15803d",
            activebackground="#166534",
            fg="#ffffff",
            activeforeground="#ffffff",
            relief=tk.FLAT,
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=3,
            cursor="hand2",
        )
        btn_save_next.pack(side=tk.RIGHT)
        dlg.grab_set()

    def _open_discount_groups_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Rabatt- & Skontogruppen verwalten")
        dlg.transient(self)
        dlg.geometry("860x450")
        dlg.configure(bg=PALETTE["bg_app"])

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(0, weight=1)

        wrap = ttk.Frame(frm)
        wrap.grid(row=0, column=0, sticky="nsew")
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(0, weight=1)

        cols = ("id", "name", "typ", "pct", "order", "aktiv", "desc")
        tree = ttk.Treeview(wrap, columns=cols, show="headings", height=11)
        for c, h, w in (
            ("id", "ID", 50),
            ("name", "Bezeichnung", 195),
            ("typ", "Art", 95),
            ("pct", "Satz %", 85),
            ("order", "Reihenfolge", 95),
            ("aktiv", "Aktiv", 65),
            ("desc", "Beschreibung", 230),
        ):
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor=tk.E if c in ("pct", "order") else tk.W)
        tree.grid(row=0, column=0, sticky="nsew")
        sb = FlatScrollbar(wrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        sb.grid(row=0, column=1, sticky="ns")
        _attach_simple_sort(tree, numeric_cols={"id", "pct", "order"})

        def reload_tree() -> None:
            tree.delete(*tree.get_children())
            for g in load_discount_groups(self.db_path, only_active=False):
                tree.insert(
                    "",
                    tk.END,
                    iid=str(g.id),
                    values=(
                        g.id,
                        g.name,
                        g.typ,
                        f"{g.prozent:.2f}",
                        g.reihenfolge,
                        "Ja" if g.aktiv else "Nein",
                        g.beschreibung,
                    ),
                )

        reload_tree()

        edit_box = ttk.LabelFrame(frm, text="Gruppe anlegen / bearbeiten", padding=8)
        edit_box.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        edit_box.columnconfigure(4, weight=1)

        v_id = tk.StringVar()
        v_name = tk.StringVar()
        v_typ = tk.StringVar(value="RABATT")
        v_pct = tk.StringVar(value="5.00")
        v_order = tk.StringVar(value="10")
        v_desc = tk.StringVar()
        v_aktiv = tk.BooleanVar(value=True)

        ttk.Label(edit_box, text="Bezeichnung").grid(row=0, column=0, sticky="w", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_name, width=22).grid(row=1, column=0, sticky="w", padx=(0, 6))

        ttk.Label(edit_box, text="Art").grid(row=0, column=1, sticky="w", padx=(0, 6))
        ttk.Combobox(edit_box, textvariable=v_typ, values=["RABATT", "SKONTO"], state="readonly", width=10).grid(
            row=1, column=1, sticky="w", padx=(0, 6)
        )

        ttk.Label(edit_box, text="Satz %").grid(row=0, column=2, sticky="e", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_pct, width=8, justify="right").grid(row=1, column=2, sticky="w", padx=(0, 6))

        ttk.Label(edit_box, text="Reihenfolge").grid(row=0, column=3, sticky="e", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_order, width=8, justify="right").grid(row=1, column=3, sticky="w", padx=(0, 6))

        ttk.Label(edit_box, text="Beschreibung").grid(row=0, column=4, sticky="w", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_desc).grid(row=1, column=4, sticky="ew", padx=(0, 8))

        ttk.Checkbutton(edit_box, text="Aktiv", variable=v_aktiv).grid(row=1, column=5, sticky="w", padx=(0, 8))

        def on_sel(_e=None) -> None:
            sel = tree.selection()
            if not sel:
                return
            vals = tree.item(sel[0], "values")
            v_id.set(str(vals[0]))
            v_name.set(str(vals[1]))
            v_typ.set(str(vals[2]))
            v_pct.set(str(vals[3]))
            v_order.set(str(vals[4]))
            v_aktiv.set(str(vals[5]) == "Ja")
            v_desc.set(str(vals[6]))

        tree.bind("<<TreeviewSelect>>", on_sel)

        def clear_form() -> None:
            tree.selection_remove(*tree.selection())
            v_id.set("")
            v_name.set("")
            v_typ.set("RABATT")
            v_pct.set("5.00")
            v_order.set("10")
            v_desc.set("")
            v_aktiv.set(True)

        def save_discount() -> None:
            name = v_name.get().strip()
            if not name:
                messagebox.showwarning("Fehlende Angabe", "Bitte einen Namen angeben.", parent=dlg)
                return
            typ = v_typ.get().strip().upper()
            if typ not in ("RABATT", "SKONTO"):
                typ = "RABATT"
            pct = float(to_decimal(v_pct.get(), "0").quantize(PCT_QUANT, rounding=ROUND_HALF_UP))
            try:
                reihenfolge = int(v_order.get().strip() or "100")
            except ValueError:
                reihenfolge = 100
            aktiv_int = 1 if v_aktiv.get() else 0
            desc = v_desc.get().strip()

            conn = self._open_db(read_only=False)
            try:
                with conn:
                    conn.execute(
                        """
                        INSERT INTO rabatt_gruppen(name, typ, prozent, reihenfolge, aktiv, beschreibung)
                        VALUES(?, ?, ?, ?, ?, ?)
                        ON CONFLICT(name) DO UPDATE SET
                            typ=excluded.typ,
                            prozent=excluded.prozent,
                            reihenfolge=excluded.reihenfolge,
                            aktiv=excluded.aktiv,
                            beschreibung=excluded.beschreibung,
                            aktualisiert_am=datetime('now', 'localtime')
                        """,
                        (name, typ, pct, reihenfolge, aktiv_int, desc),
                    )
            finally:
                conn.close()
            reload_tree()
            self._recalc_preview()

        def delete_discount() -> None:
            sel = tree.selection()
            if not sel:
                return
            gid = int(sel[0])
            conn = self._open_db(read_only=False)
            try:
                with conn:
                    conn.execute("DELETE FROM rabatt_gruppen WHERE id=?", (gid,))
            finally:
                conn.close()
            clear_form()
            reload_tree()
            self._recalc_preview()

        btn_row = ttk.Frame(edit_box)
        btn_row.grid(row=2, column=0, columnspan=6, sticky="ew", pady=(10, 0))
        ttk.Button(btn_row, text="Neu / Leeren", command=clear_form).pack(side=tk.LEFT)
        ttk.Button(btn_row, text="Löschen", style="Danger.TButton", command=delete_discount).pack(
            side=tk.LEFT, padx=(6, 0)
        )
        ttk.Button(btn_row, text="Schließen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btn_row, text="Speichern", style="Primary.TButton", command=save_discount).pack(side=tk.RIGHT)
        dlg.grab_set()

    def _open_groups_dialog(self) -> None:
        self._open_discount_groups_dialog()

    def _open_vat_rates_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("MwSt.-Sätze verwalten")
        dlg.transient(self)
        dlg.geometry("700x370")
        dlg.configure(bg=PALETTE["bg_app"])

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(0, weight=1)

        wrap = ttk.Frame(frm)
        wrap.grid(row=0, column=0, sticky="nsew")
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(0, weight=1)

        cols = ("code", "label", "rate", "land", "aktiv")
        tree = ttk.Treeview(wrap, columns=cols, show="headings", height=9)
        for c, h, w in (
            ("code", "Code", 100),
            ("label", "Bezeichnung", 240),
            ("rate", "Satz %", 100),
            ("land", "Land", 80),
            ("aktiv", "Aktiv", 75),
        ):
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor=tk.E if c == "rate" else tk.W)
        tree.grid(row=0, column=0, sticky="nsew")
        sb = FlatScrollbar(wrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        sb.grid(row=0, column=1, sticky="ns")
        _attach_simple_sort(tree, numeric_cols={"rate"})

        for v in load_vat_rates(self.db_path, only_active=False):
            tree.insert("", tk.END, iid=v.code, values=(v.code, v.label, f"{v.rate_pct:.2f}", v.land, "Ja" if v.aktiv else "Nein"))

        edit_box = ttk.LabelFrame(frm, text="MwSt.-Satz anlegen / bearbeiten", padding=8)
        edit_box.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        edit_box.columnconfigure(1, weight=1)

        v_code = tk.StringVar()
        v_label = tk.StringVar()
        v_rate = tk.StringVar(value="19.00")
        v_land = tk.StringVar(value="")
        v_aktiv = tk.BooleanVar(value=True)

        ttk.Label(edit_box, text="Code").grid(row=0, column=0, sticky="w", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_code, width=10).grid(row=1, column=0, sticky="w", padx=(0, 6))

        ttk.Label(edit_box, text="Bezeichnung").grid(row=0, column=1, sticky="w", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_label).grid(row=1, column=1, sticky="ew", padx=(0, 6))

        ttk.Label(edit_box, text="Satz %").grid(row=0, column=2, sticky="e", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_rate, width=9, justify="right").grid(row=1, column=2, sticky="w", padx=(0, 6))

        ttk.Label(edit_box, text="Land").grid(row=0, column=3, sticky="w", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_land, width=7).grid(row=1, column=3, sticky="w", padx=(0, 6))

        ttk.Checkbutton(edit_box, text="Aktiv", variable=v_aktiv).grid(row=1, column=4, sticky="w", padx=(0, 8))

        def on_sel(_e=None) -> None:
            sel = tree.selection()
            if not sel:
                return
            vals = tree.item(sel[0], "values")
            v_code.set(vals[0])
            v_label.set(vals[1])
            v_rate.set(vals[2])
            v_land.set(vals[3])
            v_aktiv.set(vals[4] == "Ja")

        tree.bind("<<TreeviewSelect>>", on_sel)

        def save_vat() -> None:
            code = v_code.get().strip().upper()
            if not code:
                return
            label = v_label.get().strip() or code
            rate = to_decimal(v_rate.get(), "0").quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
            land = v_land.get().strip().upper()
            aktiv_int = 1 if v_aktiv.get() else 0
            conn = self._open_db(read_only=False)
            try:
                with conn:
                    conn.execute(
                        """
                        INSERT INTO mwst_saetze(code, label, rate_pct, land, aktiv, sort_order)
                        VALUES(?, ?, ?, ?, ?, 50)
                        ON CONFLICT(code) DO UPDATE SET
                            label=excluded.label, rate_pct=excluded.rate_pct,
                            land=excluded.land, aktiv=excluded.aktiv
                        """,
                        (code, label, float(rate), land, aktiv_int),
                    )
            finally:
                conn.close()
            dlg.destroy()
            self._refresh_from_db(keep_checks=True)

        ttk.Button(edit_box, text="Schließen", command=dlg.destroy).grid(row=1, column=5, padx=(0, 4))
        ttk.Button(edit_box, text="Speichern", style="Primary.TButton", command=save_vat).grid(row=1, column=6)
        dlg.grab_set()

    def _open_compass_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Qualitäts-Kompass")
        dlg.transient(self)
        dlg.geometry("760x390")
        dlg.configure(bg=PALETTE["bg_app"])

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(0, weight=1)

        wrap = ttk.Frame(frm)
        wrap.grid(row=0, column=0, sticky="nsew")
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(0, weight=1)

        cols = ("code", "label", "mode", "raw")
        tree = ttk.Treeview(wrap, columns=cols, show="headings", height=10)
        for c, h, w in (
            ("code", "Code", 130),
            ("label", "Bezeichnung", 240),
            ("mode", "Modus", 160),
            ("raw", "% / Bruch", 130),
        ):
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor=tk.W)
        tree.grid(row=0, column=0, sticky="nsew")
        sb = FlatScrollbar(wrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        sb.grid(row=0, column=1, sticky="ns")
        _attach_simple_sort(tree)

        for t in self.tiers_cache:
            code = str(getattr(t, "code", ""))
            label = str(getattr(t, "label", code))
            mode = str(getattr(t, "mode", "inherit"))
            raw = _tier_value_raw(t)
            tree.insert("", tk.END, iid=code, values=(code, label, MODE_TO_DE.get(mode, mode), raw))

        edit_box = ttk.LabelFrame(frm, text="Stufe anlegen / bearbeiten", padding=8)
        edit_box.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        edit_box.columnconfigure(1, weight=1)

        v_code = tk.StringVar()
        v_label = tk.StringVar()
        v_mode_de = tk.StringVar(value=MODE_TO_DE["pct"])
        v_raw = tk.StringVar()

        ttk.Label(edit_box, text="Code").grid(row=0, column=0, sticky="w", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_code, width=14).grid(row=1, column=0, sticky="w", padx=(0, 6))

        ttk.Label(edit_box, text="Bezeichnung").grid(row=0, column=1, sticky="w", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_label).grid(row=1, column=1, sticky="ew", padx=(0, 6))

        ttk.Label(edit_box, text="Modus").grid(row=0, column=2, sticky="w", padx=(0, 6))
        ttk.Combobox(
            edit_box, textvariable=v_mode_de, values=list(MODE_TO_DE.values()), state="readonly", width=18
        ).grid(row=1, column=2, sticky="w", padx=(0, 6))

        ttk.Label(edit_box, text="% / Bruch").grid(row=0, column=3, sticky="e", padx=(0, 6))
        ttk.Entry(edit_box, textvariable=v_raw, width=10, justify="right").grid(row=1, column=3, sticky="w", padx=(0, 8))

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

        ttk.Button(edit_box, text="Schließen", command=dlg.destroy).grid(row=1, column=4, padx=(0, 4))
        ttk.Button(edit_box, text="Speichern", style="Primary.TButton", command=save_tier).grid(row=1, column=5)
        dlg.grab_set()

    def _open_customer_prices_dialog(self) -> None:
        row = self._selected_row()
        if not row:
            messagebox.showinfo("Hinweis", "Bitte zuerst einen Kunden in der Tabelle auswählen.", parent=self)
            return

        fallback_pct = to_decimal(self.v_tariff.get(), "0")
        rates = self._current_group_rates_pct()
        disc = self.discounts_map.get(row.kunde_id, [])
        tier = self._tiers_map().get(row.tier_code) or _make_quality_tier(code=row.tier_code, label=row.tier_code)
        group_codes = [""] + [g.code for g in load_price_groups(self.db_path, only_active=False)]
        vat_rates = load_vat_rates(self.db_path, only_active=True)
        vat_labels = [f"{v.rate_pct:.2f}%" for v in vat_rates] or ["19.00%", "7.00%", "0.00%"]

        def load_catalog_maps() -> tuple[list[CatalogItem], dict[str, CatalogItem], dict[int, CatalogItem]]:
            cat_items = load_catalog_items(self.db_path, only_active=False)
            by_label = {f"{c.code} – {c.bezeichnung}": c for c in cat_items if c.aktiv}
            by_id = {int(c.id): c for c in cat_items if c.id is not None}
            return cat_items, by_label, by_id

        catalog_items, catalog_by_label, catalog_by_id = load_catalog_maps()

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
                katalog_id=it.katalog_id,
                katalog_preis_snapshot=it.katalog_preis_snapshot,
                kunden_delta_pct=it.kunden_delta_pct,
                sonder_delta_prozent=it.sonder_delta_prozent,
                mwst_pct=it.mwst_pct,
                brutto_aktiv=it.brutto_aktiv,
            )
            for it in load_customer_prices(self.db_path, row.kunde_id)
        ]

        dlg = tk.Toplevel(self)
        dlg.title(f"Bestandspreise (1–40+) – {row.firma or row.extern_key}")
        dlg.transient(self)
        dlg.geometry("1140x520")
        dlg.minsize(920, 420)
        dlg.configure(bg=PALETTE["bg_app"])

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(3, weight=1)

        cat_bar = ttk.Frame(frm)
        cat_bar.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        ttk.Label(cat_bar, text="Aus Katalog:").pack(side=tk.LEFT)
        v_cat = tk.StringVar(value=next(iter(catalog_by_label.keys()), ""))
        cmb_cat = ttk.Combobox(cat_bar, textvariable=v_cat, values=list(catalog_by_label.keys()), width=42)
        cmb_cat.pack(side=tk.LEFT, padx=(4, 6))

        v_lbl = tk.StringVar(value="Basispreis")
        v_grp = tk.StringVar(value="")
        v_price = tk.StringVar(value=f"{row.kunden_preis:.4f}")
        v_delta = tk.StringVar(value="0.0000")
        v_sonder = tk.StringVar(value="0.0000")
        v_brutto_opt = tk.StringVar(value=VAT_INHERIT_OPTIONS[0])
        v_mwst = tk.StringVar(value="19.00%")
        v_mode_de = tk.StringVar(value=MODE_TO_DE["inherit"])
        v_raw = tk.StringVar(value="")
        selected_catalog_id: dict[str, Optional[int]] = {"id": None}
        selected_snapshot: dict[str, Optional[Decimal]] = {"val": None}

        top = ttk.Frame(frm)
        top.grid(row=1, column=0, sticky="ew", pady=(0, 6))

        cmb_mwst = ttk.Combobox(top, textvariable=v_mwst, values=vat_labels, width=9)

        def sync_vat_state(*_a) -> None:
            flag = _option_to_brutto_flag(v_brutto_opt.get())
            effective_vat = row.brutto_aktiv if flag is None else flag
            cmb_mwst.configure(state="readonly" if effective_vat else "disabled")

        def reload_catalog_ui(select_code: Optional[str] = None) -> None:
            nonlocal catalog_items, catalog_by_label, catalog_by_id
            catalog_items, catalog_by_label, catalog_by_id = load_catalog_maps()
            labels = list(catalog_by_label.keys())
            cmb_cat["values"] = labels
            if select_code:
                match = next((lbl for lbl in labels if lbl.startswith(f"{select_code} – ")), None)
                if match:
                    v_cat.set(match)
            elif labels and v_cat.get() not in labels:
                v_cat.set(labels[0])

        def adopt_catalog() -> None:
            cat = catalog_by_label.get(v_cat.get())
            if not cat:
                return
            selected_catalog_id["id"] = cat.id
            selected_snapshot["val"] = cat.basis_preis
            v_lbl.set(cat.bezeichnung)
            v_grp.set(cat.gruppe_code or "")
            v_price.set(f"{cat.basis_preis:.4f}")
            v_mwst.set(f"{cat.mwst_pct:.2f}%")

        def save_to_catalog_dialog() -> None:
            existing_cat = catalog_by_id.get(selected_catalog_id["id"]) if selected_catalog_id["id"] else None
            suggest_code = existing_cat.code if existing_cat else f"KAT-{row.kunde_id}-{len(items) + 1:02d}"

            pop = tk.Toplevel(dlg)
            pop.title("In Katalog speichern")
            pop.transient(dlg)
            pop.resizable(False, False)
            pop.configure(bg=PALETTE["bg_app"])

            pfrm = ttk.Frame(pop, padding=12)
            pfrm.pack(fill=tk.BOTH, expand=True)

            v_code = tk.StringVar(value=suggest_code)
            v_bez = tk.StringVar(value=v_lbl.get().strip() or suggest_code)
            v_art = tk.StringVar(
                value=existing_cat.art
                if existing_cat
                else ("dienstleistung" if (v_grp.get().upper().startswith("DG")) else "produkt")
            )
            v_pgrp = tk.StringVar(value=v_grp.get().strip().upper())
            v_pbasis = tk.StringVar(value=v_price.get().strip() or "0.0000")
            v_pmwst = tk.StringVar(value=v_mwst.get().replace("%", "").strip() or "19.00")

            fields = [
                ("Artikel-/DL-Code:", ttk.Entry(pfrm, textvariable=v_code, width=24)),
                ("Bezeichnung:", ttk.Entry(pfrm, textvariable=v_bez, width=34)),
                ("Art:", ttk.Combobox(pfrm, textvariable=v_art, values=["produkt", "dienstleistung"], state="readonly", width=21)),
                ("Gruppe:", ttk.Combobox(pfrm, textvariable=v_pgrp, values=group_codes, width=21)),
                ("Netto-Basis (€):", ttk.Entry(pfrm, textvariable=v_pbasis, width=24, justify="right")),
                ("MwSt.-Satz (%):", ttk.Entry(pfrm, textvariable=v_pmwst, width=24, justify="right")),
            ]
            for r_idx, (lbl_txt, widget) in enumerate(fields):
                ttk.Label(pfrm, text=lbl_txt).grid(row=r_idx, column=0, sticky="w", pady=3, padx=(0, 8))
                widget.grid(row=r_idx, column=1, sticky="ew", pady=3)

            def do_save_cat() -> None:
                code = v_code.get().strip().upper()
                if not code:
                    messagebox.showwarning("Fehlendes Feld", "Bitte einen Code angeben.", parent=pop)
                    return
                bez = v_bez.get().strip() or code
                art = v_art.get().strip() or "produkt"
                grp = v_pgrp.get().strip().upper() or None
                basis_4 = to_decimal(v_pbasis.get(), "0").quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)
                mwst_2 = to_decimal(v_pmwst.get(), "0").quantize(PCT_QUANT, rounding=ROUND_HALF_UP)

                conn = self._open_db(read_only=False)
                try:
                    with conn:
                        conn.execute(
                            """
                            INSERT INTO katalog(code, bezeichnung, art, gruppe_code, basis_preis, mwst_pct, aktiv, sort_order)
                            VALUES(?, ?, ?, ?, ?, ?, 1, 50)
                            ON CONFLICT(code) DO UPDATE SET
                                bezeichnung=excluded.bezeichnung,
                                art=excluded.art,
                                gruppe_code=excluded.gruppe_code,
                                basis_preis=excluded.basis_preis,
                                mwst_pct=excluded.mwst_pct,
                                aktiv=1
                            """,
                            (code, bez, art, grp, float(basis_4), float(mwst_2)),
                        )
                        rec = conn.execute("SELECT id FROM katalog WHERE code=?", (code,)).fetchone()
                        cat_id = int(rec["id"]) if rec else None
                finally:
                    conn.close()

                selected_catalog_id["id"] = cat_id
                selected_snapshot["val"] = basis_4
                v_lbl.set(bez)
                v_grp.set(grp or "")
                v_price.set(f"{basis_4:.4f}")
                v_mwst.set(f"{mwst_2:.2f}%")
                reload_catalog_ui(select_code=code)
                pop.destroy()
                messagebox.showinfo("Katalog gespeichert", f"„{code} – {bez}“ wurde in katalog übernommen.", parent=dlg)

            bbar = ttk.Frame(pfrm)
            bbar.grid(row=len(fields), column=0, columnspan=2, sticky="e", pady=(10, 0))
            ttk.Button(bbar, text="Abbrechen", command=pop.destroy).pack(side=tk.RIGHT, padx=(6, 0))
            ttk.Button(bbar, text="Speichern & verknüpfen", style="Primary.TButton", command=do_save_cat).pack(side=tk.RIGHT)
            pop.grab_set()

        ttk.Button(cat_bar, text="Übernehmen", command=adopt_catalog).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(cat_bar, text="In Katalog speichern…", command=save_to_catalog_dialog).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(cat_bar, text="Katalog…", command=lambda: (self._open_catalog_dialog(), reload_catalog_ui())).pack(
            side=tk.LEFT
        )

        ttk.Label(top, text="Bezeichnung:").pack(side=tk.LEFT)
        ttk.Entry(top, textvariable=v_lbl, width=18).pack(side=tk.LEFT, padx=(4, 6))

        ttk.Label(top, text="Gruppe:").pack(side=tk.LEFT)
        ttk.Combobox(top, textvariable=v_grp, values=group_codes, width=7).pack(side=tk.LEFT, padx=(4, 6))

        ttk.Label(top, text="Basis:").pack(side=tk.LEFT)
        ttk.Entry(top, textvariable=v_price, width=9, justify="right").pack(side=tk.LEFT, padx=(4, 6))

        ttk.Label(top, text="Kunde Δ%:").pack(side=tk.LEFT)
        ttk.Entry(top, textvariable=v_delta, width=7, justify="right").pack(side=tk.LEFT, padx=(4, 6))

        ttk.Label(top, text="Sonder Δ%:").pack(side=tk.LEFT)
        ttk.Entry(top, textvariable=v_sonder, width=7, justify="right").pack(side=tk.LEFT, padx=(4, 6))

        ttk.Label(top, text="MwSt. aktiv:").pack(side=tk.LEFT)
        cmb_brutto = ttk.Combobox(top, textvariable=v_brutto_opt, values=VAT_INHERIT_OPTIONS, state="readonly", width=15)
        cmb_brutto.pack(side=tk.LEFT, padx=(4, 6))
        v_brutto_opt.trace_add("write", sync_vat_state)

        ttk.Label(top, text="Satz:").pack(side=tk.LEFT)
        cmb_mwst.pack(side=tk.LEFT, padx=(4, 0))
        sync_vat_state()

        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, sticky="ew", pady=(0, 8))

        twrap = ttk.Frame(frm)
        twrap.grid(row=3, column=0, sticky="nsew")
        twrap.columnconfigure(0, weight=1)
        twrap.rowconfigure(0, weight=1)

        cols = ("idx", "label", "grp", "snap", "kat_cur", "delta", "brutto", "mwst", "out")
        tree = ttk.Treeview(twrap, columns=cols, show="headings", height=8)
        for c, h, w in (
            ("idx", "#", 40),
            ("label", "Bezeichnung", 205),
            ("grp", "Gruppe", 70),
            ("snap", "Basis (Snap)", 95),
            ("kat_cur", "Kat. aktuell", 105),
            ("delta", "Kunde Δ%", 85),
            ("brutto", "MwSt. aktiv", 120),
            ("mwst", "Satz", 75),
            ("out", "Ausgabe (€)", 95),
        ):
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor=tk.E if c in ("snap", "kat_cur", "delta", "mwst", "out") else tk.W)
        tree.grid(row=0, column=0, sticky="nsew")
        sb = FlatScrollbar(twrap, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        sb.grid(row=0, column=1, sticky="ns")
        _attach_simple_sort(tree, numeric_cols={"idx", "snap", "delta", "mwst", "out"})

        def refresh_tree() -> None:
            tree.delete(*tree.get_children())
            for i, it in enumerate(items, start=1):
                res = compute_position_pricing_decimal(
                    it,
                    tier,
                    fallback_pct,
                    group_rates_pct=rates,
                    customer_brutto_aktiv=row.brutto_aktiv,
                    discount_groups=disc,
                )
                basis_val = it.katalog_preis_snapshot if it.katalog_preis_snapshot is not None else it.base_price
                kat_obj = catalog_by_id.get(it.katalog_id) if it.katalog_id is not None else None
                if kat_obj is None:
                    kat_txt = "-"
                else:
                    drift = " ≠" if kat_obj.basis_preis != basis_val else ""
                    kat_txt = f"{kat_obj.basis_preis:.4f}{drift}"
                tree.insert(
                    "",
                    tk.END,
                    iid=str(i - 1),
                    values=(
                        i,
                        it.position_label,
                        it.gruppe_code or "-",
                        f"{basis_val:.4f}",
                        kat_txt,
                        f"{it.kunden_delta_pct:+.4f}%",
                        _brutto_flag_to_option(it.brutto_aktiv),
                        f"{res.vat_pct:.2f}%" if res.vat_applied else "-",
                        f"{res.output_display:.2f}",
                    ),
                )

        def on_select(_e=None) -> None:
            sel = tree.selection()
            if not sel:
                return
            it = items[int(sel[0])]
            selected_catalog_id["id"] = it.katalog_id
            selected_snapshot["val"] = it.katalog_preis_snapshot
            basis_val = it.katalog_preis_snapshot if it.katalog_preis_snapshot is not None else it.base_price
            v_lbl.set(it.position_label)
            v_grp.set(it.gruppe_code or "")
            v_price.set(f"{basis_val:.4f}")
            v_delta.set(f"{it.kunden_delta_pct:.4f}")
            v_sonder.set(f"{it.sonder_delta_prozent:.4f}")
            v_brutto_opt.set(_brutto_flag_to_option(it.brutto_aktiv))
            v_mwst.set(f"{it.mwst_pct:.2f}%")
            sync_vat_state()

        tree.bind("<<TreeviewSelect>>", on_select)
        refresh_tree()

        def build_item_from_inputs(existing: Optional[CustomerPriceItem] = None) -> CustomerPriceItem:
            basis_4 = to_decimal(v_price.get(), "0").quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)
            delta_4 = to_decimal(v_delta.get(), "0").quantize(RATE_PCT_QUANT, rounding=ROUND_HALF_UP)
            sonder_4 = to_decimal(v_sonder.get(), "0").quantize(RATE_PCT_QUANT, rounding=ROUND_HALF_UP)
            mwst_2 = to_decimal(v_mwst.get(), "0").quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
            brutto_flag = _option_to_brutto_flag(v_brutto_opt.get())
            grp_val = v_grp.get().strip().upper() or None
            snap_val = selected_snapshot["val"] if selected_catalog_id["id"] is not None else None
            return CustomerPriceItem(
                id=existing.id if existing else None,
                kunde_id=row.kunde_id,
                position_label=v_lbl.get().strip() or f"Position {len(items) + 1}",
                base_price=basis_4,
                override_mode=existing.override_mode if existing else DE_TO_MODE.get(v_mode_de.get(), "inherit"),
                override_raw=existing.override_raw if existing else v_raw.get().strip(),
                sort_order=existing.sort_order if existing else (len(items) + 1) * 10,
                gruppe_code=grp_val,
                katalog_id=selected_catalog_id["id"],
                katalog_preis_snapshot=snap_val,
                kunden_delta_pct=delta_4,
                sonder_delta_prozent=sonder_4,
                mwst_pct=mwst_2,
                brutto_aktiv=brutto_flag,
            )

        def add_pos() -> None:
            items.append(build_item_from_inputs(None))
            refresh_tree()

        def update_pos() -> None:
            sel = tree.selection()
            if not sel:
                return
            idx = int(sel[0])
            items[idx] = build_item_from_inputs(items[idx])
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
                    items[idx] = build_item_from_inputs(items[idx])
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
        ttk.Button(btns, text="- Entfernen", style="Danger.TButton", command=del_pos).pack(side=tk.LEFT)
        ttk.Button(btns, text="Abbrechen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="Speichern", style="Primary.TButton", command=save_all).pack(side=tk.RIGHT)
        dlg.grab_set()

    def _run_four_phase(self) -> None:
        self._recalc_preview()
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
        pin_dlg.configure(bg=PALETTE["bg_app"])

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

        ttk.Button(frm, text="Bestätigen", style="Primary.TButton", command=check_pin).pack(side=tk.RIGHT)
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
            disc = self.discounts_map.get(r.kunde_id, [])
            items = self.prices_map.get(r.kunde_id, [])

            store = self._get_pos_checks(r.kunde_id, items) if items else {}
            active_items = [
                it for idx, it in enumerate(items) if bool(store.get(self._pos_key(it, idx), True))
            ]
            if active_items:
                pct_values: list[Decimal] = []
                for it in active_items:
                    res = compute_position_pricing_decimal(
                        it,
                        tier,
                        fallback_pct,
                        group_rates_pct=rates,
                        customer_brutto_aktiv=r.brutto_aktiv,
                        discount_groups=disc,
                    )
                    pct_values.append(res.group_pct)
                eff_val = float(sum(pct_values, Decimal("0")) / Decimal(len(pct_values)))
            else:
                dummy = CustomerPriceItem(
                    id=None,
                    kunde_id=r.kunde_id,
                    position_label="Basis",
                    base_price=r.alter_preis,
                    override_mode="inherit",
                    override_raw="",
                    sort_order=10,
                    mwst_pct=Decimal("19.00"),
                    brutto_aktiv=None,
                )
                res = compute_position_pricing_decimal(
                    dummy,
                    tier,
                    fallback_pct,
                    group_rates_pct=rates,
                    customer_brutto_aktiv=r.brutto_aktiv,
                    discount_groups=disc,
                )
                eff_val = float(res.group_pct)
            eff_rows.append((r, eff_val))

        conn = self._open_db(read_only=False)
        try:
            with conn:
                for r, eff_val in eff_rows:
                    steig_pct = float(
                        to_decimal(eff_val, "0").quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
                    )
                    conn.execute(
                        """
                        UPDATE kunden
                        SET alter_preis=?, neuer_preis=?, differenz=?, steigerung_prozent=?, qualitaet_code=?
                        WHERE id=?
                        """,
                        (
                            float(r.alter_preis),
                            float(r.neuer_preis),
                            float(r.differenz),
                            steig_pct,
                            r.tier_code,
                            r.kunde_id,
                        ),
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

        self._booked_in_session = True
        for r in selected:
            self._booked_customer_ids.add(r.kunde_id)
        self._bookmarked_customer_ids.clear()
        self.status_var.set(f"4/4 abgeschlossen · Backup: {backup_file.name}")
        self._recalc_preview()
        if self.on_completed:
            self.on_completed()
        messagebox.showinfo(
            "Abgeschlossen",
            f"{len(selected)} Kunde(n) für {jahr} gebucht.\nBackup: {backup_file}",
            parent=self,
        )