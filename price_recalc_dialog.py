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

from price_calc_engine import (
    CustomerPriceItem,
    QualityTier,
    compute_item_effective_pct,
    load_customer_prices,
    to_decimal,
)

BANNER_BG = "#d97706"
BANNER_FG = "#ffffff"

MODE_TO_DE = {
    "inherit": "Stufen-Standard",
    "pct": "Fester %",
    "ratio": "Anteil / Bruch",
}
DE_TO_MODE = {v: k for k, v in MODE_TO_DE.items()}

BASIS_KUNDENPREIS = "Kundenpreis (Standard)"
BASIS_POSITIONEN = "Positionssumme (falls vorhanden)"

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
        elif "raw_value" in params:
            kwargs["raw_value"] = value_raw
        elif "wert" in params:
            kwargs["wert"] = value_raw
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


class PriceRecalcDialog(tk.Toplevel):
    def __init__(
        self,
        parent: tk.Misc,
        db_path: Path,
        on_completed: Optional[Callable[[], None]] = None,
    ) -> None:
        super().__init__(parent)
        self.db_path = Path(db_path)
        self.on_completed = on_completed

        self.title("Neuberechnung Preise !!!Achtung!!!")
        self.transient(parent)
        self.geometry("1040x650")
        self.minsize(780, 480)

        self.rows_data: list[_CustomerPreviewRow] = []
        self.pass_vars: dict[int, tk.BooleanVar] = {}
        self.tiers_cache: list = []
        self._start_state = "yellow"
        self._start_reason = "Noch nicht geprüft."

        self._build_ui()
        self.deiconify()
        self.lift()
        self.update_idletasks()
        self.update()

        try:
            self._ensure_schema_ready()
            self._load_tiers()
            self._load_customers()
            self._recalc_preview()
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
        conn = sqlite3.connect(str(self.db_path), timeout=30.0)
        conn.row_factory = sqlite3.Row
        try:
            conn.execute("PRAGMA busy_timeout = 30000")
        except Exception:
            pass
        if read_only:
            try:
                conn.execute("PRAGMA query_only = ON")
            except Exception:
                pass
        return conn

    def _ensure_schema_ready(self) -> None:
        conn = self._open_db(read_only=False)
        try:
            with conn:
                conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS qualitaets_stufen (
                        code TEXT PRIMARY KEY,
                        label TEXT NOT NULL,
                        description TEXT NOT NULL DEFAULT '',
                        mode TEXT NOT NULL DEFAULT 'inherit',
                        value_raw TEXT NOT NULL DEFAULT '',
                        value_pct REAL NOT NULL DEFAULT 0,
                        ratio_num REAL NOT NULL DEFAULT 0,
                        ratio_den REAL NOT NULL DEFAULT 1,
                        cap_pct REAL NOT NULL DEFAULT 0,
                        sort_order INTEGER NOT NULL DEFAULT 0
                    )
                    """
                )
                tier_cols = {
                    str(r["name"])
                    for r in conn.execute("PRAGMA table_info(qualitaets_stufen)").fetchall()
                }
                for col, ddl in (
                    ("description", "TEXT NOT NULL DEFAULT ''"),
                    ("mode", "TEXT NOT NULL DEFAULT 'inherit'"),
                    ("value_raw", "TEXT NOT NULL DEFAULT ''"),
                    ("value_pct", "REAL NOT NULL DEFAULT 0"),
                    ("ratio_num", "REAL NOT NULL DEFAULT 0"),
                    ("ratio_den", "REAL NOT NULL DEFAULT 1"),
                    ("cap_pct", "REAL NOT NULL DEFAULT 0"),
                    ("sort_order", "INTEGER NOT NULL DEFAULT 0"),
                ):
                    if col not in tier_cols:
                        conn.execute(f"ALTER TABLE qualitaets_stufen ADD COLUMN {col} {ddl}")

                conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS kunden_preise (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        kunde_id INTEGER NOT NULL,
                        position_label TEXT NOT NULL,
                        base_price REAL NOT NULL DEFAULT 0,
                        override_mode TEXT NOT NULL DEFAULT 'inherit',
                        override_raw TEXT NOT NULL DEFAULT '',
                        sort_order INTEGER NOT NULL DEFAULT 0
                    )
                    """
                )
                price_cols = {
                    str(r["name"])
                    for r in conn.execute("PRAGMA table_info(kunden_preise)").fetchall()
                }
                for col, ddl in (
                    ("position_label", "TEXT NOT NULL DEFAULT 'Position'"),
                    ("base_price", "REAL NOT NULL DEFAULT 0"),
                    ("override_mode", "TEXT NOT NULL DEFAULT 'inherit'"),
                    ("override_raw", "TEXT NOT NULL DEFAULT ''"),
                    ("sort_order", "INTEGER NOT NULL DEFAULT 0"),
                ):
                    if col not in price_cols:
                        conn.execute(f"ALTER TABLE kunden_preise ADD COLUMN {col} {ddl}")

                conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS preis_historie (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        kunde_id INTEGER NOT NULL,
                        jahr INTEGER NOT NULL DEFAULT 0,
                        klasse_code INTEGER NOT NULL DEFAULT 0,
                        basis_preis REAL NOT NULL DEFAULT 0,
                        neuer_preis REAL NOT NULL DEFAULT 0,
                        prozent_angewendet REAL NOT NULL DEFAULT 0,
                        quelle TEXT NOT NULL DEFAULT ''
                    )
                    """
                )
                hist_cols = {
                    str(r["name"])
                    for r in conn.execute("PRAGMA table_info(preis_historie)").fetchall()
                }
                for col, ddl in (
                    ("jahr", "INTEGER NOT NULL DEFAULT 0"),
                    ("klasse_code", "INTEGER NOT NULL DEFAULT 0"),
                    ("basis_preis", "REAL NOT NULL DEFAULT 0"),
                    ("neuer_preis", "REAL NOT NULL DEFAULT 0"),
                    ("prozent_angewendet", "REAL NOT NULL DEFAULT 0"),
                    ("quelle", "TEXT NOT NULL DEFAULT ''"),
                ):
                    if col not in hist_cols:
                        conn.execute(f"ALTER TABLE preis_historie ADD COLUMN {col} {ddl}")

                kunden_cols = {
                    str(r["name"])
                    for r in conn.execute("PRAGMA table_info(kunden)").fetchall()
                }
                if "qualitaet_code" not in kunden_cols:
                    conn.execute(
                        "ALTER TABLE kunden ADD COLUMN qualitaet_code TEXT DEFAULT 'PREMIUM'"
                    )

                defaults = [
                    ("PREMIUM", "Premium-Kunde", "", "pct", "0", 0.0, 0.0, 1.0, 0.0, 10),
                    ("STANDARD", "Standard-Kunde", "", "inherit", "", 0.0, 0.0, 1.0, 0.0, 20),
                    ("VOLL", "Volle Weitergabe", "", "pct", "100", 100.0, 0.0, 1.0, 0.0, 30),
                ]
                for code, label, desc, mode, raw, pct, r_num, r_den, cap_pct, order in defaults:
                    conn.execute(
                        """
                        INSERT OR IGNORE INTO qualitaets_stufen(
                            code, label, description, mode, value_raw, value_pct, ratio_num, ratio_den, cap_pct, sort_order
                        )
                        VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (code, label, desc, mode, raw, pct, r_num, r_den, cap_pct, order),
                    )
        finally:
            conn.close()

    def _load_all_customer_prices_map(self) -> dict[int, list[CustomerPriceItem]]:
        grouped: dict[int, list[CustomerPriceItem]] = {}
        conn = self._open_db(read_only=True)
        try:
            rows = conn.execute(
                """
                SELECT id, kunde_id, position_label, base_price, override_mode, override_raw, sort_order
                FROM kunden_preise
                ORDER BY kunde_id, sort_order, id
                """
            ).fetchall()
            for r in rows:
                kid = int(r["kunde_id"])
                grouped.setdefault(kid, []).append(
                    CustomerPriceItem(
                        id=int(r["id"]),
                        kunde_id=kid,
                        position_label=str(r["position_label"] or "Position"),
                        base_price=to_decimal(r["base_price"], "0"),
                        override_mode=str(r["override_mode"] or "inherit"),
                        override_raw=str(r["override_raw"] or ""),
                        sort_order=int(r["sort_order"] or 0),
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
                    conn.execute(
                        """
                        INSERT INTO kunden_preise(
                            kunde_id, position_label, base_price, override_mode, override_raw, sort_order
                        )
                        VALUES(?, ?, ?, ?, ?, ?)
                        """,
                        (
                            kunde_id,
                            str(it.position_label or f"Position {idx}"),
                            float(it.base_price),
                            str(it.override_mode or "inherit"),
                            str(it.override_raw or ""),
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
            text="ACHTUNG: Neuberechnung & Buchung – Basis prüfen, Vorschau ansehen, dann Start.",
            bg=BANNER_BG,
            fg=BANNER_FG,
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill=tk.X)

        # Zeile 1: Parameter & Optionen (kompakt, nie abgeschnitten)
        row1 = ttk.Frame(self, padding=(10, 8, 10, 4))
        row1.pack(fill=tk.X)

        ttk.Label(row1, text="Zieljahr:").pack(side=tk.LEFT)
        self.v_year = tk.StringVar(value=str(datetime.now().year + 1))
        ttk.Entry(row1, textvariable=self.v_year, width=7).pack(side=tk.LEFT, padx=(4, 10))

        ttk.Label(row1, text="Tarif (%):").pack(side=tk.LEFT)
        self.v_tariff = tk.StringVar(value="5.0")
        ttk.Entry(row1, textvariable=self.v_tariff, width=7).pack(side=tk.LEFT, padx=(4, 10))

        ttk.Label(row1, text="Basis:").pack(side=tk.LEFT)
        self.v_basis = tk.StringVar(value=BASIS_KUNDENPREIS)
        cmb_basis = ttk.Combobox(
            row1,
            textvariable=self.v_basis,
            values=[BASIS_KUNDENPREIS, BASIS_POSITIONEN],
            state="readonly",
            width=28,
        )
        cmb_basis.pack(side=tk.LEFT, padx=(4, 10))
        cmb_basis.bind("<<ComboboxSelected>>", lambda _e: self._recalc_preview())

        ttk.Button(row1, text="Vorschau", command=self._recalc_preview).pack(side=tk.LEFT, padx=(0, 6))

        opts_btn = ttk.Menubutton(row1, text="Optionen ▾")
        opts_menu = tk.Menu(opts_btn, tearoff=False)
        opts_menu.add_command(label="Qualitäts-Kompass…", command=self._open_compass_dialog)
        opts_menu.add_command(label="Bestandspreise (1–40+)…", command=self._open_customer_prices_dialog)
        opts_menu.add_separator()
        opts_menu.add_command(label="Alle auf Ja", command=lambda: self._set_all_pass(True))
        opts_menu.add_command(label="Alle auf Nein", command=lambda: self._set_all_pass(False))
        opts_btn["menu"] = opts_menu
        opts_btn.pack(side=tk.LEFT)

        self.v_year.trace_add("write", lambda *_a: self._refresh_start_ampel())
        self.v_tariff.trace_add("write", lambda *_a: self._refresh_start_ampel())

        # Zeile 2: Bedienhilfe links, Abschluss-Buttons rechts (immer sichtbar)
        row2 = ttk.Frame(self, padding=(10, 2, 10, 6))
        row2.pack(fill=tk.X)

        ttk.Label(
            row2,
            text="Tipp: Rechtsklick in Tabelle für Stufe / Weiterreichen · Doppelklick öffnet Weiterreichen.",
            foreground="#555555",
        ).pack(side=tk.LEFT)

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

        wrap = ttk.Frame(self, padding=(10, 0, 10, 6))
        wrap.pack(fill=tk.BOTH, expand=True)
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(0, weight=1)

        cols = ("id", "firma", "person", "ort", "klasse", "stufe", "pos", "alt", "neu", "diff", "aktiv", "weiter")
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="browse")
        headers = {
            "id": "ID",
            "firma": "Firma",
            "person": "Person",
            "ort": "Ort",
            "klasse": "Kl.",
            "stufe": "Stufe",
            "pos": "Pos.",
            "alt": "Alt (€)",
            "neu": "Neu (€)",
            "diff": "Diff (€)",
            "aktiv": "Aktiv",
            "weiter": "Weiterreichen",
        }
        widths = {
            "id": 55,
            "firma": 205,
            "person": 135,
            "ort": 115,
            "klasse": 45,
            "stufe": 135,
            "pos": 50,
            "alt": 85,
            "neu": 85,
            "diff": 80,
            "aktiv": 55,
            "weiter": 95,
        }
        for c in cols:
            self.tree.heading(c, text=headers[c])
            anchor = tk.E if c in ("alt", "neu", "diff") else tk.W
            self.tree.column(c, width=widths[c], anchor=anchor, stretch=False)

        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<Double-1>", self._on_tree_double_click)
        self.tree.bind("<Button-3>", self._on_tree_context_menu)

        ysb = ttk.Scrollbar(wrap, orient=tk.VERTICAL, command=self.tree.yview)
        xsb = ttk.Scrollbar(wrap, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")

        self.status_var = tk.StringVar(value="Bereit.")
        ttk.Label(self, textvariable=self.status_var, padding=(10, 2, 10, 8), foreground="#444444").pack(
            anchor=tk.W
        )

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
            errors.append("Tarif (%) enthält ungültige Zeichen.")
        else:
            try:
                tariff_val = Decimal(tariff_raw)
                if tariff_val < Decimal("-100") or tariff_val > Decimal("500"):
                    errors.append("Tarif (%) liegt außerhalb des erlaubten Bereichs (-100 bis 500).")
                elif tariff_val == Decimal("0"):
                    warnings.append("Tarif (%) steht auf 0.0 (keine Tarifänderung).")
            except InvalidOperation:
                errors.append("Tarif (%) ist keine gültige Zahl.")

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

    def _load_tiers(self) -> None:
        conn = self._open_db(read_only=True)
        try:
            cols = {
                str(r["name"])
                for r in conn.execute("PRAGMA table_info(qualitaets_stufen)").fetchall()
            }
            order_expr = "sort_order, code" if "sort_order" in cols else "code"
            if "value_raw" in cols:
                raw_expr = "value_raw"
            elif "raw_value" in cols:
                raw_expr = "raw_value"
            elif "value_pct" in cols:
                raw_expr = "CAST(value_pct AS TEXT)"
            else:
                raw_expr = "''"
            sort_expr = "sort_order" if "sort_order" in cols else "0"
            mode_expr = "mode" if "mode" in cols else "'inherit'"
            rows = conn.execute(
                f"SELECT code, label, {mode_expr} AS mode, {raw_expr} AS value_raw, {sort_expr} AS sort_order "
                f"FROM qualitaets_stufen ORDER BY {order_expr}"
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

    def _load_customers(self) -> None:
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
            self.pass_vars[kid] = tk.BooleanVar(value=False)

    def _selected_row(self) -> Optional[_CustomerPreviewRow]:
        sel = self.tree.selection()
        if not sel:
            return None
        kid = int(sel[0])
        for r in self.rows_data:
            if r.kunde_id == kid:
                return r
        return None

    def _set_all_pass(self, enabled: bool) -> None:
        for var in self.pass_vars.values():
            var.set(enabled)
        self._render_tree()
        self._refresh_start_ampel()

    def _set_row_tier(self, row: _CustomerPreviewRow, tier_code: str) -> None:
        try:
            conn = self._open_db(read_only=False)
            try:
                with conn:
                    conn.execute(
                        "UPDATE kunden SET qualitaet_code=? WHERE id=?",
                        (tier_code, row.kunde_id),
                    )
            finally:
                conn.close()
            row.tier_code = tier_code
            self._recalc_preview()
        except Exception as exc:
            messagebox.showerror("Schreibfehler", f"Stufe konnte nicht gespeichert werden:\n{exc}", parent=self)

    def _recalc_preview(self) -> None:
        self.configure(cursor="watch")
        try:
            tariff = to_decimal(self.v_tariff.get(), "0")
            tiers = self._tiers_map()
            prices_map = self._load_all_customer_prices_map()
            use_positions = (self.v_basis.get() == BASIS_POSITIONEN)
            enabled_count = 0
            pos_customers = 0

            for r in self.rows_data:
                tier = tiers.get(r.tier_code) or _make_quality_tier(code=r.tier_code, label=r.tier_code)
                items = prices_map.get(r.kunde_id, [])
                r.pos_count = len(items)
                if items:
                    pos_customers += 1

                if use_positions and items:
                    alt_sum = Decimal("0")
                    neu_sum = Decimal("0")
                    for it in items:
                        eff = compute_item_effective_pct(it, tier, tariff)
                        neu_it = (it.base_price * (Decimal("1") + eff / Decimal("100"))).quantize(
                            Decimal("0.01"), rounding=ROUND_HALF_UP
                        )
                        alt_sum += it.base_price
                        neu_sum += neu_it
                    r.alter_preis = alt_sum.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    r.neuer_preis = neu_sum.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                else:
                    r.alter_preis = r.kunden_preis.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    dummy = CustomerPriceItem(
                        id=None,
                        kunde_id=r.kunde_id,
                        position_label="Basis",
                        base_price=r.alter_preis,
                        override_mode="inherit",
                        override_raw="",
                        sort_order=10,
                    )
                    eff = compute_item_effective_pct(dummy, tier, tariff)
                    r.neuer_preis = (r.alter_preis * (Decimal("1") + eff / Decimal("100"))).quantize(
                        Decimal("0.01"), rounding=ROUND_HALF_UP
                    )

                r.differenz = (r.neuer_preis - r.alter_preis).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                if self.pass_vars.get(r.kunde_id) and self.pass_vars[r.kunde_id].get():
                    enabled_count += 1

            self._render_tree()
            self._refresh_start_ampel()
            basis_kurz = "Positionen" if use_positions else "Kundenpreis"
            self.status_var.set(
                f"Vorschau ({basis_kurz}): {len(self.rows_data)} Kunden · "
                f"Mit Positionen: {pos_customers} · Freigegeben: {enabled_count}"
            )
        finally:
            self.configure(cursor="")

    def _render_tree(self) -> None:
        tiers = self._tiers_map()
        self.tree.delete(*self.tree.get_children())
        for r in self.rows_data:
            tier_obj = tiers.get(r.tier_code)
            tier_label = getattr(tier_obj, "label", r.tier_code) if tier_obj else r.tier_code
            pass_flag = self.pass_vars.get(r.kunde_id)
            weiter_txt = "Ja" if (pass_flag and pass_flag.get()) else "Nein"
            self.tree.insert(
                "",
                tk.END,
                iid=str(r.kunde_id),
                values=(
                    r.kunde_id,
                    r.firma or r.extern_key,
                    r.person,
                    r.ort,
                    r.klasse_code,
                    tier_label,
                    str(r.pos_count) if r.pos_count else "",
                    f"{r.alter_preis:.2f}",
                    f"{r.neuer_preis:.2f}",
                    f"{r.differenz:+.2f}",
                    "Ja" if r.sendung_aktiv else "Nein",
                    weiter_txt,
                ),
            )

    def _on_tree_double_click(self, _event: tk.Event) -> None:
        row = self._selected_row()
        if not row:
            return
        var = self.pass_vars[row.kunde_id]
        var.set(not var.get())
        self._render_tree()
        self._refresh_start_ampel()

    def _on_tree_context_menu(self, event: tk.Event) -> None:
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        self.tree.selection_set(iid)
        row = self._selected_row()
        if not row:
            return

        menu = tk.Menu(self, tearoff=False)
        var = self.pass_vars[row.kunde_id]
        menu.add_command(
            label="Weiterreichen: Nein" if var.get() else "Weiterreichen: Ja",
            command=lambda: (var.set(not var.get()), self._render_tree(), self._refresh_start_ampel()),
        )
        menu.add_command(label="Bestandspreise (1–40+)…", command=self._open_customer_prices_dialog)

        if self.tiers_cache:
            tier_menu = tk.Menu(menu, tearoff=False)
            for t in self.tiers_cache:
                code = str(getattr(t, "code", ""))
                lbl = str(getattr(t, "label", code))
                tier_menu.add_command(label=lbl, command=lambda c=code: self._set_row_tier(row, c))
            menu.add_cascade(label="Stufe setzen", menu=tier_menu)

        menu.tk_popup(event.x_root, event.y_root)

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
            tree.insert(
                "",
                tk.END,
                iid=code,
                values=(code, label, MODE_TO_DE.get(mode, mode), raw),
            )

        edit_frm = ttk.Frame(frm, padding=(0, 8, 0, 0))
        edit_frm.pack(fill=tk.X)

        v_code = tk.StringVar()
        v_label = tk.StringVar()
        v_mode_de = tk.StringVar(value=MODE_TO_DE["pct"])
        v_raw = tk.StringVar()

        ttk.Entry(edit_frm, textvariable=v_code, width=14).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Entry(edit_frm, textvariable=v_label, width=24).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Combobox(
            edit_frm,
            textvariable=v_mode_de,
            values=list(MODE_TO_DE.values()),
            state="readonly",
            width=16,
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
            try:
                conn = self._open_db(read_only=False)
                try:
                    cols = {
                        str(r["name"])
                        for r in conn.execute("PRAGMA table_info(qualitaets_stufen)").fetchall()
                    }
                    with conn:
                        if "value_pct" in cols:
                            conn.execute(
                                """
                                INSERT INTO qualitaets_stufen(code, label, mode, value_raw, value_pct, sort_order)
                                VALUES(?, ?, ?, ?, ?, 50)
                                ON CONFLICT(code) DO UPDATE SET
                                    label=excluded.label,
                                    mode=excluded.mode,
                                    value_raw=excluded.value_raw,
                                    value_pct=excluded.value_pct
                                """,
                                (code, label, mode, raw, pct_val),
                            )
                        else:
                            conn.execute(
                                """
                                INSERT INTO qualitaets_stufen(code, label, mode, value_raw, sort_order)
                                VALUES(?, ?, ?, ?, 50)
                                ON CONFLICT(code) DO UPDATE SET
                                    label=excluded.label,
                                    mode=excluded.mode,
                                    value_raw=excluded.value_raw
                                """,
                                (code, label, mode, raw),
                            )
                finally:
                    conn.close()
                self._load_tiers()
                dlg.destroy()
                self._recalc_preview()
            except Exception as exc:
                messagebox.showerror("Schreibfehler", f"Stufe konnte nicht gespeichert werden:\n{exc}", parent=dlg)

        ttk.Button(edit_frm, text="Speichern", command=save_tier).pack(side=tk.RIGHT)
        ttk.Button(edit_frm, text="Schließen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(0, 4))
        dlg.grab_set()

    def _open_customer_prices_dialog(self) -> None:
        row = self._selected_row()
        if not row:
            messagebox.showinfo("Hinweis", "Bitte zuerst einen Kunden in der Tabelle auswählen.", parent=self)
            return

        tariff = to_decimal(self.v_tariff.get(), "0")
        tier = self._tiers_map().get(row.tier_code) or _make_quality_tier(code=row.tier_code, label=row.tier_code)
        items = [
            CustomerPriceItem(
                id=it.id,
                kunde_id=it.kunde_id,
                position_label=it.position_label,
                base_price=it.base_price,
                override_mode=it.override_mode,
                override_raw=it.override_raw,
                sort_order=it.sort_order,
            )
            for it in load_customer_prices(self.db_path, row.kunde_id)
        ]

        dlg = tk.Toplevel(self)
        dlg.title(f"Bestandspreise (1–40+) – {row.firma or row.extern_key}")
        dlg.transient(self)
        dlg.geometry("860x440")
        dlg.minsize(760, 360)

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(2, weight=1)

        top = ttk.Frame(frm)
        top.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        ttk.Label(top, text="Bezeichnung:").pack(side=tk.LEFT)
        v_lbl = tk.StringVar(value="Basispreis")
        ttk.Entry(top, textvariable=v_lbl, width=18).pack(side=tk.LEFT, padx=(4, 8))

        ttk.Label(top, text="Preis (€):").pack(side=tk.LEFT)
        v_price = tk.StringVar(value=f"{row.kunden_preis:.2f}")
        ttk.Entry(top, textvariable=v_price, width=10).pack(side=tk.LEFT, padx=(4, 8))

        ttk.Label(top, text="Modus:").pack(side=tk.LEFT)
        v_mode_de = tk.StringVar(value=MODE_TO_DE["inherit"])
        ttk.Combobox(
            top,
            textvariable=v_mode_de,
            values=list(MODE_TO_DE.values()),
            state="readonly",
            width=16,
        ).pack(side=tk.LEFT, padx=(4, 8))

        ttk.Label(top, text="% / Bruch:").pack(side=tk.LEFT)
        v_raw = tk.StringVar(value="")
        ttk.Entry(top, textvariable=v_raw, width=10).pack(side=tk.LEFT, padx=(4, 0))

        btns = ttk.Frame(frm)
        btns.grid(row=1, column=0, sticky="ew", pady=(0, 8))

        cols = ("idx", "label", "base", "mode", "raw", "eff", "new")
        tree = ttk.Treeview(frm, columns=cols, show="headings", height=8)
        for c, h, w in (
            ("idx", "#", 45),
            ("label", "Bezeichnung", 190),
            ("base", "Basis (€)", 95),
            ("mode", "Modus", 125),
            ("raw", "% / Bruch", 95),
            ("eff", "Eff. %", 90),
            ("new", "Neu (€)", 95),
        ):
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor=tk.E if c in ("base", "eff", "new") else tk.W)
        tree.grid(row=2, column=0, sticky="nsew")

        def refresh_tree() -> None:
            tree.delete(*tree.get_children())
            for i, it in enumerate(items, start=1):
                eff = compute_item_effective_pct(it, tier, tariff)
                neu = (it.base_price * (Decimal("1") + eff / Decimal("100"))).quantize(
                    Decimal("0.01"), rounding=ROUND_HALF_UP
                )
                mode_label = MODE_TO_DE.get(it.override_mode, it.override_mode)
                tree.insert(
                    "",
                    tk.END,
                    iid=str(i - 1),
                    values=(
                        i,
                        it.position_label,
                        f"{it.base_price:.2f}",
                        mode_label,
                        it.override_raw,
                        f"{eff:.2f}%",
                        f"{neu:.2f}",
                    ),
                )

        def on_select(_e=None) -> None:
            sel = tree.selection()
            if not sel:
                return
            it = items[int(sel[0])]
            v_lbl.set(it.position_label)
            v_price.set(f"{it.base_price:.2f}")
            v_mode_de.set(MODE_TO_DE.get(it.override_mode, MODE_TO_DE["inherit"]))
            v_raw.set(it.override_raw)

        tree.bind("<<TreeviewSelect>>", on_select)
        refresh_tree()

        def current_mode_code() -> str:
            return DE_TO_MODE.get(v_mode_de.get(), "inherit")

        def add_pos() -> None:
            items.append(
                CustomerPriceItem(
                    id=None,
                    kunde_id=row.kunde_id,
                    position_label=v_lbl.get().strip() or f"Position {len(items) + 1}",
                    base_price=to_decimal(v_price.get()).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
                    override_mode=current_mode_code(),
                    override_raw=v_raw.get().strip(),
                    sort_order=(len(items) + 1) * 10,
                )
            )
            refresh_tree()

        def update_pos() -> None:
            sel = tree.selection()
            if not sel:
                return
            it = items[int(sel[0])]
            it.position_label = v_lbl.get().strip() or it.position_label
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
                    new_lbl = v_lbl.get().strip() or it.position_label
                    new_base = to_decimal(v_price.get()).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    new_mode = current_mode_code()
                    new_raw = v_raw.get().strip()
                    if (
                        new_lbl != it.position_label
                        or new_base != it.base_price
                        or new_mode != it.override_mode
                        or new_raw != it.override_raw
                    ):
                        it.position_label = new_lbl
                        it.base_price = new_base
                        it.override_mode = new_mode
                        it.override_raw = new_raw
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
            messagebox.showinfo("Hinweis", "Bitte mindestens einen Kunden auf „Ja“ setzen.", parent=self)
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

        tariff = to_decimal(self.v_tariff.get(), "0")
        tiers = self._tiers_map()
        prices_map = self._load_all_customer_prices_map()
        use_positions = (self.v_basis.get() == BASIS_POSITIONEN)

        eff_rows: list[tuple[_CustomerPreviewRow, float]] = []
        for r in selected:
            tier = tiers.get(r.tier_code) or _make_quality_tier(code=r.tier_code, label=r.tier_code)
            items = prices_map.get(r.kunde_id, [])
            if use_positions and items:
                eff = compute_item_effective_pct(items[0], tier, tariff)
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
                eff = compute_item_effective_pct(dummy, tier, tariff)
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
