from __future__ import annotations

import sqlite3
import tkinter as tk
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from tkinter import messagebox, ttk
from typing import Any, Callable, Optional

from price_calc_engine import CustomerPriceItem
from price_recalc_dialog import PriceRecalcDialog


@dataclass
class VersandPuffer:
    """Getrennter Puffer für Standard-Serienbrief vs. Preisänderungs-Serienbrief."""

    mode: str = "standard"  # "standard" | "price_change"
    price_change_customers: dict[int, list[CustomerPriceItem]] = field(default_factory=dict)

    def set_price_change_batch(self, batch: dict[int, list[CustomerPriceItem]]) -> None:
        self.price_change_customers = {int(k): list(v) for k, v in batch.items()}
        self.mode = "price_change"

    def clear_price_change(self) -> None:
        self.price_change_customers.clear()
        if self.mode == "price_change":
            self.mode = "standard"


class PreiseAnpassungenTab(ttk.Frame):
    """Eigener Reiter (leicht grün) für globale Einstellungen, Neuberechnung, Tabelle und Puffer."""

    def __init__(
        self,
        parent: tk.Misc,
        get_db_path: Callable[[], Optional[Path]],
        get_read_only: Callable[[], bool],
        puffer: VersandPuffer,
        on_after_recalc: Optional[Callable[[], None]] = None,
        on_open_mail_tab: Optional[Callable[[str], None]] = None,
    ) -> None:
        super().__init__(parent)
        self.get_db_path = get_db_path
        self.get_read_only = get_read_only
        self.puffer = puffer
        self.on_after_recalc = on_after_recalc
        self.on_open_mail_tab = on_open_mail_tab

        self._rows_cache: list[dict[str, Any]] = []
        self._filter_after_id: Optional[str] = None

        self._build_ui()
        self.reload_table()
        self.refresh_buffer_status()

    def _build_ui(self) -> None:
        style = ttk.Style(self)
        style.configure("GreenArea.TFrame", background="#f4fbf6")
        style.configure("GreenCard.TLabelframe", background="#eef8f1")
        style.configure(
            "GreenCard.TLabelframe.Label",
            background="#eef8f1",
            foreground="#166534",
            font=("Segoe UI", 9, "bold"),
        )

        root = ttk.Frame(self, style="GreenArea.TFrame", padding=12)
        root.pack(fill=tk.BOTH, expand=True)
        root.columnconfigure(0, weight=1)
        root.rowconfigure(2, weight=1)

        # Kopfzeile
        hdr = ttk.Frame(root, style="GreenArea.TFrame")
        hdr.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ttk.Label(
            hdr,
            text="Preise & Anpassungen",
            font=("Segoe UI", 13, "bold"),
            background="#f4fbf6",
            foreground="#14532d",
        ).pack(side=tk.LEFT)

        self.lbl_status = ttk.Label(
            hdr,
            text="",
            background="#f4fbf6",
            foreground="#166534",
            font=("Segoe UI", 9, "bold"),
        )
        self.lbl_status.pack(side=tk.RIGHT)

        # Globale Einstellungen + Aktionen
        top_grid = ttk.Frame(root, style="GreenArea.TFrame")
        top_grid.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        top_grid.columnconfigure(1, weight=1)

        cfg = ttk.LabelFrame(
            top_grid,
            text="Globale Einstellungen",
            style="GreenCard.TLabelframe",
            padding=10,
        )
        cfg.grid(row=0, column=0, sticky="ns", padx=(0, 8))

        self.v_jahr = tk.StringVar(value=str(datetime.now().year + 1))
        self.v_tarif = tk.StringVar(value="5.0")

        ttk.Label(cfg, text="Zieljahr:", background="#eef8f1").grid(row=0, column=0, sticky=tk.W, padx=(0, 6))
        ttk.Entry(cfg, textvariable=self.v_jahr, width=8).grid(row=0, column=1, sticky=tk.W, padx=(0, 12))
        ttk.Label(cfg, text="Tarif (%):", background="#eef8f1").grid(row=0, column=2, sticky=tk.W, padx=(0, 6))
        ttk.Entry(cfg, textvariable=self.v_tarif, width=8).grid(row=0, column=3, sticky=tk.W)

        actions = ttk.LabelFrame(
            top_grid,
            text="Aktionen & Versand-Puffer",
            style="GreenCard.TLabelframe",
            padding=10,
        )
        actions.grid(row=0, column=1, sticky="ew")

        ttk.Button(
            actions,
            text="Neuberechnung öffnen…",
            command=self.open_recalc,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            actions,
            text="Geänderte vormerken",
            command=self.stage_changed_customers,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            actions,
            text="Markierte vormerken",
            command=self.stage_selected_customers,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            actions,
            text="Auswahl leeren",
            command=self.clear_buffer,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            actions,
            text="Neu laden",
            command=self.reload_table,
        ).pack(side=tk.LEFT, padx=(0, 6))
        if self.on_open_mail_tab:
            ttk.Button(
                actions,
                text="Zum Preis-Serienbrief",
                command=lambda: self.on_open_mail_tab("price_change"),
            ).pack(side=tk.RIGHT)

        # Tabelle + Filter
        table_box = ttk.LabelFrame(
            root,
            text="Kundenpreis-Übersicht (geänderte Preise hervorgehoben)",
            style="GreenCard.TLabelframe",
            padding=8,
        )
        table_box.grid(row=2, column=0, sticky="nsew")
        table_box.columnconfigure(0, weight=1)
        table_box.rowconfigure(1, weight=1)

        flt = ttk.Frame(table_box, style="GreenArea.TFrame")
        flt.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        self.v_search = tk.StringVar()
        self.v_only_changed = tk.BooleanVar(value=False)

        ttk.Label(flt, text="Suche:", background="#f4fbf6").pack(side=tk.LEFT, padx=(0, 6))
        ent = ttk.Entry(flt, textvariable=self.v_search, width=32)
        ent.pack(side=tk.LEFT, padx=(0, 10))
        ent.bind("<KeyRelease>", lambda _e: self._schedule_filter())

        ttk.Checkbutton(
            flt,
            text="Nur geänderte Kunden (Differenz ≠ 0)",
            variable=self.v_only_changed,
            command=self._apply_filter,
        ).pack(side=tk.LEFT, padx=(0, 10))

        ttk.Button(flt, text="Filter zurücksetzen", command=self._reset_filter).pack(side=tk.LEFT)

        cols = ("id", "firma", "klasse", "alter_preis", "steigerung", "neuer_preis", "differenz", "puffer")
        self.tree = ttk.Treeview(table_box, columns=cols, show="headings", selectmode="extended", height=12)
        headers = {
            "id": ("ID", 58, "e"),
            "firma": ("Firma / Kunde", 260, "w"),
            "klasse": ("Klasse", 95, "w"),
            "alter_preis": ("Alt (€)", 105, "e"),
            "steigerung": ("Steigerung %", 110, "e"),
            "neuer_preis": ("Neu (€)", 105, "e"),
            "differenz": ("Diff (€)", 105, "e"),
            "puffer": ("Vorgemerkt", 105, "center"),
        }
        for c, (title, w, anchor) in headers.items():
            self.tree.heading(c, text=title)
            self.tree.column(c, width=w, anchor=anchor)

        self.tree.tag_configure("changed", background="#dcfce7", foreground="#14532d")
        self.tree.tag_configure("staged", background="#fef9c3", foreground="#713f12")

        ysb = ttk.Scrollbar(table_box, orient=tk.VERTICAL, command=self.tree.yview)
        xsb = ttk.Scrollbar(table_box, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)

        self.tree.grid(row=1, column=0, sticky="nsew")
        ysb.grid(row=1, column=1, sticky="ns")
        xsb.grid(row=2, column=0, sticky="ew")

    def _schedule_filter(self) -> None:
        if self._filter_after_id is not None:
            self.after_cancel(self._filter_after_id)
        self._filter_after_id = self.after(150, self._apply_filter)

    def _reset_filter(self) -> None:
        self.v_search.set("")
        self.v_only_changed.set(False)
        self._apply_filter()

    @staticmethod
    def _fmt_num(val: Any) -> str:
        try:
            return f"{float(val):.2f}"
        except (TypeError, ValueError):
            return "0.00"

    def reload_table(self) -> None:
        self._rows_cache.clear()
        db_path = self.get_db_path()
        if not db_path or not db_path.exists():
            self._apply_filter()
            return

        try:
            conn = sqlite3.connect(str(db_path))
            conn.row_factory = sqlite3.Row
            try:
                cols = {str(r["name"]) for r in conn.execute("PRAGMA table_info(kunden)").fetchall()}
                expr_firma = "firma" if "firma" in cols else "''"
                expr_klasse = "klasse_code" if "klasse_code" in cols else "''"
                expr_alt = "alter_preis" if "alter_preis" in cols else "0"
                expr_pct = "steigerung_prozent" if "steigerung_prozent" in cols else "0"
                expr_neu = "neuer_preis" if "neuer_preis" in cols else "0"
                expr_diff = "differenz" if "differenz" in cols else "0"

                sql = f"""
                    SELECT
                        id,
                        {expr_firma} AS firma,
                        {expr_klasse} AS klasse,
                        {expr_alt} AS alter_preis,
                        {expr_pct} AS steigerung_prozent,
                        {expr_neu} AS neuer_preis,
                        {expr_diff} AS differenz
                    FROM kunden
                    ORDER BY firma COLLATE NOCASE, id
                """
                rows = conn.execute(sql).fetchall()
                self._rows_cache = [dict(r) for r in rows]
            finally:
                conn.close()
        except sqlite3.Error as exc:
            messagebox.showerror("DB-Fehler", f"Kundenpreise konnten nicht geladen werden:\n{exc}", parent=self)
            self._rows_cache = []

        self._apply_filter()

    def _apply_filter(self) -> None:
        self._filter_after_id = None
        self.tree.delete(*self.tree.get_children())

        needle = (self.v_search.get() or "").strip().lower()
        only_changed = bool(self.v_only_changed.get())
        staged_ids = set(self.puffer.price_change_customers.keys())

        for r in self._rows_cache:
            kid = int(r.get("id") or 0)
            firma = str(r.get("firma") or "")
            klasse = str(r.get("klasse") or "")
            try:
                diff = float(r.get("differenz") or 0.0)
            except (TypeError, ValueError):
                diff = 0.0

            is_changed = abs(diff) > 1e-6
            is_staged = kid in staged_ids

            if only_changed and not is_changed:
                continue
            if needle and needle not in firma.lower() and needle not in klasse.lower() and needle not in str(kid):
                continue

            tags: list[str] = []
            if is_staged:
                tags.append("staged")
            elif is_changed:
                tags.append("changed")

            self.tree.insert(
                "",
                tk.END,
                iid=str(kid),
                values=(
                    kid,
                    firma,
                    klasse,
                    self._fmt_num(r.get("alter_preis")),
                    self._fmt_num(r.get("steigerung_prozent")),
                    self._fmt_num(r.get("neuer_preis")),
                    self._fmt_num(diff),
                    "Ja" if is_staged else "",
                ),
                tags=tags,
            )

    def stage_changed_customers(self) -> None:
        batch: dict[int, list[CustomerPriceItem]] = dict(self.puffer.price_change_customers)
        added = 0
        for r in self._rows_cache:
            kid = int(r.get("id") or 0)
            try:
                diff = float(r.get("differenz") or 0.0)
            except (TypeError, ValueError):
                diff = 0.0
            if abs(diff) > 1e-6 and kid not in batch:
                batch[kid] = []
                added += 1
        if not batch:
            messagebox.showinfo("Hinweis", "Keine geänderten Kunden (Differenz ≠ 0) gefunden.", parent=self)
            return
        self.puffer.set_price_change_batch(batch)
        self.refresh_buffer_status()
        self._apply_filter()
        messagebox.showinfo("Vorgemerkt", f"{added} geänderte Kunden ergänzt (gesamt: {len(batch)}).", parent=self)

    def stage_selected_customers(self) -> None:
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Hinweis", "Bitte zuerst eine oder mehrere Zeilen markieren.", parent=self)
            return
        batch: dict[int, list[CustomerPriceItem]] = dict(self.puffer.price_change_customers)
        for iid in sel:
            try:
                kid = int(iid)
            except ValueError:
                continue
            batch.setdefault(kid, [])
        self.puffer.set_price_change_batch(batch)
        self.refresh_buffer_status()
        self._apply_filter()

    def refresh_buffer_status(self) -> None:
        cnt = len(self.puffer.price_change_customers)
        mode_txt = "Preisänderung (price_change)" if self.puffer.mode == "price_change" else "Standard (standard)"
        self.lbl_status.configure(text=f"Modus: {mode_txt} · Vorgemerkt: {cnt}")

    def clear_buffer(self) -> None:
        self.puffer.clear_price_change()
        self.refresh_buffer_status()
        self._apply_filter()

    def open_recalc(self) -> None:
        db_path = self.get_db_path()
        if not db_path or not db_path.exists():
            messagebox.showwarning("Keine Datenbank", "Bitte zuerst eine data.db verbinden.", parent=self)
            return
        if self.get_read_only():
            messagebox.showwarning(
                "Nur lesend",
                "Schreibende Aktionen sind im Read-Only-Modus gesperrt.",
                parent=self,
            )
            return

        def _on_positions_for_doc(kunde_id: int, items: list[CustomerPriceItem]) -> None:
            merged = dict(self.puffer.price_change_customers)
            merged[int(kunde_id)] = list(items)
            self.puffer.set_price_change_batch(merged)
            self.refresh_buffer_status()
            self._apply_filter()

        def _on_done() -> None:
            self.reload_table()
            self.refresh_buffer_status()
            if self.on_after_recalc:
                self.on_after_recalc()

        dlg = PriceRecalcDialog(
            self,
            db_path=db_path,
            on_completed=_on_done,
            on_positions_for_doc=_on_positions_for_doc,
        )
        try:
            dlg.v_year.set(self.v_jahr.get().strip() or dlg.v_year.get())
            dlg.v_tariff.set(self.v_tarif.get().strip() or dlg.v_tariff.get())
            dlg._recalc_preview()
        except Exception:
            pass
