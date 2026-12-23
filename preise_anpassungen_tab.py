from __future__ import annotations

import tkinter as tk
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from tkinter import messagebox, ttk
from typing import Callable, Optional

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
    """Eigener Reiter (leicht grün) für globale Einstellungen, Neuberechnung und Puffer."""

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

        self._build_ui()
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

        root = ttk.Frame(self, style="GreenArea.TFrame", padding=14)
        root.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            root,
            text="Preise & Anpassungen",
            font=("Segoe UI", 13, "bold"),
            background="#f4fbf6",
            foreground="#14532d",
        ).pack(anchor=tk.W, pady=(0, 10))

        cfg = ttk.LabelFrame(
            root,
            text="Globale Einstellungen",
            style="GreenCard.TLabelframe",
            padding=12,
        )
        cfg.pack(fill=tk.X, pady=(0, 10))

        self.v_jahr = tk.StringVar(value=str(datetime.now().year + 1))
        self.v_tarif = tk.StringVar(value="5.0")

        ttk.Label(cfg, text="Standard-Zieljahr:", background="#eef8f1").grid(
            row=0, column=0, sticky=tk.W, padx=(0, 6)
        )
        ttk.Entry(cfg, textvariable=self.v_jahr, width=10).grid(
            row=0, column=1, sticky=tk.W, padx=(0, 18)
        )
        ttk.Label(cfg, text="Standard-Tarif (%):", background="#eef8f1").grid(
            row=0, column=2, sticky=tk.W, padx=(0, 6)
        )
        ttk.Entry(cfg, textvariable=self.v_tarif, width=10).grid(row=0, column=3, sticky=tk.W)

        actions = ttk.LabelFrame(
            root,
            text="Preistabelle & Lauf",
            style="GreenCard.TLabelframe",
            padding=12,
        )
        actions.pack(fill=tk.X, pady=(0, 10))

        ttk.Button(
            actions,
            text="Preiserhöhung / Neuberechnung…",
            command=self.open_recalc,
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(actions, text="Auswahl leeren", command=self.clear_buffer).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        if self.on_open_mail_tab:
            ttk.Button(
                actions,
                text="Zum Preis-Serienbrief",
                command=lambda: self.on_open_mail_tab("price_change"),
            ).pack(side=tk.LEFT)

        status_box = ttk.LabelFrame(
            root,
            text="Versand-Puffer (getrennt vom Standard-Serienbrief)",
            style="GreenCard.TLabelframe",
            padding=12,
        )
        status_box.pack(fill=tk.X)
        self.lbl_status = ttk.Label(
            status_box,
            text="",
            background="#eef8f1",
            foreground="#1f2937",
        )
        self.lbl_status.pack(anchor=tk.W)

    def refresh_buffer_status(self) -> None:
        cnt = len(self.puffer.price_change_customers)
        mode_txt = (
            "Preisänderung (price_change)"
            if self.puffer.mode == "price_change"
            else "Standard (standard)"
        )
        self.lbl_status.configure(
            text=f"Aktiver Modus: {mode_txt} · Vorgemerkte Kunden: {cnt}"
        )

    def clear_buffer(self) -> None:
        self.puffer.clear_price_change()
        self.refresh_buffer_status()

    def open_recalc(self) -> None:
        db_path = self.get_db_path()
        if not db_path or not db_path.exists():
            messagebox.showwarning(
                "Keine Datenbank",
                "Bitte zuerst eine data.db verbinden.",
                parent=self,
            )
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

        def _on_done() -> None:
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
