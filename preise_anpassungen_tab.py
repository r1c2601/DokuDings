from __future__ import annotations

import tkinter as tk
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from tkinter import ttk
from typing import Callable, Optional

from price_calc_engine import CustomerPriceItem


@dataclass
class VersandPuffer:
    mode: str = "standard"
    price_change_customers: dict[int, list[CustomerPriceItem]] = field(default_factory=dict)

    def set_price_change_batch(self, batch: dict[int, list[CustomerPriceItem]]) -> None:
        self.price_change_customers = {int(k): list(v) for k, v in batch.items()}
        self.mode = "price_change"

    def clear_price_change(self) -> None:
        self.price_change_customers.clear()
        if self.mode == "price_change":
            self.mode = "standard"


class PreiseAnpassungenTab(ttk.Frame):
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
        root = ttk.Frame(self, padding=14)
        root.pack(fill=tk.BOTH, expand=True)
        ttk.Label(root, text="Preise & Anpassungen", font=("Segoe UI", 13, "bold")).pack(anchor=tk.W, pady=(0, 10))
        cfg = ttk.LabelFrame(root, text="Globale Einstellungen", padding=12)
        cfg.pack(fill=tk.X, pady=(0, 10))
        self.v_jahr = tk.StringVar(value=str(datetime.now().year + 1))
        self.v_tarif = tk.StringVar(value="5.0")
        ttk.Label(cfg, text="Zieljahr:").grid(row=0, column=0, sticky=tk.W, padx=(0, 6))
        ttk.Entry(cfg, textvariable=self.v_jahr, width=10).grid(row=0, column=1, sticky=tk.W, padx=(0, 18))
        ttk.Label(cfg, text="Tarif (%):").grid(row=0, column=2, sticky=tk.W, padx=(0, 6))
        ttk.Entry(cfg, textvariable=self.v_tarif, width=10).grid(row=0, column=3, sticky=tk.W)
        self.lbl_status = ttk.Label(root, text="")
        self.lbl_status.pack(anchor=tk.W)

    def refresh_buffer_status(self) -> None:
        cnt = len(self.puffer.price_change_customers)
        mode_txt = "Preisänderung (price_change)" if self.puffer.mode == "price_change" else "Standard (standard)"
        self.lbl_status.configure(text=f"Modus: {mode_txt} · Vorgemerkt: {cnt}")
