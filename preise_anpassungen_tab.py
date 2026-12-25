from __future__ import annotations

import sqlite3
import tkinter as tk
import traceback
from dataclasses import dataclass, field
from pathlib import Path
from tkinter import messagebox, ttk
from typing import Callable, Optional

from brief_engine import write_log
from db_core import connect_sqlite
from price_calc_engine import CustomerPriceItem, ensure_price_schema
from price_recalc_dialog import PriceRecalcDialog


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
        get_db_path: Callable[[], Path],
        get_read_only: Optional[Callable[[], bool]] = None,
        puffer: Optional[VersandPuffer] = None,
        on_after_recalc: Optional[Callable[[], None]] = None,
        on_open_mail_tab: Optional[Callable[[], None]] = None,
    ) -> None:
        super().__init__(parent, padding=8)
        self.get_db_path = get_db_path
        self.get_read_only = get_read_only or (lambda: False)
        self.puffer = puffer if puffer is not None else VersandPuffer()
        self.on_after_recalc = on_after_recalc
        self.on_open_mail_tab = on_open_mail_tab

        self._rows: list[dict[str, object]] = []
        self._write_widgets: list[tk.Widget] = []

        self._build_ui()
        self.reload_data()

    def _connect(self, read_only: bool = False) -> sqlite3.Connection:
        return connect_sqlite(Path(self.get_db_path()), read_only=read_only)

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
        style.configure("Compact.TMenubutton", padding=(6, 2))
        style.configure("Compact.TButton", padding=(6, 2))

        bar = ttk.LabelFrame(self, text="Aktionen", padding=8)
        bar.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        bar.columnconfigure(4, weight=1)

        ttk.Label(bar, text="Zieljahr:").grid(row=0, column=0, sticky="w", padx=(0, 4))
        self.var_jahr = tk.StringVar(value="2027")
        ttk.Entry(bar, textvariable=self.var_jahr, width=7).grid(row=0, column=1, sticky="w", padx=(0, 10))

        ttk.Label(bar, text="Tarif (%):").grid(row=0, column=2, sticky="w", padx=(0, 4))
        self.var_tarif = tk.StringVar(value="5.0")
        ttk.Entry(bar, textvariable=self.var_tarif, width=7).grid(row=0, column=3, sticky="w", padx=(0, 12))

        left_btns = ttk.Frame(bar)
        left_btns.grid(row=0, column=4, sticky="w")

        btn_recalc = ttk.Button(
            left_btns, text="Neuberechnung öffnen…", style="Compact.TButton", command=self._open_recalc
        )
        btn_recalc.pack(side=tk.LEFT, padx=(0, 6))
        self._register_write(btn_recalc)

        actions_btn = ttk.Menubutton(left_btns, text="Aktionen", style="Compact.TMenubutton")
        actions_menu = tk.Menu(actions_btn, tearoff=False)
        actions_menu.add_command(label="Geänderte vormerken", command=self._stage_changed)
        actions_menu.add_command(label="Markierte vormerken", command=self._stage_selected)
        actions_menu.add_command(label="Auswahl leeren", command=self._clear_buffer)
        actions_menu.add_separator()
        actions_menu.add_command(label="Produkt-DB…", command=lambda: self._open_recalc("products"))
        actions_menu.add_command(label="Rabatt- & Skontogruppen…", command=lambda: self._open_recalc("discounts"))
        actions_menu.add_command(label="MwSt.-Sätze verwalten…", command=lambda: self._open_recalc("vat"))
        actions_menu.add_separator()
        actions_menu.add_command(label="Neu laden", command=self.reload_data)
        actions_btn["menu"] = actions_menu
        actions_btn.pack(side=tk.LEFT, padx=(0, 6))
        self._register_write(actions_btn)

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
        ttk.Label(right_box, textvariable=self.mode_var, foreground="#334155").pack(side=tk.LEFT, padx=(0, 10))

        btn_mail = ttk.Button(
            right_box, text="Zum Preis-Serienbrief", style="Compact.TButton", command=self._go_to_mail_tab
        )
        btn_mail.pack(side=tk.LEFT)

        table_frame = ttk.LabelFrame(self, text="Kundenpreis-Übersicht", padding=6)
        table_frame.grid(row=1, column=0, sticky="nsew")
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(1, weight=1)

        filter_row = ttk.Frame(table_frame)
        filter_row.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        ttk.Label(filter_row, text="Suche:").pack(side=tk.LEFT, padx=(0, 4))
        self.var_search = tk.StringVar()
        ent_search = ttk.Entry(filter_row, textvariable=self.var_search, width=28)
        ent_search.pack(side=tk.LEFT, padx=(0, 10))
        ent_search.bind("<KeyRelease>", lambda _e: self._render_tree())

        self.var_only_changed = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            filter_row,
            text="Nur geänderte Kunden (Differenz ≠ 0)",
            variable=self.var_only_changed,
            command=self._render_tree,
        ).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Button(filter_row, text="Filter zurücksetzen", command=self._reset_filters).pack(side=tk.LEFT)

        self.tree = ttk.Treeview(
            table_frame,
            columns=self.COLUMNS,
            show="headings",
            selectmode="extended",
        )
        widths = {
            "id": 65,
            "firma": 280,
            "klasse": 70,
            "alt": 100,
            "steigerung": 105,
            "neu": 100,
            "diff": 100,
            "vorgemerkt": 95,
        }
        for col in self.COLUMNS:
            anchor = tk.W if col in ("firma",) else tk.E if col in ("alt", "steigerung", "neu", "diff") else tk.CENTER
            self.tree.heading(col, text=self.HEADERS[col])
            self.tree.column(col, width=widths[col], anchor=anchor, stretch=(col == "firma"))

        self.tree.tag_configure("changed", background="#ecfdf5")
        self.tree.tag_configure("staged", background="#fef9c3")

        self.tree.grid(row=1, column=0, sticky="nsew")
        ysb = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        xsb = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=1, column=1, sticky="ns")
        xsb.grid(row=2, column=0, sticky="ew")

        self.refresh_buffer_status()

    def refresh_buffer_status(self) -> None:
        cnt = len(self.puffer.price_change_customers)
        suffix = " (Preisänderung)" if self.puffer.mode == "price_change" and cnt > 0 else ""
        self.mode_var.set(f"Vorgemerkt: {cnt}{suffix}")
        self._render_tree()

    def _reset_filters(self) -> None:
        self.var_search.set("")
        self.var_only_changed.set(False)
        self._render_tree()

    def reload_data(self) -> None:
        db_path = Path(self.get_db_path())
        if not db_path.exists():
            self._rows = []
            self._render_tree()
            return

        conn = self._connect(read_only=False)
        try:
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

        self.tree.delete(*self.tree.get_children())
        for r in self._rows:
            kid = int(r["id"])
            diff = float(r["diff"])
            is_changed = abs(diff) > 1e-6
            is_staged = kid in staged_ids

            if only_changed and not is_changed:
                continue
            if needle and needle not in str(r["firma"]).lower() and needle not in str(kid):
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
                    r["firma"],
                    r["klasse"],
                    f"{float(r['alt']):.2f}",
                    f"{float(r['steigerung']):.2f}",
                    f"{float(r['neu']):.2f}",
                    f"{diff:+.2f}",
                    "Ja" if is_staged else "Nein",
                ),
                tags=tags,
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
        try:
            tarif = float((self.var_tarif.get() or "0").replace(",", "."))
        except ValueError:
            tarif = 0.0

        try:
            db_path = Path(self.get_db_path())
            target_year = self.var_jahr.get().strip()
            write_log(
                "INFO",
                f"Öffne PriceRecalcDialog | db={db_path} | jahr={target_year} | tarif={tarif}",
            )
            dlg = PriceRecalcDialog(
                parent=self.winfo_toplevel(),
                db_path=db_path,
                default_tarif_pct=tarif,
                target_year=target_year,
                on_completed=self._after_recalc,
                on_positions_for_doc=self._stage_positions_from_dialog,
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
            self.on_open_mail_tab()
