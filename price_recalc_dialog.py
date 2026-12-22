from __future__ import annotations

import os
import threading
import tkinter as tk
from datetime import date
from decimal import Decimal
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Callable, Optional

from price_calc_engine import (
    CalcPreviewRow,
    CustomerPriceItem,
    QualityTier,
    apply_global_price_override,
    build_preview_rows,
    compute_item_effective_pct,
    delete_quality_tier,
    execute_four_phase_precalc,
    load_customer_prices,
    load_quality_tiers,
    parse_mode_value,
    restore_from_minimal_csv,
    save_customer_prices,
    set_customer_quality_tier,
    to_decimal,
    upsert_quality_tier,
)

BANNER_BG = "#d97706"      # deutlich mattes Orange
BANNER_BORDER = "#b45309"
BANNER_FG = "#ffffff"      # glanzweißer Warn-Schriftzug


def confirm_admin_date_guard(parent: tk.Misc, action_label: str) -> bool:
    expected = date.today().strftime("%d%m%y")
    entered = simpledialog.askstring(
        "Admin-Freigabe (TTMMJJ)",
        f"Aktion: {action_label}\n\n"
        f"Zur bewussten Freigabe bitte das heutige Datum im Format TTMMJJ eingeben (z. B. {expected}):",
        parent=parent,
    )
    if entered is None:
        return False
    if entered.strip() != expected:
        messagebox.showwarning(
            "Freigabe verweigert",
            "Die Eingabe stimmt nicht mit dem heutigen Datum (TTMMJJ) überein.",
            parent=parent,
        )
        return False
    return True


class PriceRecalcDialog(tk.Toplevel):
    """Normales Toplevel mit Titelleiste, mattem Orange-Banner, Multi-Preis-Editor & 4-Phasen-Lauf."""

    def __init__(
        self,
        parent: tk.Misc,
        db_path: Path,
        on_completed: Optional[Callable[[], None]] = None,
    ) -> None:
        super().__init__(parent)
        self.db_path = db_path
        self.on_completed = on_completed

        self.title("Neuberechnung Preise !!!Achtung!!!")
        self.transient(parent)
        self.grab_set()
        self.geometry("1120x700")
        self.minsize(900, 560)

        self.tiers: list[QualityTier] = load_quality_tiers(self.db_path)
        self.preview_rows: list[CalcPreviewRow] = []
        self._running = False

        self._build_banner()
        self._build_controls()
        self._build_table()
        self._build_footer()
        self._recalc_preview()

    def _build_banner(self) -> None:
        frame = tk.Frame(
            self,
            bg=BANNER_BG,
            highlightbackground=BANNER_BORDER,
            highlightthickness=2,
            padx=14,
            pady=8,
        )
        frame.pack(fill=tk.X)
        tk.Label(
            frame,
            text="Neuberechnung Preise !!!Achtung!!!",
            bg=BANNER_BG,
            fg=BANNER_FG,
            font=("Segoe UI", 13, "bold"),
            anchor="w",
        ).pack(side=tk.LEFT)
        tk.Label(
            frame,
            text="Standard: Nein · Multi-Preis (1–40+ Pos.) · Backup %TEMP%\\DokuDings\\precalc_backup\\ · TTMMJJ",
            bg=BANNER_BG,
            fg="#fff7ed",
            font=("Segoe UI", 9),
            anchor="e",
        ).pack(side=tk.RIGHT)

    def _build_controls(self) -> None:
        top = ttk.Frame(self, padding=(10, 8, 10, 4))
        top.pack(fill=tk.X)

        ttk.Label(top, text="Zieljahr:").pack(side=tk.LEFT)
        self.v_year = tk.StringVar(value=str(date.today().year + 1))
        ttk.Entry(top, textvariable=self.v_year, width=7).pack(side=tk.LEFT, padx=(4, 10))

        ttk.Label(top, text="Tarif (%):").pack(side=tk.LEFT)
        self.v_tariff = tk.StringVar(value="6.0")
        ttk.Entry(top, textvariable=self.v_tariff, width=7).pack(side=tk.LEFT, padx=(4, 10))

        ttk.Button(top, text="Vorschau", command=self._recalc_preview).pack(side=tk.LEFT, padx=2)
        ttk.Button(top, text="Richtungstausch", command=self._toggle_all_pass_through).pack(side=tk.LEFT, padx=2)
        ttk.Button(top, text="Preise / % Kunde…", command=self._open_customer_prices_dialog).pack(
            side=tk.LEFT, padx=(8, 2)
        )
        ttk.Button(top, text="Alle Preise %…", command=self._open_global_override_dialog).pack(side=tk.LEFT, padx=2)
        ttk.Button(top, text="Kompass…", command=self._open_compass_editor).pack(side=tk.LEFT, padx=(8, 2))
        ttk.Button(top, text="CSV Restore…", command=self._restore_csv).pack(side=tk.LEFT, padx=2)

    def _build_table(self) -> None:
        wrap = ttk.Frame(self, padding=(10, 4, 10, 4))
        wrap.pack(fill=tk.BOTH, expand=True)
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(0, weight=1)

        cols = ("id", "firma", "person", "tier", "rules", "old", "new", "diff", "pass")
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="browse")
        headings = {
            "id": "ID",
            "firma": "Firma",
            "person": "Person",
            "tier": "Stufe",
            "rules": "Positionen & % / Quote",
            "old": "Summe Alt (€)",
            "new": "Summe Neu (€)",
            "diff": "Diff (€)",
            "pass": "Weiterreichen",
        }
        widths = {
            "id": 55,
            "firma": 200,
            "person": 140,
            "tier": 135,
            "rules": 255,
            "old": 95,
            "new": 95,
            "diff": 85,
            "pass": 100,
        }
        for c in cols:
            self.tree.heading(c, text=headings[c])
            anchor = tk.E if c in ("old", "new", "diff") else tk.W
            self.tree.column(c, width=widths[c], anchor=anchor, stretch=False)

        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<Double-1>", self._on_row_double_click)

        ysb = ttk.Scrollbar(wrap, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=ysb.set)
        ysb.grid(row=0, column=1, sticky="ns")

    def _build_footer(self) -> None:
        foot = ttk.Frame(self, padding=(10, 4, 10, 10))
        foot.pack(fill=tk.X)

        self.v_status = tk.StringVar(
            value="Doppelklick: Ja/Nein · Spalte Stufe: Stufe wechseln · „Preise / % Kunde…“: 1–40+ Preise pflegen."
        )
        ttk.Label(foot, textvariable=self.v_status, foreground="#334155").pack(anchor=tk.W)

        self.progress = ttk.Progressbar(foot, maximum=4, value=0)
        self.progress.pack(fill=tk.X, pady=(4, 8))

        btns = ttk.Frame(foot)
        btns.pack(fill=tk.X)
        ttk.Button(btns, text="Schließen", command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        self.btn_exec = ttk.Button(btns, text="4-Phasen-Lauf starten", command=self._start_four_phase_run)
        self.btn_exec.pack(side=tk.RIGHT)

    def _tiers_map(self) -> dict[str, QualityTier]:
        return {t.code: t for t in self.tiers}

    def _recalc_preview(self) -> None:
        tariff = to_decimal(self.v_tariff.get(), "0")
        tmap = self._tiers_map()
        prev_pass = {r.kunde_id: r.pass_through for r in self.preview_rows}
        self.preview_rows = build_preview_rows(self.db_path, tariff, tmap)
        for r in self.preview_rows:
            if r.kunde_id in prev_pass:
                r.pass_through = prev_pass[r.kunde_id]
        self._render_table(tariff)

    def _render_table(self, tariff: Decimal) -> None:
        self.tree.delete(*self.tree.get_children())
        tmap = self._tiers_map()
        approved = 0
        for row in self.preview_rows:
            if row.pass_through:
                approved += 1
            tier = tmap.get(row.tier_code)
            self.tree.insert(
                "",
                tk.END,
                iid=str(row.kunde_id),
                values=(
                    row.kunde_id,
                    row.firma,
                    row.person,
                    tier.label if tier else row.tier_code,
                    row.rule_summary,
                    f"{row.old_total:.2f}",
                    f"{row.new_total:.2f}",
                    f"{row.diff_eur:+.2f}",
                    "Ja" if row.pass_through else "Nein",
                ),
            )
        self.v_status.set(f"Vorschau: {len(self.preview_rows)} Kunden · Freigegeben (Ja): {approved}")

    def _toggle_all_pass_through(self) -> None:
        for r in self.preview_rows:
            r.pass_through = not r.pass_through
        self._render_table(to_decimal(self.v_tariff.get(), "0"))

    def _selected_row(self) -> Optional[CalcPreviewRow]:
        sel = self.tree.selection()
        if not sel:
            return None
        kid = int(sel[0])
        return next((r for r in self.preview_rows if r.kunde_id == kid), None)

    def _on_row_double_click(self, event) -> None:
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        kid = int(iid)
        row = next((r for r in self.preview_rows if r.kunde_id == kid), None)
        if not row:
            return

        col = self.tree.identify_column(event.x)
        if col == "#4":
            popup = tk.Toplevel(self)
            popup.title(f"Stufe für {row.firma or row.extern_key}")
            popup.transient(self)
            popup.grab_set()
            frm = ttk.Frame(popup, padding=12)
            frm.pack(fill=tk.BOTH, expand=True)
            labels = [f"{t.code} – {t.label}" for t in self.tiers]
            cur_idx = next((i for i, t in enumerate(self.tiers) if t.code == row.tier_code), 0)
            cmb = ttk.Combobox(frm, values=labels, state="readonly", width=34)
            cmb.current(cur_idx)
            cmb.pack(pady=(0, 10))

            def apply_tier() -> None:
                chosen = self.tiers[cmb.current()]
                set_customer_quality_tier(self.db_path, row.kunde_id, chosen.code)
                popup.destroy()
                self._recalc_preview()

            ttk.Button(frm, text="Übernehmen", command=apply_tier).pack(side=tk.RIGHT)
            return

        row.pass_through = not row.pass_through
        self._render_table(to_decimal(self.v_tariff.get(), "0"))

    def _open_customer_prices_dialog(self) -> None:
        row = self._selected_row()
        if not row:
            messagebox.showinfo("Hinweis", "Bitte zuerst einen Kunden in der Tabelle auswählen.", parent=self)
            return

        tariff = to_decimal(self.v_tariff.get(), "0")
        tier = self._tiers_map().get(row.tier_code) or QualityTier(code=row.tier_code, label=row.tier_code)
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
        dlg.grab_set()
        dlg.geometry("820x460")

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(0, weight=1)
        frm.rowconfigure(1, weight=1)

        top = ttk.Frame(frm)
        top.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        ttk.Label(top, text="Bezeichnung:").pack(side=tk.LEFT)
        v_lbl = tk.StringVar(value="Position")
        ttk.Entry(top, textvariable=v_lbl, width=18).pack(side=tk.LEFT, padx=(4, 8))

        ttk.Label(top, text="Preis (€):").pack(side=tk.LEFT)
        v_price = tk.StringVar(value="0.00")
        ttk.Entry(top, textvariable=v_price, width=10).pack(side=tk.LEFT, padx=(4, 8))

        ttk.Label(top, text="Modus:").pack(side=tk.LEFT)
        v_mode = tk.StringVar(value="inherit")
        ttk.Combobox(top, textvariable=v_mode, values=["inherit", "pct", "ratio"], state="readonly", width=9).pack(
            side=tk.LEFT, padx=(4, 8)
        )

        ttk.Label(top, text="% / Bruch:").pack(side=tk.LEFT)
        v_raw = tk.StringVar(value="")
        ttk.Entry(top, textvariable=v_raw, width=10).pack(side=tk.LEFT, padx=(4, 8))

        cols = ("idx", "label", "base", "mode", "raw", "eff", "new")
        tree = ttk.Treeview(frm, columns=cols, show="headings", height=12)
        for c, h, w in (
            ("idx", "#", 45),
            ("label", "Bezeichnung", 190),
            ("base", "Basis (€)", 95),
            ("mode", "Modus", 90),
            ("raw", "% / Bruch", 95),
            ("eff", "Eff. %", 90),
            ("new", "Neu (€)", 95),
        ):
            tree.heading(c, text=h)
            tree.column(c, width=w, anchor=tk.E if c in ("base", "eff", "new") else tk.W)
        tree.grid(row=1, column=0, sticky="nsew")

        def refresh_tree() -> None:
            tree.delete(*tree.get_children())
            for i, it in enumerate(items, start=1):
                eff = compute_item_effective_pct(it, tier, tariff)
                neu = (it.base_price * (Decimal("1") + eff / Decimal("100"))).quantize(
                    Decimal("0.01"), rounding=ROUND_HALF_UP
                )
                tree.insert(
                    "",
                    tk.END,
                    iid=str(i - 1),
                    values=(i, it.position_label, f"{it.base_price:.2f}", it.override_mode, it.override_raw, f"{eff:.2f}%", f"{neu:.2f}"),
                )

        refresh_tree()

        def add_pos() -> None:
            items.append(
                CustomerPriceItem(
                    id=None,
                    kunde_id=row.kunde_id,
                    position_label=v_lbl.get().strip() or f"Position {len(items) + 1}",
                    base_price=to_decimal(v_price.get()).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
                    override_mode=v_mode.get(),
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
            it.override_mode = v_mode.get()
            it.override_raw = v_raw.get().strip()
            refresh_tree()

        def del_pos() -> None:
            sel = tree.selection()
            if not sel:
                return
            items.pop(int(sel[0]))
            refresh_tree()

        def save_all() -> None:
            save_customer_prices(self.db_path, row.kunde_id, items)
            dlg.destroy()
            self._recalc_preview()
            if self.on_completed:
                self.on_completed()

        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        ttk.Button(btns, text="+ Hinzufügen", command=add_pos).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(btns, text="Aktualisieren", command=update_pos).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(btns, text="- Entfernen", command=del_pos).pack(side=tk.LEFT)
        ttk.Button(btns, text="Abbrechen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="Speichern", command=save_all).pack(side=tk.RIGHT)

    def _open_global_override_dialog(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Alle Kundenpreise – % / Quote setzen")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("420x190")

        frm = ttk.Frame(dlg, padding=12)
        frm.pack(fill=tk.BOTH, expand=True)
        frm.columnconfigure(1, weight=1)

        v_mode = tk.StringVar(value="ratio")
        v_raw = tk.StringVar(value="2/6")

        ttk.Label(frm, text="Modus:").grid(row=0, column=0, sticky=tk.W, pady=6)
        ttk.Combobox(
            frm,
            textvariable=v_mode,
            values=["inherit", "pct", "ratio"],
            state="readonly",
        ).grid(row=0, column=1, sticky=tk.EW, pady=6)

        ttk.Label(frm, text="Wert (% oder z. B. 2/6):").grid(row=1, column=0, sticky=tk.W, pady=6)
        ttk.Entry(frm, textvariable=v_raw).grid(row=1, column=1, sticky=tk.EW, pady=6)

        def apply_global() -> None:
            try:
                cnt = apply_global_price_override(self.db_path, v_mode.get(), v_raw.get())
            except Exception as exc:
                messagebox.showwarning("Ungültiger Wert", str(exc), parent=dlg)
                return
            dlg.destroy()
            self._recalc_preview()
            messagebox.showinfo("Übernommen", f"{cnt} Preispositionen aktualisiert.", parent=self)

        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(btns, text="Abbrechen", command=dlg.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="Anwenden", command=apply_global).pack(side=tk.RIGHT)

    def _open_compass_editor(self) -> None:
        dlg = tk.Toplevel(self)
        dlg.title("Kundenqualitäts-Kompass (+ / - & Modus)")
        dlg.transient(self)
        dlg.grab_set()
        dlg.geometry("760x360")

        frm = ttk.Frame(dlg, padding=10)
        frm.pack(fill=tk.BOTH, expand=True)

        lb = tk.Listbox(frm, height=10)
        lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 8))

        def refresh_lb() -> None:
            lb.delete(0, tk.END)
            for t in self.tiers:
                lb.insert(tk.END, f"{t.code} | {t.label} | {t.mode} | {t.value_pct}%")

        refresh_lb()

        side = ttk.Frame(frm)
        side.pack(side=tk.RIGHT, fill=tk.Y)

        v_code = tk.StringVar()
        v_label = tk.StringVar()
        v_mode = tk.StringVar(value="pct")
        v_val = tk.StringVar(value="0")
        v_cap = tk.StringVar(value="")

        for lbl, var in (
            ("Code:", v_code),
            ("Bezeichnung:", v_label),
            ("Wert (% oder 2/6):", v_val),
            ("Deckel % (optional):", v_cap),
        ):
            ttk.Label(side, text=lbl).pack(anchor=tk.W)
            ttk.Entry(side, textvariable=var, width=26).pack(fill=tk.X, pady=(0, 4))

        ttk.Label(side, text="Modus:").pack(anchor=tk.W)
        ttk.Combobox(side, textvariable=v_mode, values=["pct", "ratio"], state="readonly", width=23).pack(
            fill=tk.X, pady=(0, 8)
        )

        def add_or_save() -> None:
            code = v_code.get().strip().upper().replace(" ", "_")
            label = v_label.get().strip() or code
            if not code:
                return
            try:
                mode, pct_val, num, den = parse_mode_value(v_mode.get(), v_val.get())
                cap_dec = to_decimal(v_cap.get().strip()) if v_cap.get().strip() else None
            except Exception as exc:
                messagebox.showwarning("Eingabe prüfen", str(exc), parent=dlg)
                return
            upsert_quality_tier(
                self.db_path,
                QualityTier(code=code, label=label, mode=mode, value_pct=pct_val, ratio_num=num, ratio_den=den, cap_pct=cap_dec),
            )
            self.tiers = load_quality_tiers(self.db_path)
            refresh_lb()
            self._recalc_preview()

        def remove_selected() -> None:
            sel = lb.curselection()
            if not sel:
                return
            t = self.tiers[sel[0]]
            ok, msg = delete_quality_tier(self.db_path, t.code)
            if not ok:
                messagebox.showwarning("Löschen nicht möglich", msg, parent=dlg)
                return
            self.tiers = load_quality_tiers(self.db_path)
            refresh_lb()
            self._recalc_preview()

        btn_row = ttk.Frame(side)
        btn_row.pack(fill=tk.X)
        ttk.Button(btn_row, text="+ Speichern", command=add_or_save).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(btn_row, text="- Löschen", command=remove_selected).pack(side=tk.LEFT)

    def _restore_csv(self) -> None:
        if not confirm_admin_date_guard(self, "Minimal-CSV Restore auf data.db"):
            return
        backup_dir = Path(os.environ.get("TEMP") or Path.home()) / "DokuDings" / "precalc_backup"
        p = filedialog.askopenfilename(
            parent=self,
            title="Minimal-CSV-Backup wählen",
            initialdir=str(backup_dir if backup_dir.exists() else self.db_path.parent),
            filetypes=[("CSV-Backup", "*.csv"), ("Alle Dateien", "*.*")],
        )
        if not p:
            return
        count = restore_from_minimal_csv(self.db_path, Path(p))
        self._recalc_preview()
        if self.on_completed:
            self.on_completed()
        messagebox.showinfo("Restore fertig", f"{count} Kunden wiederhergestellt.", parent=self)

    def _start_four_phase_run(self) -> None:
        if self._running:
            return
        approved = [r for r in self.preview_rows if r.pass_through]
        if not approved:
            messagebox.showwarning("Keine Freigabe", "Kein Kunde auf „Ja“ gestellt.", parent=self)
            return
        if not messagebox.askyesno(
            "Warnung vor Neuberechnung",
            f"Wirklich {len(approved)} freigegebene Kunden neu berechnen und buchen?\n"
            "Vorher wird ein Minimal-CSV-Backup angelegt.",
            parent=self,
        ):
            return
        if not confirm_admin_date_guard(self, f"4-Phasen-Neuberechnung ({len(approved)} Kunden)"):
            return

        try:
            target_year = int(self.v_year.get().strip())
        except ValueError:
            messagebox.showwarning("Zieljahr prüfen", "Bitte ein gültiges Jahr eingeben.", parent=self)
            return
        tariff = to_decimal(self.v_tariff.get(), "0")
        rows_snapshot = list(self.preview_rows)

        self._running = True
        self.btn_exec.configure(state=tk.DISABLED)
        self.progress.configure(value=0)

        def worker() -> None:
            try:
                def on_phase(phase: int, txt: str) -> None:
                    self.after(0, lambda p=phase, t=txt: (self.progress.configure(value=p), self.v_status.set(t)))

                backup_csv, updated = execute_four_phase_precalc(
                    self.db_path, target_year, tariff, rows_snapshot, on_phase=on_phase
                )

                def finish() -> None:
                    self._running = False
                    self.btn_exec.configure(state=tk.NORMAL)
                    self._recalc_preview()
                    if self.on_completed:
                        self.on_completed()
                    messagebox.showinfo(
                        "DONE",
                        f"4/4 abgeschlossen: {updated} Kunden aktualisiert.\nBackup: {backup_csv}",
                        parent=self,
                    )

                self.after(0, finish)
            except Exception as exc:
                def fail(err: str = str(exc)) -> None:
                    self._running = False
                    self.btn_exec.configure(state=tk.NORMAL)
                    messagebox.showerror("Fehler im 4-Phasen-Lauf", err, parent=self)
                self.after(0, fail)

        threading.Thread(target=worker, daemon=True).start()
