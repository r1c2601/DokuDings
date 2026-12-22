from __future__ import annotations

import threading
import tkinter as tk
from datetime import date
from decimal import Decimal
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Callable, Optional

from price_calc_engine import (
    CalcPreviewRow,
    QualityTier,
    build_preview_rows,
    execute_four_phase_precalc,
    load_quality_tiers,
    parse_mode_value,
    restore_from_minimal_csv,
    set_customer_quality_tier,
    to_decimal,
    upsert_quality_tier,
    delete_quality_tier,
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
    """Normales Toplevel-Fenster mit Titelleiste und mattem Orange-Warnbanner."""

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
        self.geometry("1040x680")
        self.minsize(860, 540)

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
            text="Standard: Nein · Backup nach %TEMP%\\DokuDings\\precalc_backup\\ · Admin-Guard TTMMJJ",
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
        ttk.Entry(top, textvariable=self.v_year, width=7).pack(side=tk.LEFT, padx=(4, 12))

        ttk.Label(top, text="Tarifvorgabe (%):").pack(side=tk.LEFT)
        self.v_tariff = tk.StringVar(value="6.0")
        ttk.Entry(top, textvariable=self.v_tariff, width=8).pack(side=tk.LEFT, padx=(4, 12))

        ttk.Button(top, text="Vorschau aktualisieren", command=self._recalc_preview).pack(side=tk.LEFT, padx=2)
        ttk.Button(top, text="Richtungstausch (Ja/Nein)", command=self._toggle_all_pass_through).pack(
            side=tk.LEFT, padx=(10, 2)
        )
        ttk.Button(top, text="Qualitäts-Kompass…", command=self._open_compass_editor).pack(side=tk.LEFT, padx=(10, 2))
        ttk.Button(top, text="Minimal-CSV Restore…", command=self._restore_csv).pack(side=tk.LEFT, padx=2)

    def _build_table(self) -> None:
        wrap = ttk.Frame(self, padding=(10, 4, 10, 4))
        wrap.pack(fill=tk.BOTH, expand=True)
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(0, weight=1)

        cols = ("id", "firma", "person", "tier", "rule", "old", "new", "diff", "pass")
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="browse")
        headings = {
            "id": "ID",
            "firma": "Firma",
            "person": "Person",
            "tier": "Qualitätsstufe",
            "rule": "Regel / Quote",
            "old": "Alt (€)",
            "new": "Neu (€)",
            "diff": "Diff (€)",
            "pass": "Weiterreichen",
        }
        widths = {
            "id": 55,
            "firma": 210,
            "person": 150,
            "tier": 140,
            "rule": 190,
            "old": 85,
            "new": 85,
            "diff": 80,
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

        self.v_status = tk.StringVar(value="Bereit – Doppelklick schaltet Weiterreichen (Ja/Nein) oder Stufe.")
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
        previous_decisions = {r.kunde_id: r.pass_through for r in self.preview_rows}
        self.preview_rows = build_preview_rows(self.db_path, tariff, tmap)
        for row in self.preview_rows:
            if row.kunde_id in previous_decisions:
                row.pass_through = previous_decisions[row.kunde_id]
        self._render_table(tariff)

    def _render_table(self, tariff: Decimal) -> None:
        self.tree.delete(*self.tree.get_children())
        tmap = self._tiers_map()
        approved_count = 0
        for row in self.preview_rows:
            if row.pass_through:
                approved_count += 1
            tier = tmap.get(row.tier_code)
            rule_txt = tier.display_rule(tariff) if tier else f"{row.effective_pct} %"
            self.tree.insert(
                "",
                tk.END,
                iid=str(row.kunde_id),
                values=(
                    row.kunde_id,
                    row.firma,
                    row.person,
                    tier.label if tier else row.tier_code,
                    rule_txt,
                    f"{row.old_price:.2f}",
                    f"{row.new_price:.2f}",
                    f"{row.diff_eur:+.2f}",
                    "Ja" if row.pass_through else "Nein",
                ),
            )
        self.v_status.set(
            f"Vorschau: {len(self.preview_rows)} Kunden · Freigegeben (Ja): {approved_count}"
        )

    def _toggle_all_pass_through(self) -> None:
        for row in self.preview_rows:
            row.pass_through = not row.pass_through
        self._render_table(to_decimal(self.v_tariff.get(), "0"))

    def _on_row_double_click(self, event) -> None:
        iid = self.tree.identify_row(event.y)
        if not iid:
            return
        kid = int(iid)
        row = next((r for r in self.preview_rows if r.kunde_id == kid), None)
        if not row:
            return

        col = self.tree.identify_column(event.x)
        if col == "#4":  # Qualitätsstufe direkt am Kunden ändern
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
            ("Wert (% oder 1/3):", v_val),
            ("Deckel % (optional):", v_cap),
        ):
            ttk.Label(side, text=lbl).pack(anchor=tk.W)
            ttk.Entry(side, textvariable=var, width=26).pack(fill=tk.X, pady=(0, 4))

        ttk.Label(side, text="Modus:").pack(anchor=tk.W)
        ttk.Combobox(side, textvariable=v_mode, values=["pct", "ratio"], state="readonly", width=23).pack(
            fill=tk.X, pady=(0, 8)
        )

        def on_sel(_e=None) -> None:
            sel = lb.curselection()
            if not sel:
                return
            t = self.tiers[sel[0]]
            v_code.set(t.code)
            v_label.set(t.label)
            v_mode.set(t.mode)
            v_val.set(f"{t.ratio_num}/{t.ratio_den}" if (t.mode == "ratio" and t.ratio_num and t.ratio_den) else str(t.value_pct))
            v_cap.set("" if t.cap_pct is None else str(t.cap_pct))

        lb.bind("<<ListboxSelect>>", on_sel)

        def add_or_save() -> None:
            code = v_code.get().strip().upper().replace(" ", "_")
            label = v_label.get().strip() or code
            if not code:
                return
            try:
                mode, pct_val, num, den = parse_mode_value(v_mode.get(), v_val.get())
                cap_raw = v_cap.get().strip()
                cap_dec = to_decimal(cap_raw) if cap_raw else None
            except Exception as exc:
                messagebox.showwarning("Eingabe prüfen", str(exc), parent=dlg)
                return
            tier = QualityTier(
                code=code,
                label=label,
                mode=mode,
                value_pct=pct_val,
                ratio_num=num,
                ratio_den=den,
                cap_pct=cap_dec,
            )
            upsert_quality_tier(self.db_path, tier)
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
        messagebox.showinfo("Restore fertig", f"{count} Kundeneinträge wiederhergestellt.", parent=self)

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
