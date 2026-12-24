from __future__ import annotations

import csv
import datetime
import os
import sqlite3
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from fractions import Fraction
from pathlib import Path
from typing import Any, Callable, Optional

from db_core import connect_sqlite

EUR_QUANT = Decimal("0.01")
PCT_QUANT = Decimal("0.01")
RATIO_PCT_QUANT = Decimal("0.0001")


def to_decimal(value: Any, default: str = "0") -> Decimal:
    if value is None:
        return Decimal(default)
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    raw = (
        str(value)
        .strip()
        .replace("€", "")
        .replace("%", "")
        .replace(" ", "")
        .replace("\u00a0", "")
    )
    if not raw:
        return Decimal(default)
    if "," in raw and "." in raw:
        if raw.rfind(",") > raw.rfind("."):
            raw = raw.replace(".", "").replace(",", ".")
        else:
            raw = raw.replace(",", "")
    elif "," in raw:
        raw = raw.replace(",", ".")
    try:
        return Decimal(raw)
    except Exception:
        return Decimal(default)


def parse_mode_value(mode: str, raw_value: str) -> tuple[str, Decimal, Optional[int], Optional[int]]:
    """
    Parst feste Prozente ('100', '2,5') oder Brüche/Anteile ('2/6', '1/3', '0.5')
    und liefert (mode, pct_decimal, ratio_num, ratio_den).
    """
    m = (mode or "pct").strip().lower()
    txt = (raw_value or "").strip().replace("%", "").replace(" ", "")
    if m == "ratio":
        if "/" in txt:
            left, right = txt.split("/", 1)
            num = int(left.strip())
            den = int(right.strip())
            if den == 0:
                raise ValueError("Nenner darf nicht 0 sein.")
            frac = Fraction(num, den)
            pct = (Decimal(frac.numerator) * Decimal("100")) / Decimal(frac.denominator)
            return "ratio", pct.quantize(RATIO_PCT_QUANT, rounding=ROUND_HALF_UP), frac.numerator, frac.denominator
        dec = to_decimal(txt)
        if dec > Decimal("1"):
            frac = Fraction(dec / Decimal("100")).limit_denominator(1000)
            pct = dec.quantize(RATIO_PCT_QUANT, rounding=ROUND_HALF_UP)
        else:
            frac = Fraction(dec).limit_denominator(1000)
            pct = (dec * Decimal("100")).quantize(RATIO_PCT_QUANT, rounding=ROUND_HALF_UP)
        return "ratio", pct, frac.numerator, frac.denominator

    pct_val = to_decimal(txt)
    return "pct", pct_val.quantize(PCT_QUANT, rounding=ROUND_HALF_UP), None, None


@dataclass
class QualityTier:
    code: str
    label: str
    mode: str = "pct"  # "inherit" | "pct" | "ratio"
    value_raw: str = ""
    value_pct: Decimal = Decimal("0.00")
    ratio_num: Optional[int] = None
    ratio_den: Optional[int] = None
    cap_pct: Optional[Decimal] = None
    description: str = ""
    sort_order: int = 100

    def effective_pct(self, tariff_pct: Decimal) -> Decimal:
        m = (self.mode or "pct").strip().lower()
        if m == "inherit":
            pct = tariff_pct
        elif m == "ratio":
            if self.ratio_num and self.ratio_den:
                pct = (tariff_pct * Decimal(self.ratio_num)) / Decimal(self.ratio_den)
            elif self.value_raw.strip():
                try:
                    _, p_val, num, den = parse_mode_value("ratio", self.value_raw)
                    pct = (tariff_pct * Decimal(num)) / Decimal(den) if (num and den) else (tariff_pct * p_val) / Decimal("100")
                except Exception:
                    pct = (tariff_pct * self.value_pct) / Decimal("100")
            else:
                pct = (tariff_pct * self.value_pct) / Decimal("100")
        else:
            if self.value_raw.strip():
                try:
                    _, p_val, _, _ = parse_mode_value("pct", self.value_raw)
                    pct = p_val
                except Exception:
                    pct = self.value_pct
            else:
                pct = self.value_pct
        if self.cap_pct is not None and self.cap_pct > Decimal("0") and pct > self.cap_pct:
            pct = self.cap_pct
        return pct

    def display_rule(self, tariff_pct: Decimal) -> str:
        m = (self.mode or "pct").strip().lower()
        if m == "inherit":
            return f"Tarif ({tariff_pct.quantize(PCT_QUANT, rounding=ROUND_HALF_UP)} %)"
        if m == "ratio":
            frac_txt = f"{self.ratio_num}/{self.ratio_den}" if (self.ratio_num and self.ratio_den) else (self.value_raw or "Anteil")
            eff = self.effective_pct(tariff_pct).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
            return f"{frac_txt} Tarif (≈ {eff} %)"
        raw_val = self.value_raw.strip() or str(self.value_pct.quantize(PCT_QUANT, rounding=ROUND_HALF_UP))
        return f"{raw_val} % fest"


@dataclass
class CustomerPriceItem:
    id: Optional[int]
    kunde_id: int
    position_label: str
    base_price: Decimal
    override_mode: str = "inherit"  # "inherit" | "pct" | "ratio"
    override_raw: str = ""
    sort_order: int = 10


@dataclass
class CalcPreviewRow:
    kunde_id: int
    extern_key: str
    firma: str
    person: str
    tier_code: str
    items: list[CustomerPriceItem] = field(default_factory=list)
    old_total: Decimal = Decimal("0.00")
    new_total: Decimal = Decimal("0.00")
    diff_eur: Decimal = Decimal("0.00")
    rule_summary: str = ""
    pass_through: bool = False


def ensure_price_schema(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS qualitaets_stufen (
            code TEXT PRIMARY KEY,
            label TEXT NOT NULL,
            description TEXT NOT NULL DEFAULT '',
            mode TEXT NOT NULL DEFAULT 'pct',
            value_raw TEXT NOT NULL DEFAULT '',
            value_pct REAL NOT NULL DEFAULT 0,
            ratio_num INTEGER,
            ratio_den INTEGER,
            cap_pct REAL,
            sort_order INTEGER NOT NULL DEFAULT 100
        )
        """
    )
    tier_cols = {str(r[1]) for r in conn.execute("PRAGMA table_info(qualitaets_stufen)").fetchall()}
    for col, ddl in (
        ("description", "TEXT NOT NULL DEFAULT ''"),
        ("mode", "TEXT NOT NULL DEFAULT 'pct'"),
        ("value_raw", "TEXT NOT NULL DEFAULT ''"),
        ("value_pct", "REAL NOT NULL DEFAULT 0"),
        ("ratio_num", "INTEGER"),
        ("ratio_den", "INTEGER"),
        ("cap_pct", "REAL"),
        ("sort_order", "INTEGER NOT NULL DEFAULT 100"),
    ):
        if col not in tier_cols:
            conn.execute(f"ALTER TABLE qualitaets_stufen ADD COLUMN {col} {ddl}")

    conn.execute(
        """
        INSERT OR IGNORE INTO qualitaets_stufen
            (code, label, description, mode, value_raw, value_pct, ratio_num, ratio_den, cap_pct, sort_order)
        VALUES
            ('PREMIUM', 'Premium-Kunde', 'Standard-Schutzstufe', 'pct', '0', 0.0, NULL, NULL, 0.0, 10),
            ('STANDARD', 'Standard', 'Hälftige Tarifweitergabe', 'ratio', '1/2', 50.0, 1, 2, NULL, 20),
            ('VOLL', '100% Weitergabe', 'Volle Weitergabe', 'pct', '100', 100.0, NULL, NULL, NULL, 30)
        """
    )

    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS kunden_preise (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kunde_id INTEGER NOT NULL,
            position_label TEXT NOT NULL DEFAULT 'Position',
            base_price REAL NOT NULL DEFAULT 0,
            last_base_price REAL,
            override_mode TEXT NOT NULL DEFAULT 'inherit',
            override_raw TEXT NOT NULL DEFAULT '',
            sort_order INTEGER NOT NULL DEFAULT 10,
            FOREIGN KEY(kunde_id) REFERENCES kunden(id) ON DELETE CASCADE
        )
        """
    )
    price_cols = {str(r[1]) for r in conn.execute("PRAGMA table_info(kunden_preise)").fetchall()}
    if "last_base_price" not in price_cols:
        conn.execute("ALTER TABLE kunden_preise ADD COLUMN last_base_price REAL")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_kunden_preise_kunde ON kunden_preise(kunde_id)")

    cols = {str(r[1]) for r in conn.execute("PRAGMA table_info(kunden)").fetchall()}
    if "qualitaet_code" not in cols:
        conn.execute("ALTER TABLE kunden ADD COLUMN qualitaet_code TEXT DEFAULT 'PREMIUM'")

    kunden_rows = conn.execute("SELECT id, alter_preis, neuer_preis FROM kunden").fetchall()
    for kr in kunden_rows:
        kid = int(kr["id"])
        existing_cnt = conn.execute("SELECT COUNT(*) FROM kunden_preise WHERE kunde_id = ?", (kid,)).fetchone()[0]
        if existing_cnt == 0:
            raw_p = kr["alter_preis"] if kr["alter_preis"] not in (None, 0, 0.0) else kr["neuer_preis"]
            price_val = float(to_decimal(raw_p).quantize(EUR_QUANT, rounding=ROUND_HALF_UP))
            conn.execute(
                """
                INSERT INTO kunden_preise(
                    kunde_id, position_label, base_price, last_base_price, override_mode, override_raw, sort_order
                )
                VALUES(?, 'Basispreis', ?, NULL, 'inherit', '', 10)
                """,
                (kid, price_val),
            )


def load_quality_tiers(db_path: Path) -> list[QualityTier]:
    conn = connect_sqlite(db_path, read_only=False)
    try:
        with conn:
            ensure_price_schema(conn)
        rows = conn.execute("SELECT * FROM qualitaets_stufen ORDER BY sort_order, label").fetchall()
        return [
            QualityTier(
                code=str(r["code"]),
                label=str(r["label"]),
                mode=str(r["mode"] or "pct"),
                value_raw=str(r["value_raw"] or ""),
                value_pct=to_decimal(r["value_pct"]),
                ratio_num=int(r["ratio_num"]) if r["ratio_num"] is not None else None,
                ratio_den=int(r["ratio_den"]) if r["ratio_den"] is not None else None,
                cap_pct=to_decimal(r["cap_pct"]) if r["cap_pct"] is not None else None,
                description=str(r["description"] or ""),
                sort_order=int(r["sort_order"] or 100),
            )
            for r in rows
        ]
    finally:
        conn.close()


def upsert_quality_tier(db_path: Path, tier: QualityTier, sort_order: Optional[int] = None) -> None:
    order_val = int(sort_order if sort_order is not None else tier.sort_order)
    conn = connect_sqlite(db_path, read_only=False)
    try:
        with conn:
            ensure_price_schema(conn)
            conn.execute(
                """
                INSERT INTO qualitaets_stufen
                    (code, label, description, mode, value_raw, value_pct, ratio_num, ratio_den, cap_pct, sort_order)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(code) DO UPDATE SET
                    label=excluded.label,
                    description=excluded.description,
                    mode=excluded.mode,
                    value_raw=excluded.value_raw,
                    value_pct=excluded.value_pct,
                    ratio_num=excluded.ratio_num,
                    ratio_den=excluded.ratio_den,
                    cap_pct=excluded.cap_pct,
                    sort_order=excluded.sort_order
                """,
                (
                    tier.code,
                    tier.label,
                    tier.description,
                    tier.mode,
                    tier.value_raw,
                    float(tier.value_pct),
                    tier.ratio_num,
                    tier.ratio_den,
                    float(tier.cap_pct) if tier.cap_pct is not None else None,
                    order_val,
                ),
            )
    finally:
        conn.close()


def load_customer_prices(db_path: Path, kunde_id: int) -> list[CustomerPriceItem]:
    conn = connect_sqlite(db_path, read_only=False)
    try:
        with conn:
            ensure_price_schema(conn)
        rows = conn.execute(
            "SELECT * FROM kunden_preise WHERE kunde_id = ? ORDER BY sort_order, id",
            (kunde_id,),
        ).fetchall()
        return [
            CustomerPriceItem(
                id=int(r["id"]),
                kunde_id=int(r["kunde_id"]),
                position_label=str(r["position_label"] or "Position"),
                base_price=to_decimal(r["base_price"]).quantize(EUR_QUANT, rounding=ROUND_HALF_UP),
                override_mode=str(r["override_mode"] or "inherit"),
                override_raw=str(r["override_raw"] or ""),
                sort_order=int(r["sort_order"] or 10),
            )
            for r in rows
        ]
    finally:
        conn.close()


def save_customer_prices(db_path: Path, kunde_id: int, items: list[CustomerPriceItem]) -> None:
    conn = connect_sqlite(db_path, read_only=False)
    try:
        with conn:
            ensure_price_schema(conn)
            conn.execute("DELETE FROM kunden_preise WHERE kunde_id = ?", (kunde_id,))
            total = Decimal("0.00")
            for idx, it in enumerate(items, start=1):
                price_q = to_decimal(it.base_price).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
                total += price_q
                conn.execute(
                    """
                    INSERT INTO kunden_preise(
                        kunde_id, position_label, base_price, last_base_price, override_mode, override_raw, sort_order
                    )
                    VALUES(?, ?, ?, NULL, ?, ?, ?)
                    """,
                    (
                        kunde_id,
                        (it.position_label or f"Preis {idx}").strip(),
                        float(price_q),
                        (it.override_mode or "inherit").strip(),
                        (it.override_raw or "").strip(),
                        idx * 10,
                    ),
                )
            conn.execute(
                "UPDATE kunden SET alter_preis = ?, aktualisiert_am = datetime('now','localtime') WHERE id = ?",
                (float(total), kunde_id),
            )
    finally:
        conn.close()


def compute_item_effective_pct(
    item: CustomerPriceItem,
    tier: QualityTier,
    tariff_pct: Decimal,
) -> Decimal:
    mode = (item.override_mode or "inherit").strip().lower()
    if mode in ("pct", "ratio") and item.override_raw.strip():
        try:
            _, pct_val, num, den = parse_mode_value(mode, item.override_raw)
            if mode == "ratio":
                if num and den:
                    return (tariff_pct * Decimal(num)) / Decimal(den)
                return (tariff_pct * pct_val) / Decimal("100")
            return pct_val
        except Exception:
            pass
    return tier.effective_pct(tariff_pct)


def get_precalc_backup_dir() -> Path:
    base = Path(os.environ.get("TEMP") or os.environ.get("TMP") or Path.home())
    target = base / "DokuDings" / "precalc_backup"
    target.mkdir(parents=True, exist_ok=True)
    return target


def write_minimal_csv_backup(db_path: Path, rows: list[CalcPreviewRow]) -> Path:
    backup_dir = get_precalc_backup_dir()
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_csv = backup_dir / f"precalc_min_{stamp}.csv"

    conn = connect_sqlite(db_path, read_only=True)
    try:
        db_map = {
            int(r["id"]): dict(r)
            for r in conn.execute(
                "SELECT id, extern_key, klasse_code, COALESCE(qualitaet_code, 'PREMIUM') AS qualitaet_code FROM kunden"
            ).fetchall()
        }
    finally:
        conn.close()

    with out_csv.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "kunde_id",
                "extern_key",
                "klasse_code",
                "qualitaet_code",
                "position_label",
                "base_price",
                "override_mode",
                "override_raw",
            ],
            delimiter=";",
        )
        writer.writeheader()
        for row in rows:
            src = db_map.get(row.kunde_id, {})
            items = row.items or [
                CustomerPriceItem(None, row.kunde_id, "Basispreis", row.old_total, "inherit", "", 10)
            ]
            for it in items:
                writer.writerow(
                    {
                        "kunde_id": row.kunde_id,
                        "extern_key": src.get("extern_key") or row.extern_key,
                        "klasse_code": src.get("klasse_code") if src.get("klasse_code") is not None else 1,
                        "qualitaet_code": src.get("qualitaet_code") or row.tier_code,
                        "position_label": it.position_label,
                        "base_price": str(it.base_price),
                        "override_mode": it.override_mode,
                        "override_raw": it.override_raw,
                    }
                )
    return out_csv


def execute_four_phase_precalc(
    db_path: Path,
    target_year: int,
    tariff_pct: Decimal,
    preview_rows: list[CalcPreviewRow],
    on_phase: Optional[Callable[[int, str], None]] = None,
) -> tuple[Path, int]:
    """
    4-Phasen-Lauf:
    1/4 Backup nach %TEMP%\\DokuDings\\precalc_backup\\
    2/4 Neuberechnung prüfen
    3/4 Schreibe Daten (behält ursprünglichen base_price in last_base_price für Nachvollziehbarkeit)
    4/4 Abschluss
    """

    def report(phase: int, text: str) -> None:
        if on_phase:
            on_phase(phase, text)

    report(1, "Phase 1/4: Minimal-CSV-Backup nach %TEMP%\\DokuDings\\precalc_backup\\…")
    backup_csv = write_minimal_csv_backup(db_path, preview_rows)

    report(2, "Phase 2/4: Neuberechnung prüfen…")
    approved = [r for r in preview_rows if r.pass_through]

    report(3, "Phase 3/4: Schreibe Daten in data.db…")
    conn = connect_sqlite(db_path, read_only=False)
    updated = 0
    try:
        with conn:
            ensure_price_schema(conn)
            tiers_map = {t.code: t for t in load_quality_tiers(db_path)}
            for row in approved:
                tier = tiers_map.get(row.tier_code) or QualityTier(code=row.tier_code, label=row.tier_code)
                items = row.items or load_customer_prices(db_path, row.kunde_id)
                old_total = Decimal("0.00")
                new_total = Decimal("0.00")
                pct_values: list[Decimal] = []

                conn.execute("DELETE FROM kunden_preise WHERE kunde_id = ?", (row.kunde_id,))
                for idx, it in enumerate(items, start=1):
                    eff_pct = compute_item_effective_pct(it, tier, tariff_pct)
                    factor = Decimal("1") + (eff_pct / Decimal("100"))
                    new_p = (it.base_price * factor).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
                    old_total += it.base_price
                    new_total += new_p
                    pct_values.append(eff_pct)
                    conn.execute(
                        """
                        INSERT INTO kunden_preise(
                            kunde_id, position_label, base_price, last_base_price, override_mode, override_raw, sort_order
                        )
                        VALUES(?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            row.kunde_id,
                            it.position_label,
                            float(new_p),
                            float(it.base_price),
                            it.override_mode,
                            it.override_raw,
                            idx * 10,
                        ),
                    )

                diff_total = (new_total - old_total).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
                avg_pct = (
                    (sum(pct_values, Decimal("0")) / Decimal(len(pct_values))).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
                    if pct_values
                    else Decimal("0.00")
                )

                conn.execute(
                    """
                    UPDATE kunden
                    SET alter_preis = ?,
                        kostensteigerung_pct = ?,
                        steigerung_prozent = ?,
                        neuer_preis = ?,
                        differenz = ?,
                        qualitaet_code = ?,
                        aktualisiert_am = datetime('now','localtime')
                    WHERE id = ?
                    """,
                    (
                        float(old_total),
                        float(tariff_pct),
                        float(avg_pct),
                        float(new_total),
                        float(diff_total),
                        row.tier_code,
                        row.kunde_id,
                    ),
                )
                conn.execute(
                    """
                    INSERT INTO preis_historie(
                        kunde_id, jahr, klasse_code, basis_preis, neuer_preis, prozent_angewendet, quelle
                    )
                    SELECT id, ?, klasse_code, ?, ?, ?, 'precalc_popup_multi'
                    FROM kunden WHERE id = ?
                    """,
                    (target_year, float(old_total), float(new_total), float(avg_pct), row.kunde_id),
                )
                updated += 1
    finally:
        conn.close()

    report(4, "Phase 4/4: Fertig.")
    return backup_csv, updated
