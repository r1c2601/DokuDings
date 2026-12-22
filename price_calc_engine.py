from __future__ import annotations

import csv
import datetime
import os
import sqlite3
from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from fractions import Fraction
from pathlib import Path
from typing import Any, Callable, Optional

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
    raw = str(value).strip().replace("€", "").replace("%", "").replace(" ", "").replace("\u00a0", "")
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
    Parst Eingaben für eine Qualitätsstufe:
    - mode == 'pct': fester Prozentsatz (z. B. '100', '2,5')
    - mode == 'ratio': Bruch ('1/3', '2/6') oder Dezimalanteil ('0.5') -> Fraction -> Decimal-%
    Liefert (normalized_mode, pct_decimal, ratio_num, ratio_den).
    """
    m = (mode or "pct").strip().lower()
    txt = (raw_value or "").strip().replace("%", "").replace(" ", "")
    if m == "ratio":
        if "/" in txt:
            parts = txt.split("/", 1)
            num = int(parts[0].strip())
            den = int(parts[1].strip())
            if den == 0:
                raise ValueError("Nenner darf nicht 0 sein.")
            frac = Fraction(num, den)
            pct = (Decimal(frac.numerator) * Decimal("100")) / Decimal(frac.denominator)
            return "ratio", pct.quantize(RATIO_PCT_QUANT, rounding=ROUND_HALF_UP), frac.numerator, frac.denominator
        dec = to_decimal(txt)
        if dec > Decimal("1"):
            frac = Fraction(dec / Decimal("100")).limit_denominator(1000)
            pct = dec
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
    mode: str = "pct"  # "pct" | "ratio"
    value_pct: Decimal = Decimal("0.00")
    ratio_num: Optional[int] = None
    ratio_den: Optional[int] = None
    cap_pct: Optional[Decimal] = None
    description: str = ""

    def display_rule(self, tariff_pct: Decimal) -> str:
        if self.mode == "ratio":
            ratio_txt = f"{self.ratio_num}/{self.ratio_den}" if (self.ratio_num and self.ratio_den) else "Anteil"
            eff = self.effective_pct(tariff_pct)
            return f"{ratio_txt} vom Tarif (≈ {eff.quantize(PCT_QUANT, rounding=ROUND_HALF_UP)} %)"
        return f"{self.value_pct.quantize(PCT_QUANT, rounding=ROUND_HALF_UP)} % fest"

    def effective_pct(self, tariff_pct: Decimal) -> Decimal:
        if self.mode == "ratio":
            if self.ratio_num and self.ratio_den:
                pct = (tariff_pct * Decimal(self.ratio_num)) / Decimal(self.ratio_den)
            else:
                pct = (tariff_pct * self.value_pct) / Decimal("100")
        else:
            pct = self.value_pct
        if self.cap_pct is not None and pct > self.cap_pct:
            pct = self.cap_pct
        return pct


@dataclass
class CalcPreviewRow:
    kunde_id: int
    extern_key: str
    firma: str
    person: str
    tier_code: str
    old_price: Decimal
    effective_pct: Decimal
    new_price: Decimal
    diff_eur: Decimal
    pass_through: bool = False  # Standard: Nein (bewusste Freigabe)


def ensure_quality_schema(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS qualitaets_stufen (
            code TEXT PRIMARY KEY,
            label TEXT NOT NULL,
            mode TEXT NOT NULL DEFAULT 'pct',
            value_pct REAL NOT NULL DEFAULT 0,
            ratio_num INTEGER,
            ratio_den INTEGER,
            cap_pct REAL,
            description TEXT DEFAULT '',
            sort_order INTEGER NOT NULL DEFAULT 100
        )
        """
    )
    conn.execute(
        """
        INSERT OR IGNORE INTO qualitaets_stufen
            (code, label, mode, value_pct, ratio_num, ratio_den, cap_pct, description, sort_order)
        VALUES
            ('PREMIUM', 'Premium-Kunde', 'pct', 0.0, NULL, NULL, 0.0, 'Standard-Schutzstufe', 10),
            ('STANDARD', 'Standard', 'ratio', 50.0, 1, 2, NULL, 'Hälftige Tarifweitergabe', 20),
            ('VOLL', '100% Weitergabe', 'pct', 100.0, NULL, NULL, NULL, 'Volle Weitergabe', 30)
        """
    )
    cols = {str(r[1]) for r in conn.execute("PRAGMA table_info(kunden)").fetchall()}
    if "qualitaet_code" not in cols:
        conn.execute("ALTER TABLE kunden ADD COLUMN qualitaet_code TEXT DEFAULT 'PREMIUM'")


def load_quality_tiers(db_path: Path) -> list[QualityTier]:
    conn = sqlite3.connect(str(db_path))
    conn.row_factory = sqlite3.Row
    try:
        with conn:
            ensure_quality_schema(conn)
        rows = conn.execute(
            "SELECT * FROM qualitaets_stufen ORDER BY sort_order, label"
        ).fetchall()
        tiers: list[QualityTier] = []
        for r in rows:
            tiers.append(
                QualityTier(
                    code=str(r["code"]),
                    label=str(r["label"]),
                    mode=str(r["mode"] or "pct"),
                    value_pct=to_decimal(r["value_pct"]),
                    ratio_num=int(r["ratio_num"]) if r["ratio_num"] is not None else None,
                    ratio_den=int(r["ratio_den"]) if r["ratio_den"] is not None else None,
                    cap_pct=to_decimal(r["cap_pct"]) if r["cap_pct"] is not None else None,
                    description=str(r["description"] or ""),
                )
            )
        return tiers
    finally:
        conn.close()


def upsert_quality_tier(db_path: Path, tier: QualityTier, sort_order: int = 100) -> None:
    conn = sqlite3.connect(str(db_path))
    try:
        with conn:
            ensure_quality_schema(conn)
            conn.execute(
                """
                INSERT INTO qualitaets_stufen
                    (code, label, mode, value_pct, ratio_num, ratio_den, cap_pct, description, sort_order)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(code) DO UPDATE SET
                    label=excluded.label,
                    mode=excluded.mode,
                    value_pct=excluded.value_pct,
                    ratio_num=excluded.ratio_num,
                    ratio_den=excluded.ratio_den,
                    cap_pct=excluded.cap_pct,
                    description=excluded.description,
                    sort_order=excluded.sort_order
                """,
                (
                    tier.code,
                    tier.label,
                    tier.mode,
                    float(tier.value_pct),
                    tier.ratio_num,
                    tier.ratio_den,
                    float(tier.cap_pct) if tier.cap_pct is not None else None,
                    tier.description,
                    sort_order,
                ),
            )
    finally:
        conn.close()


def delete_quality_tier(db_path: Path, code: str, fallback_code: str = "PREMIUM") -> tuple[bool, str]:
    if code == "PREMIUM":
        return False, "Die Standardstufe „Premium-Kunde“ kann nicht gelöscht werden."
    conn = sqlite3.connect(str(db_path))
    try:
        with conn:
            ensure_quality_schema(conn)
            used = conn.execute(
                "SELECT COUNT(*) FROM kunden WHERE COALESCE(qualitaet_code, 'PREMIUM') = ?",
                (code,),
            ).fetchone()[0]
            if used > 0:
                return False, f"Stufe „{code}“ wird noch von {used} Kunden genutzt."
            conn.execute("DELETE FROM qualitaets_stufen WHERE code = ?", (code,))
        return True, "Gelöscht."
    finally:
        conn.close()


def set_customer_quality_tier(db_path: Path, kunde_id: int, tier_code: str) -> None:
    conn = sqlite3.connect(str(db_path))
    try:
        with conn:
            ensure_quality_schema(conn)
            conn.execute(
                "UPDATE kunden SET qualitaet_code = ?, aktualisiert_am = datetime('now','localtime') WHERE id = ?",
                (tier_code, kunde_id),
            )
    finally:
        conn.close()


def build_preview_rows(
    db_path: Path,
    tariff_pct: Decimal,
    tiers_by_code: dict[str, QualityTier],
    basis_col: str = "neuer_preis",
) -> list[CalcPreviewRow]:
    conn = sqlite3.connect(str(db_path))
    conn.row_factory = sqlite3.Row
    try:
        with conn:
            ensure_quality_schema(conn)
        rows = conn.execute(
            "SELECT id, extern_key, firma, person, alter_preis, neuer_preis, COALESCE(qualitaet_code, 'PREMIUM') AS qcode "
            "FROM kunden ORDER BY firma COLLATE NOCASE, id"
        ).fetchall()
        out: list[CalcPreviewRow] = []
        for r in rows:
            raw_old = r[basis_col] if r[basis_col] not in (None, 0, 0.0) else r["alter_preis"]
            old_p = to_decimal(raw_old).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
            qcode = str(r["qcode"] or "PREMIUM")
            tier = tiers_by_code.get(qcode) or QualityTier(code=qcode, label=qcode, mode="pct", value_pct=Decimal("0"))
            eff_pct = tier.effective_pct(tariff_pct)
            factor = Decimal("1") + (eff_pct / Decimal("100"))
            new_p = (old_p * factor).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
            diff_p = (new_p - old_p).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
            out.append(
                CalcPreviewRow(
                    kunde_id=int(r["id"]),
                    extern_key=str(r["extern_key"] or ""),
                    firma=str(r["firma"] or ""),
                    person=str(r["person"] or ""),
                    tier_code=qcode,
                    old_price=old_p,
                    effective_pct=eff_pct,
                    new_price=new_p,
                    diff_eur=diff_p,
                    pass_through=False,
                )
            )
        return out
    finally:
        conn.close()


def get_precalc_backup_dir() -> Path:
    base = Path(os.environ.get("TEMP") or os.environ.get("TMP") or Path.home())
    target = base / "DokuDings" / "precalc_backup"
    target.mkdir(parents=True, exist_ok=True)
    return target


def write_minimal_csv_backup(db_path: Path, rows: list[CalcPreviewRow]) -> Path:
    backup_dir = get_precalc_backup_dir()
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_csv = backup_dir / f"precalc_min_{stamp}.csv"

    conn = sqlite3.connect(str(db_path))
    conn.row_factory = sqlite3.Row
    try:
        db_map = {
            int(r["id"]): dict(r)
            for r in conn.execute(
                "SELECT id, extern_key, alter_preis, klasse_code, COALESCE(qualitaet_code, 'PREMIUM') AS qualitaet_code FROM kunden"
            ).fetchall()
        }
    finally:
        conn.close()

    with out_csv.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=["kunde_id", "extern_key", "alter_preis", "klasse_code", "qualitaet_code"],
            delimiter=";",
        )
        writer.writeheader()
        for row in rows:
            src = db_map.get(row.kunde_id, {})
            writer.writerow(
                {
                    "kunde_id": row.kunde_id,
                    "extern_key": src.get("extern_key") or row.extern_key,
                    "alter_preis": src.get("alter_preis") if src.get("alter_preis") is not None else str(row.old_price),
                    "klasse_code": src.get("klasse_code") if src.get("klasse_code") is not None else 1,
                    "qualitaet_code": src.get("qualitaet_code") or row.tier_code,
                }
            )
    return out_csv


def restore_from_minimal_csv(db_path: Path, csv_path: Path) -> int:
    if not csv_path.exists():
        raise FileNotFoundError(f"Backup-CSV nicht gefunden: {csv_path}")
    with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f, delimiter=";")
        records = list(reader)

    conn = sqlite3.connect(str(db_path))
    restored = 0
    try:
        with conn:
            ensure_quality_schema(conn)
            for rec in records:
                ext_key = (rec.get("extern_key") or "").strip()
                kid_raw = (rec.get("kunde_id") or "").strip()
                old_p = float(to_decimal(rec.get("alter_preis")))
                qcode = (rec.get("qualitaet_code") or "PREMIUM").strip() or "PREMIUM"
                if ext_key:
                    cur = conn.execute(
                        "UPDATE kunden SET alter_preis=?, qualitaet_code=?, aktualisiert_am=datetime('now','localtime') "
                        "WHERE extern_key=?",
                        (old_p, qcode, ext_key),
                    )
                    restored += cur.rowcount
                elif kid_raw.isdigit():
                    cur = conn.execute(
                        "UPDATE kunden SET alter_preis=?, qualitaet_code=?, aktualisiert_am=datetime('now','localtime') "
                        "WHERE id=?",
                        (old_p, qcode, int(kid_raw)),
                    )
                    restored += cur.rowcount
    finally:
        conn.close()
    return restored


def execute_four_phase_precalc(
    db_path: Path,
    target_year: int,
    tariff_pct: Decimal,
    preview_rows: list[CalcPreviewRow],
    on_phase: Optional[Callable[[int, str], None]] = None,
) -> tuple[Path, int]:
    """
    4-Phasen-Lauf im Worker-Thread:
    1/4 Backup nach %TEMP%\\DokuDings\\precalc_backup\\
    2/4 Neuberechnung (Decimal)
    3/4 Schreibe Daten (nur freigegebene Kunden)
    4/4 Feeding the toilet (Abschluss & Audit-Log)
    """
    def report(phase: int, text: str) -> None:
        if on_phase:
            on_phase(phase, text)

    report(1, "Phase 1/4: Minimal-CSV-Backup nach %TEMP%\\DokuDings\\precalc_backup\\…")
    backup_csv = write_minimal_csv_backup(db_path, preview_rows)

    report(2, "Phase 2/4: Neuberechnung prüfen…")
    approved = [r for r in preview_rows if r.pass_through]

    report(3, "Phase 3/4: Schreibe Daten in data.db…")
    conn = sqlite3.connect(str(db_path))
    updated = 0
    try:
        with conn:
            ensure_quality_schema(conn)
            for row in approved:
                factor = Decimal("1") + (row.effective_pct / Decimal("100"))
                new_p = (row.old_price * factor).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
                diff_p = (new_p - row.old_price).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
                pct_saved = float(row.effective_pct.quantize(PCT_QUANT, rounding=ROUND_HALF_UP))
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
                        float(row.old_price),
                        float(tariff_pct),
                        pct_saved,
                        float(new_p),
                        float(diff_p),
                        row.tier_code,
                        row.kunde_id,
                    ),
                )
                conn.execute(
                    """
                    INSERT INTO preis_historie(
                        kunde_id, jahr, klasse_code, basis_preis, neuer_preis, prozent_angewendet, quelle
                    )
                    SELECT id, ?, klasse_code, ?, ?, ?, 'precalc_popup'
                    FROM kunden WHERE id = ?
                    """,
                    (target_year, float(row.old_price), float(new_p), pct_saved, row.kunde_id),
                )
                updated += 1
    finally:
        conn.close()

    report(4, "Phase 4/4: Feeding the toilet…")
    return backup_csv, updated
