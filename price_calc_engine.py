from __future__ import annotations

import sqlite3
from dataclasses import dataclass, field
from decimal import Decimal, Fraction as _DecimalIgnored, ROUND_HALF_UP
from fractions import Fraction
from pathlib import Path
from typing import Any, Optional

from db_core import connect_sqlite

EUR_QUANT = Decimal("0.01")
PCT_QUANT = Decimal("0.01")
RATE_PCT_QUANT = Decimal("0.0001")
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
        raw = (
            raw.replace(".", "").replace(",", ".")
            if raw.rfind(",") > raw.rfind(".")
            else raw.replace(",", "")
        )
    elif "," in raw:
        raw = raw.replace(",", ".")
    try:
        return Decimal(raw)
    except Exception:
        return Decimal(default)


def parse_mode_value(
    mode: str, raw_value: str
) -> tuple[str, Decimal, Optional[int], Optional[int]]:
    m = (mode or "pct").strip().lower()
    txt = (raw_value or "").strip().replace("%", "").replace(" ", "")
    if m == "ratio":
        if "/" in txt:
            left, right = txt.split("/", 1)
            num, den = int(left.strip()), int(right.strip())
            if den == 0:
                raise ValueError("Nenner darf nicht 0 sein.")
            frac = Fraction(num, den)
            pct = (Decimal(frac.numerator) * Decimal("100")) / Decimal(
                frac.denominator
            )
            return (
                "ratio",
                pct.quantize(RATIO_PCT_QUANT, rounding=ROUND_HALF_UP),
                frac.numerator,
                frac.denominator,
            )
        dec = to_decimal(txt)
        frac = (
            Fraction(dec / Decimal("100")).limit_denominator(1000)
            if dec > Decimal("1")
            else Fraction(dec).limit_denominator(1000)
        )
        pct = (
            dec.quantize(RATIO_PCT_QUANT, rounding=ROUND_HALF_UP)
            if dec > Decimal("1")
            else (dec * Decimal("100")).quantize(
                RATIO_PCT_QUANT, rounding=ROUND_HALF_UP
            )
        )
        return "ratio", pct, frac.numerator, frac.denominator
    return (
        "pct",
        to_decimal(txt).quantize(PCT_QUANT, rounding=ROUND_HALF_UP),
        None,
        None,
    )


@dataclass
class PriceGroup:
    code: str
    name: str
    art: str = "dienstleistung"  # "produkt" | "dienstleistung"
    default_pct: Decimal = Decimal("0.0000")
    aktiv: bool = True
    sort_order: int = 100


@dataclass
class QualityTier:
    code: str
    label: str
    mode: str = "pct"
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
            else:
                pct = (tariff_pct * self.value_pct) / Decimal("100")
        else:
            pct = (
                to_decimal(self.value_raw, str(self.value_pct))
                if self.value_raw.strip()
                else self.value_pct
            )
        if (
            self.cap_pct is not None
            and self.cap_pct > Decimal("0")
            and pct > self.cap_pct
        ):
            pct = self.cap_pct
        return pct


@dataclass
class CustomerPriceItem:
    id: Optional[int]
    kunde_id: int
    position_label: str
    base_price: Decimal
    override_mode: str = "inherit"
    override_raw: str = ""
    sort_order: int = 10
    gruppe_code: Optional[str] = None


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
        CREATE TABLE IF NOT EXISTS preis_gruppen (
            code TEXT PRIMARY KEY,
            name TEXT NOT NULL,
            art TEXT NOT NULL DEFAULT 'dienstleistung',
            default_pct REAL NOT NULL DEFAULT 0,
            aktiv INTEGER NOT NULL DEFAULT 1,
            sort_order INTEGER NOT NULL DEFAULT 100
        )
        """
    )
    conn.execute(
        """
        INSERT OR IGNORE INTO preis_gruppen
            (code, name, art, default_pct, aktiv, sort_order)
        VALUES
            ('PG1', 'Produktgruppe 1', 'produkt', 0.0, 1, 10),
            ('PG2', 'Produktgruppe 2', 'produkt', 0.0, 1, 20),
            ('DG1', 'Dienstleistung 1', 'dienstleistung', 0.0, 1, 30)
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
            gruppe_code TEXT,
            sort_order INTEGER NOT NULL DEFAULT 10,
            FOREIGN KEY(kunde_id) REFERENCES kunden(id) ON DELETE CASCADE
        )
        """
    )
    price_cols = {str(r[1]) for r in conn.execute("PRAGMA table_info(kunden_preise)").fetchall()}
    if "gruppe_code" not in price_cols:
        conn.execute("ALTER TABLE kunden_preise ADD COLUMN gruppe_code TEXT")

    cols = {str(r[1]) for r in conn.execute("PRAGMA table_info(kunden)").fetchall()}
    if "qualitaet_code" not in cols:
        conn.execute("ALTER TABLE kunden ADD COLUMN qualitaet_code TEXT DEFAULT 'PREMIUM'")


def load_price_groups(db_path: Path, only_active: bool = True) -> list[PriceGroup]:
    conn = connect_sqlite(db_path, read_only=False)
    try:
        with conn:
            ensure_price_schema(conn)
        sql = "SELECT code, name, art, default_pct, aktiv, sort_order FROM preis_gruppen"
        if only_active:
            sql += " WHERE aktiv = 1"
        sql += " ORDER BY sort_order, code"
        rows = conn.execute(sql).fetchall()
        return [
            PriceGroup(
                code=str(r["code"]),
                name=str(r["name"] or r["code"]),
                art=str(r["art"] or "dienstleistung"),
                default_pct=to_decimal(r["default_pct"], "0").quantize(
                    RATE_PCT_QUANT, rounding=ROUND_HALF_UP
                ),
                aktiv=bool(r["aktiv"]),
                sort_order=int(r["sort_order"] or 100),
            )
            for r in rows
        ]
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
        result: list[CustomerPriceItem] = []
        for r in rows:
            keys = set(r.keys())
            grp = str(r["gruppe_code"]).strip() if ("gruppe_code" in keys and r["gruppe_code"]) else None
            result.append(
                CustomerPriceItem(
                    id=int(r["id"]),
                    kunde_id=int(r["kunde_id"]),
                    position_label=str(r["position_label"] or "Position"),
                    base_price=to_decimal(r["base_price"]).quantize(
                        EUR_QUANT, rounding=ROUND_HALF_UP
                    ),
                    override_mode=str(r["override_mode"] or "inherit"),
                    override_raw=str(r["override_raw"] or ""),
                    sort_order=int(r["sort_order"] or 10),
                    gruppe_code=grp,
                )
            )
        return result
    finally:
        conn.close()


def compute_item_effective_pct(
    item: CustomerPriceItem,
    tier: QualityTier,
    tariff_pct: Decimal,
    group_rates_pct: Optional[dict[str, Decimal]] = None,
) -> Decimal:
    """Liefert den direkten %-Satz für eine Position.

    Priorität in v2.2:
    1. Explizite Position-Overrides (pct / ratio)
    2. Direkter Gruppen-Prozentsatz aus `group_rates_pct` (z. B. PG1: 1.5663, DG1: 2.4563)
    3. Fallback auf Tier/Tarif-Logik (Abwärtskompatibilität)
    """
    mode = (item.override_mode or "inherit").strip().lower()
    if mode in ("pct", "ratio") and item.override_raw.strip():
        try:
            _, pct_val, num, den = parse_mode_value(mode, item.override_raw)
            if mode == "ratio":
                return (
                    (tariff_pct * Decimal(num)) / Decimal(den)
                    if (num and den)
                    else (tariff_pct * pct_val) / Decimal("100")
                )
            return pct_val
        except Exception:
            pass

    if group_rates_pct and item.gruppe_code:
        code = item.gruppe_code.strip().upper()
        if code in group_rates_pct:
            return group_rates_pct[code]

    return tier.effective_pct(tariff_pct)


def compute_item_new_price_decimal(
    base_price: Decimal,
    effective_pct: Decimal,
) -> Decimal:
    """Rechnet exakt mit Decimal und rundet erst am Ende auf EUR_QUANT."""
    factor = Decimal("1") + (effective_pct / Decimal("100"))
    return (base_price * factor).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
