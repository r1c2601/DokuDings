from __future__ import annotations

import sqlite3
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from fractions import Fraction
from pathlib import Path
from typing import Any, Optional

from db_core import connect_sqlite

EUR_QUANT = Decimal("0.01")
CALC_EUR_QUANT = Decimal("0.0001")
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
class DiscountGroup:
    id: Optional[int]
    name: str
    typ: str = "RABATT"  # "RABATT" | "SKONTO"
    prozent: Decimal = Decimal("0.00")
    reihenfolge: int = 100
    aktiv: bool = True
    beschreibung: str = ""


@dataclass
class VatRate:
    code: str
    label: str
    rate_pct: Decimal = Decimal("0.00")
    land: str = ""
    aktiv: bool = True
    sort_order: int = 100


@dataclass
class CatalogItem:
    id: Optional[int]
    code: str
    bezeichnung: str
    art: str = "produkt"  # "produkt" | "dienstleistung"
    gruppe_code: Optional[str] = None
    basis_preis: Decimal = Decimal("0.0000")
    mwst_pct: Decimal = Decimal("19.00")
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
    katalog_id: Optional[int] = None
    katalog_preis_snapshot: Optional[Decimal] = None
    kunden_delta_pct: Decimal = Decimal("0.0000")
    sonder_delta_prozent: Decimal = Decimal("0.0000")
    mwst_pct: Decimal = Decimal("0.00")
    brutto_aktiv: Optional[bool] = None  # None = Kunden-Standard erben


@dataclass
class PositionPricingResult:
    group_pct: Decimal
    after_group_net_4: Decimal
    kunden_delta_pct: Decimal
    sonder_delta_prozent: Decimal
    after_customer_net_4: Decimal
    discount_pct_effective: Decimal
    after_discount_net_4: Decimal
    skonto_pct: Decimal
    skonto_amount_4: Decimal
    after_skonto_net_4: Decimal
    vat_applied: bool
    vat_pct: Decimal
    vat_amount_4: Decimal
    final_4: Decimal
    net_display: Decimal
    gross_display: Decimal
    output_display: Decimal
    after_skonto_display: Decimal
    applied_discounts: list[str] = field(default_factory=list)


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


def _ensure_column(
    conn: sqlite3.Connection, table: str, column: str, definition: str
) -> None:
    cols = {str(r[1]) for r in conn.execute(f"PRAGMA table_info({table})").fetchall()}
    if column not in cols:
        conn.execute(f"ALTER TABLE {table} ADD COLUMN {column} {definition}")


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
        CREATE TABLE IF NOT EXISTS mwst_saetze (
            code TEXT PRIMARY KEY,
            label TEXT NOT NULL,
            rate_pct REAL NOT NULL DEFAULT 0,
            land TEXT NOT NULL DEFAULT '',
            aktiv INTEGER NOT NULL DEFAULT 1,
            sort_order INTEGER NOT NULL DEFAULT 100
        )
        """
    )
    conn.execute(
        """
        INSERT OR IGNORE INTO mwst_saetze
            (code, label, rate_pct, land, aktiv, sort_order)
        VALUES
            ('DE19', 'Regelsatz 19 %', 19.0, 'DE', 1, 10),
            ('DE7', 'Ermäßigt 7 %', 7.0, 'DE', 1, 20),
            ('ZERO0', 'Steuerfrei / 0 %', 0.0, '', 1, 30)
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS katalog (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code TEXT NOT NULL UNIQUE,
            bezeichnung TEXT NOT NULL,
            art TEXT NOT NULL DEFAULT 'produkt',
            gruppe_code TEXT,
            basis_preis REAL NOT NULL DEFAULT 0,
            mwst_pct REAL NOT NULL DEFAULT 19.0,
            aktiv INTEGER NOT NULL DEFAULT 1,
            sort_order INTEGER NOT NULL DEFAULT 100
        )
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
            katalog_id INTEGER,
            katalog_preis_snapshot REAL,
            kunden_delta_pct REAL NOT NULL DEFAULT 0,
            sonder_delta_prozent REAL NOT NULL DEFAULT 0,
            mwst_pct REAL NOT NULL DEFAULT 0,
            brutto_aktiv INTEGER,
            sort_order INTEGER NOT NULL DEFAULT 10,
            FOREIGN KEY(kunde_id) REFERENCES kunden(id) ON DELETE CASCADE
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS rabatt_gruppen (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL,
            typ TEXT NOT NULL DEFAULT 'RABATT' CHECK(typ IN ('RABATT', 'SKONTO')),
            prozent REAL NOT NULL DEFAULT 0.0,
            reihenfolge INTEGER NOT NULL DEFAULT 100,
            aktiv INTEGER NOT NULL DEFAULT 1,
            beschreibung TEXT DEFAULT '',
            aktualisiert_am TEXT DEFAULT (datetime('now', 'localtime'))
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS kunde_rabatt_gruppen (
            kunde_id INTEGER NOT NULL,
            rabatt_gruppe_id INTEGER NOT NULL,
            PRIMARY KEY (kunde_id, rabatt_gruppe_id),
            FOREIGN KEY(kunde_id) REFERENCES kunden(id) ON DELETE CASCADE,
            FOREIGN KEY(rabatt_gruppe_id) REFERENCES rabatt_gruppen(id) ON DELETE CASCADE
        )
        """
    )
    _ensure_column(conn, "kunden_preise", "gruppe_code", "TEXT")
    _ensure_column(conn, "kunden_preise", "katalog_id", "INTEGER")
    _ensure_column(conn, "kunden_preise", "katalog_preis_snapshot", "REAL")
    _ensure_column(conn, "kunden_preise", "kunden_delta_pct", "REAL NOT NULL DEFAULT 0")
    _ensure_column(conn, "kunden_preise", "sonder_delta_prozent", "REAL NOT NULL DEFAULT 0")
    _ensure_column(conn, "kunden_preise", "mwst_pct", "REAL NOT NULL DEFAULT 0")
    _ensure_column(conn, "kunden_preise", "brutto_aktiv", "INTEGER")

    _ensure_column(conn, "kunden", "qualitaet_code", "TEXT DEFAULT 'PREMIUM'")
    _ensure_column(conn, "kunden", "brutto_aktiv", "INTEGER NOT NULL DEFAULT 0")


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


def load_discount_groups(db_path: Path, only_active: bool = True) -> list[DiscountGroup]:
    conn = connect_sqlite(db_path, read_only=False)
    try:
        with conn:
            ensure_price_schema(conn)
        sql = "SELECT id, name, typ, prozent, reihenfolge, aktiv, beschreibung FROM rabatt_gruppen"
        if only_active:
            sql += " WHERE aktiv = 1"
        sql += " ORDER BY CASE WHEN typ = 'RABATT' THEN 0 ELSE 1 END, reihenfolge, name"
        rows = conn.execute(sql).fetchall()
        return [
            DiscountGroup(
                id=int(r["id"]),
                name=str(r["name"]),
                typ=str(r["typ"] or "RABATT").upper(),
                prozent=to_decimal(r["prozent"], "0").quantize(
                    PCT_QUANT, rounding=ROUND_HALF_UP
                ),
                reihenfolge=int(r["reihenfolge"] or 100),
                aktiv=bool(r["aktiv"]),
                beschreibung=str(r["beschreibung"] or ""),
            )
            for r in rows
        ]
    finally:
        conn.close()


def load_customer_discount_groups(db_path: Path, kunde_id: int) -> list[DiscountGroup]:
    conn = connect_sqlite(db_path, read_only=False)
    try:
        with conn:
            ensure_price_schema(conn)
        rows = conn.execute(
            """
            SELECT rg.id, rg.name, rg.typ, rg.prozent, rg.reihenfolge, rg.aktiv, rg.beschreibung
            FROM rabatt_gruppen rg
            INNER JOIN kunde_rabatt_gruppen krg ON krg.rabatt_gruppe_id = rg.id
            WHERE krg.kunde_id = ? AND rg.aktiv = 1
            ORDER BY CASE WHEN rg.typ = 'RABATT' THEN 0 ELSE 1 END, rg.reihenfolge, rg.name
            """,
            (int(kunde_id),),
        ).fetchall()
        return [
            DiscountGroup(
                id=int(r["id"]),
                name=str(r["name"]),
                typ=str(r["typ"] or "RABATT").upper(),
                prozent=to_decimal(r["prozent"], "0").quantize(
                    PCT_QUANT, rounding=ROUND_HALF_UP
                ),
                reihenfolge=int(r["reihenfolge"] or 100),
                aktiv=bool(r["aktiv"]),
                beschreibung=str(r["beschreibung"] or ""),
            )
            for r in rows
        ]
    finally:
        conn.close()


def save_customer_discount_groups(
    db_path: Path, kunde_id: int, rabatt_gruppe_ids: list[int]
) -> None:
    conn = connect_sqlite(db_path, read_only=False)
    try:
        with conn:
            ensure_price_schema(conn)
            conn.execute(
                "DELETE FROM kunde_rabatt_gruppen WHERE kunde_id = ?",
                (int(kunde_id),),
            )
            for rg_id in sorted({int(x) for x in rabatt_gruppe_ids}):
                conn.execute(
                    "INSERT OR IGNORE INTO kunde_rabatt_gruppen (kunde_id, rabatt_gruppe_id) VALUES (?, ?)",
                    (int(kunde_id), rg_id),
                )
    finally:
        conn.close()


def load_vat_rates(db_path: Path, only_active: bool = True) -> list[VatRate]:
    conn = connect_sqlite(db_path, read_only=False)
    try:
        with conn:
            ensure_price_schema(conn)
        sql = "SELECT code, label, rate_pct, land, aktiv, sort_order FROM mwst_saetze"
        if only_active:
            sql += " WHERE aktiv = 1"
        sql += " ORDER BY sort_order, code"
        rows = conn.execute(sql).fetchall()
        return [
            VatRate(
                code=str(r["code"]),
                label=str(r["label"] or r["code"]),
                rate_pct=to_decimal(r["rate_pct"], "0").quantize(
                    PCT_QUANT, rounding=ROUND_HALF_UP
                ),
                land=str(r["land"] or ""),
                aktiv=bool(r["aktiv"]),
                sort_order=int(r["sort_order"] or 100),
            )
            for r in rows
        ]
    finally:
        conn.close()


def load_catalog_items(db_path: Path, only_active: bool = True) -> list[CatalogItem]:
    conn = connect_sqlite(db_path, read_only=False)
    try:
        with conn:
            ensure_price_schema(conn)
        sql = "SELECT id, code, bezeichnung, art, gruppe_code, basis_preis, mwst_pct, aktiv, sort_order FROM katalog"
        if only_active:
            sql += " WHERE aktiv = 1"
        sql += " ORDER BY sort_order, code"
        rows = conn.execute(sql).fetchall()
        return [
            CatalogItem(
                id=int(r["id"]),
                code=str(r["code"]),
                bezeichnung=str(r["bezeichnung"] or r["code"]),
                art=str(r["art"] or "produkt"),
                gruppe_code=(
                    str(r["gruppe_code"]).strip().upper() if r["gruppe_code"] else None
                ),
                basis_preis=to_decimal(r["basis_preis"], "0").quantize(
                    CALC_EUR_QUANT, rounding=ROUND_HALF_UP
                ),
                mwst_pct=to_decimal(r["mwst_pct"], "0").quantize(
                    PCT_QUANT, rounding=ROUND_HALF_UP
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
            grp = (
                str(r["gruppe_code"]).strip().upper()
                if ("gruppe_code" in keys and r["gruppe_code"])
                else None
            )
            kat_id = (
                int(r["katalog_id"])
                if ("katalog_id" in keys and r["katalog_id"] is not None)
                else None
            )
            snap = (
                to_decimal(r["katalog_preis_snapshot"]).quantize(
                    CALC_EUR_QUANT, rounding=ROUND_HALF_UP
                )
                if (
                    "katalog_preis_snapshot" in keys
                    and r["katalog_preis_snapshot"] is not None
                )
                else None
            )
            delta = (
                to_decimal(r["kunden_delta_pct"]).quantize(
                    RATE_PCT_QUANT, rounding=ROUND_HALF_UP
                )
                if "kunden_delta_pct" in keys
                else Decimal("0.0000")
            )
            sonder_delta = (
                to_decimal(r["sonder_delta_prozent"]).quantize(
                    RATE_PCT_QUANT, rounding=ROUND_HALF_UP
                )
                if "sonder_delta_prozent" in keys
                else Decimal("0.0000")
            )
            mwst = (
                to_decimal(r["mwst_pct"]).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
                if "mwst_pct" in keys
                else Decimal("0.00")
            )
            brutto_raw = r["brutto_aktiv"] if "brutto_aktiv" in keys else None
            brutto_flag = None if brutto_raw is None else bool(brutto_raw)
            result.append(
                CustomerPriceItem(
                    id=int(r["id"]),
                    kunde_id=int(r["kunde_id"]),
                    position_label=str(r["position_label"] or "Position"),
                    base_price=to_decimal(r["base_price"]).quantize(
                        CALC_EUR_QUANT, rounding=ROUND_HALF_UP
                    ),
                    override_mode=str(r["override_mode"] or "inherit"),
                    override_raw=str(r["override_raw"] or ""),
                    sort_order=int(r["sort_order"] or 10),
                    gruppe_code=grp,
                    katalog_id=kat_id,
                    katalog_preis_snapshot=snap,
                    kunden_delta_pct=delta,
                    sonder_delta_prozent=sonder_delta,
                    mwst_pct=mwst,
                    brutto_aktiv=brutto_flag,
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
    """Liefert den Gruppen-/Positions-Prozentsatz vor Kunden-Aufschlag und MwSt."""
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


def compute_position_pricing_decimal(
    item: CustomerPriceItem,
    tier: QualityTier,
    fallback_pct: Decimal,
    group_rates_pct: Optional[dict[str, Decimal]] = None,
    customer_brutto_aktiv: bool = False,
    discount_groups: Optional[list[DiscountGroup]] = None,
) -> PositionPricingResult:
    """Berechnet die vollständige Kette mit 4 Nachkommastellen intern.

    1. Basis (Snapshot falls vorhanden, sonst base_price) + Gruppen-/Override-%
    2. Optionaler Kunden-Aufschlag/Abschlag (kunden_delta_pct) + sonder_delta_prozent
    3. Gestaffelte Kundenrabatte (typ='RABATT', multiplikativ nach reihenfolge)
    4. Skonto (typ='SKONTO', getrennt ausgewiesen als Zahlungsbedingung)
    5. Optionale MwSt. (nur wenn brutto_aktiv greift)
    6. Ausgabe auf 0.01 EUR gerundet
    """
    basis = (
        item.katalog_preis_snapshot
        if item.katalog_preis_snapshot is not None
        else item.base_price
    )
    basis_4 = to_decimal(basis, "0").quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)

    group_pct = compute_item_effective_pct(
        item, tier, fallback_pct, group_rates_pct=group_rates_pct
    )
    after_group_net_4 = (
        basis_4 * (Decimal("1") + (group_pct / Decimal("100")))
    ).quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)

    delta_pct = to_decimal(item.kunden_delta_pct, "0")
    sonder_pct = to_decimal(item.sonder_delta_prozent, "0")
    after_customer_net_4 = (
        after_group_net_4
        * (Decimal("1") + (delta_pct / Decimal("100")))
        * (Decimal("1") + (sonder_pct / Decimal("100")))
    ).quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)

    # Gestaffelte Rabatte (multiplikativ)
    active_discounts = sorted(
        [d for d in (discount_groups or []) if d.aktiv],
        key=lambda d: (0 if d.typ.upper() == "RABATT" else 1, d.reihenfolge, d.name),
    )
    current_net_4 = after_customer_net_4
    discount_factor = Decimal("1")
    applied_labels: list[str] = []
    skonto_pct = Decimal("0.00")

    for dg in active_discounts:
        pct = to_decimal(dg.prozent, "0")
        if pct == Decimal("0"):
            continue
        if dg.typ.upper() == "SKONTO":
            # Skonto getrennt halten (Zahlungsbedingung)
            skonto_pct = (skonto_pct + pct).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)
            applied_labels.append(f"Skonto: {dg.name} (-{pct.quantize(PCT_QUANT)} %)")
        else:
            step_factor = Decimal("1") - (pct / Decimal("100"))
            discount_factor *= step_factor
            current_net_4 = (current_net_4 * step_factor).quantize(
                CALC_EUR_QUANT, rounding=ROUND_HALF_UP
            )
            applied_labels.append(f"{dg.name} (-{pct.quantize(PCT_QUANT)} %)")

    after_discount_net_4 = current_net_4
    discount_pct_effective = (
        ((Decimal("1") - discount_factor) * Decimal("100")).quantize(
            PCT_QUANT, rounding=ROUND_HALF_UP
        )
        if discount_factor != Decimal("1")
        else Decimal("0.00")
    )

    # Skonto-Wirkung separat ausweisen (nicht blind in net_display/gross_display)
    skonto_amount_4 = (
        (after_discount_net_4 * (skonto_pct / Decimal("100"))).quantize(
            CALC_EUR_QUANT, rounding=ROUND_HALF_UP
        )
        if skonto_pct > Decimal("0")
        else Decimal("0.0000")
    )
    after_skonto_net_4 = (after_discount_net_4 - skonto_amount_4).quantize(
        CALC_EUR_QUANT, rounding=ROUND_HALF_UP
    )

    vat_applied = (
        customer_brutto_aktiv
        if item.brutto_aktiv is None
        else bool(item.brutto_aktiv)
    )
    vat_pct = to_decimal(item.mwst_pct, "0") if vat_applied else Decimal("0")
    vat_amount_4 = (
        (after_discount_net_4 * (vat_pct / Decimal("100"))).quantize(
            CALC_EUR_QUANT, rounding=ROUND_HALF_UP
        )
        if vat_applied
        else Decimal("0.0000")
    )
    final_4 = (after_discount_net_4 + vat_amount_4).quantize(
        CALC_EUR_QUANT, rounding=ROUND_HALF_UP
    )

    net_display = after_discount_net_4.quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
    gross_display = final_4.quantize(EUR_QUANT, rounding=ROUND_HALF_UP)
    output_display = gross_display if vat_applied else net_display

    if vat_applied:
        skonto_vat_4 = (after_skonto_net_4 * (vat_pct / Decimal("100"))).quantize(
            CALC_EUR_QUANT, rounding=ROUND_HALF_UP
        )
        after_skonto_display = (after_skonto_net_4 + skonto_vat_4).quantize(
            EUR_QUANT, rounding=ROUND_HALF_UP
        )
    else:
        after_skonto_display = after_skonto_net_4.quantize(
            EUR_QUANT, rounding=ROUND_HALF_UP
        )

    return PositionPricingResult(
        group_pct=group_pct,
        after_group_net_4=after_group_net_4,
        kunden_delta_pct=delta_pct,
        sonder_delta_prozent=sonder_pct,
        after_customer_net_4=after_customer_net_4,
        discount_pct_effective=discount_pct_effective,
        after_discount_net_4=after_discount_net_4,
        skonto_pct=skonto_pct,
        skonto_amount_4=skonto_amount_4,
        after_skonto_net_4=after_skonto_net_4,
        vat_applied=vat_applied,
        vat_pct=vat_pct,
        vat_amount_4=vat_amount_4,
        final_4=final_4,
        net_display=net_display,
        gross_display=gross_display,
        output_display=output_display,
        after_skonto_display=after_skonto_display,
        applied_discounts=applied_labels,
    )


def compute_item_new_price_decimal(
    base_price: Decimal,
    effective_pct: Decimal,
) -> Decimal:
    """Rechnet exakt mit Decimal und rundet erst am Ende auf EUR_QUANT."""
    factor = Decimal("1") + (effective_pct / Decimal("100"))
    return (base_price * factor).quantize(EUR_QUANT, rounding=ROUND_HALF_UP)


def apply_catalog_price_update(
    conn: sqlite3.Connection,
    catalog_id: int,
    new_basis_price: Decimal,
    old_basis_price: Optional[Decimal] = None,
) -> int:
    """Aktualisiert den Katalog-Basispreis und führt sonder_delta_prozent bei überholendem Preis auf 0 zurück."""
    new_4 = to_decimal(new_basis_price, "0").quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)
    old_4 = (
        to_decimal(old_basis_price, "0").quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)
        if old_basis_price is not None
        else None
    )
    rows = conn.execute(
        """
        SELECT kp.id, kp.base_price, kp.katalog_preis_snapshot, kp.kunden_delta_pct,
               kp.sonder_delta_prozent, COALESCE(k.brutto_aktiv, 0) AS kunde_brutto
        FROM kunden_preise kp
        LEFT JOIN kunden k ON k.id = kp.kunde_id
        WHERE kp.katalog_id = ?
        """,
        (int(catalog_id),),
    ).fetchall()
    reset_count = 0
    for r in rows:
        pos_id = int(r["id"])
        prev_snap = (
            to_decimal(r["katalog_preis_snapshot"], "0").quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)
            if r["katalog_preis_snapshot"] is not None
            else to_decimal(r["base_price"], "0").quantize(CALC_EUR_QUANT, rounding=ROUND_HALF_UP)
        )
        delta_pct = to_decimal(r["kunden_delta_pct"], "0")
        sonder_pct = to_decimal(r["sonder_delta_prozent"], "0")
        if sonder_pct == Decimal("0"):
            conn.execute(
                "UPDATE kunden_preise SET base_price=?, katalog_preis_snapshot=? WHERE id=?",
                (float(new_4), float(new_4), pos_id),
            )
            continue
        old_target = prev_snap * (Decimal("1") + delta_pct / Decimal("100")) * (Decimal("1") + sonder_pct / Decimal("100"))
        new_base_target = new_4 * (Decimal("1") + delta_pct / Decimal("100"))
        catalog_rose = (old_4 is None and new_4 > prev_snap) or (old_4 is not None and new_4 > old_4)
        if catalog_rose and new_base_target >= old_target:
            conn.execute(
                "UPDATE kunden_preise SET base_price=?, katalog_preis_snapshot=?, sonder_delta_prozent=0 WHERE id=?",
                (float(new_4), float(new_4), pos_id),
            )
            reset_count += 1
        else:
            conn.execute(
                "UPDATE kunden_preise SET katalog_preis_snapshot=? WHERE id=?",
                (float(new_4), pos_id),
            )
    return reset_count
