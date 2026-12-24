from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from fractions import Fraction
from typing import Any, Optional

EUR_QUANT = Decimal("0.01")
PCT_QUANT = Decimal("0.01")


def to_decimal(value: Any, default: str = "0") -> Decimal:
    if value is None:
        return Decimal(default)
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    raw = str(value).strip().replace("€", "").replace("%", "").replace(" ", "")
    if not raw:
        return Decimal(default)
    if "," in raw and "." in raw:
        raw = raw.replace(".", "").replace(",", ".") if raw.rfind(",") > raw.rfind(".") else raw.replace(",", "")
    elif "," in raw:
        raw = raw.replace(",", ".")
    try:
        return Decimal(raw)
    except Exception:
        return Decimal(default)


@dataclass
class CustomerPriceItem:
    id: Optional[int]
    kunde_id: int
    position_label: str
    base_price: Decimal
    override_mode: str = "inherit"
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
    pass_through: bool = False
