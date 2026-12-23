"""Deterministic synthetic sales data for the sample workbook.

Everything here is fictional: products, sales reps and invoices are generated
from a seeded random number generator, so the same seed always produces the
same workbook (and therefore the same expected test results).

A small, fixed list of *anomalies* is injected on purpose so the validation
routine (VBA ``modValidate`` and its Python port) has something to catch.
"""

from __future__ import annotations

import random
from dataclasses import dataclass, replace
from datetime import date, timedelta

MONTHS: tuple[str, ...] = ("2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06")
REGIONS: tuple[str, ...] = ("North", "Northeast", "Midwest", "Southeast", "South")
MAX_DISCOUNT = 0.30

# Two fictional reps per region.
SALES_REPS: dict[str, tuple[str, str]] = {
    "North": ("Ana Ribeiro", "Bruno Costa"),
    "Northeast": ("Carla Mendes", "Diego Alves"),
    "Midwest": ("Elisa Prado", "Felipe Rocha"),
    "Southeast": ("Gabriela Lima", "Henrique Dias"),
    "South": ("Isabela Nunes", "Joao Teixeira"),
}
REGION_WEIGHTS: dict[str, float] = {
    "North": 0.08,
    "Northeast": 0.17,
    "Midwest": 0.12,
    "Southeast": 0.43,
    "South": 0.20,
}

# (product, category, list price in BRL)
PRODUCTS: tuple[tuple[str, str, float], ...] = (
    ("Ball bearing 6204", "Components", 38.90),
    ("Hydraulic hose 1/2in", "Components", 74.50),
    ("V-belt A42", "Components", 29.90),
    ("Safety gloves (pair)", "Safety", 18.70),
    ("Safety helmet", "Safety", 54.00),
    ("Industrial lubricant 5L", "Consumables", 129.00),
    ("Cutting disc 7in", "Consumables", 12.40),
    ("Digital caliper", "Tools", 189.00),
    ("Torque wrench", "Tools", 459.00),
    ("Cordless drill", "Tools", 899.00),
)
DISCOUNT_CHOICES = (0.0, 0.0, 0.0, 0.05, 0.05, 0.10, 0.10, 0.15, 0.20, 0.25)
SEASONALITY = {"01": 0.85, "02": 0.90, "03": 1.05, "04": 1.00, "05": 1.10, "06": 1.15}


@dataclass(frozen=True)
class SaleRow:
    """One raw line of a monthly sheet. Fields may hold invalid values on purpose."""

    sale_date: date | None
    invoice_id: str | None
    region: str | None
    sales_rep: str | None
    product: str | None
    category: str | None
    quantity: float | None
    unit_price: float | None
    discount: float | None


# (month, zero-based row index inside the month, anomaly kind)
ANOMALIES: tuple[tuple[str, int, str], ...] = (
    ("2026-01", 3, "blank_region"),
    ("2026-01", 10, "discount_above_policy"),
    ("2026-02", 7, "negative_quantity"),
    ("2026-03", 2, "duplicate_invoice"),
    ("2026-03", 15, "date_outside_month"),
    ("2026-04", 4, "invalid_discount"),
    ("2026-05", 8, "zero_price"),
    ("2026-05", 20, "unknown_region"),
    ("2026-06", 6, "discount_above_policy"),
    ("2026-06", 12, "missing_date"),
)


def _month_bounds(month: str) -> tuple[date, int]:
    year, mon = (int(p) for p in month.split("-"))
    first = date(year, mon, 1)
    nxt = date(year + (mon == 12), mon % 12 + 1, 1)
    return first, (nxt - first).days


def _clean_month(month: str, rng: random.Random) -> list[SaleRow]:
    first, n_days = _month_bounds(month)
    n_rows = round(rng.randint(60, 80) * SEASONALITY[month[-2:]])
    regions = list(REGION_WEIGHTS)
    weights = list(REGION_WEIGHTS.values())
    rows: list[SaleRow] = []
    for i in range(n_rows):
        region = rng.choices(regions, weights)[0]
        product, category, list_price = rng.choice(PRODUCTS)
        rows.append(
            SaleRow(
                sale_date=first + timedelta(days=rng.randrange(n_days)),
                invoice_id=f"INV-{month.replace('-', '')}-{i + 1:04d}",
                region=region,
                sales_rep=rng.choice(SALES_REPS[region]),
                product=product,
                category=category,
                quantity=float(rng.randint(1, 40)),
                unit_price=round(list_price * rng.uniform(0.95, 1.05), 2),
                discount=rng.choice(DISCOUNT_CHOICES),
            )
        )
    rows.sort(key=lambda r: (r.sale_date, r.invoice_id))
    return rows


def _apply_anomaly(rows: list[SaleRow], idx: int, kind: str, month: str) -> None:
    row = rows[idx]
    first, n_days = _month_bounds(month)
    if kind == "blank_region":
        rows[idx] = replace(row, region=None)
    elif kind == "unknown_region":
        rows[idx] = replace(row, region="Mercosur")
    elif kind == "negative_quantity":
        rows[idx] = replace(row, quantity=-5.0)
    elif kind == "zero_price":
        rows[idx] = replace(row, unit_price=0.0)
    elif kind == "discount_above_policy":
        rows[idx] = replace(row, discount=0.45 if month.endswith("01") else 0.40)
    elif kind == "invalid_discount":
        rows[idx] = replace(row, discount=1.2)
    elif kind == "duplicate_invoice":
        rows[idx] = replace(row, invoice_id=rows[0].invoice_id)
    elif kind == "date_outside_month":
        rows[idx] = replace(row, sale_date=first + timedelta(days=n_days + 3))
    elif kind == "missing_date":
        rows[idx] = replace(row, sale_date=None)
    else:  # pragma: no cover - guarded by tests
        raise ValueError(f"unknown anomaly: {kind}")


def generate_sales(seed: int = 42, inject_anomalies: bool = True) -> dict[str, list[SaleRow]]:
    """Return ``{"2026-01": [SaleRow, ...], ...}`` for the six sample months."""
    rng = random.Random(seed)
    data = {month: _clean_month(month, rng) for month in MONTHS}
    if inject_anomalies:
        for month, idx, kind in ANOMALIES:
            _apply_anomaly(data[month], idx, kind, month)
    return data
