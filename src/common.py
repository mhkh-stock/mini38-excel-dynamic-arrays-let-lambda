"""Shared paths + deterministic SAMPLE dataset for Mini #38.

Saffron Shelf is a fictional store invented for this pack (name checked
against earlier minis, not reused). All data is SAMPLE / DEMO.
"""
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
OUTPUTS = ROOT / "outputs"
STORE = "Saffron Shelf"
SEED_NOTE = "deterministic pattern, no RNG"

REGIONS = ["Karachi", "Lahore", "Islamabad", "Peshawar"]
CHANNELS = ["Online", "Retail"]
# category -> [(product, unit_price_pkr, unit_cost_pkr)]
CATALOG = {
    "Spices": [("Turmeric 500g", 900, 540), ("Chilli Flakes 250g", 700, 420)],
    "Dry Fruit": [("Almonds 1kg", 3200, 2240), ("Raisins 500g", 1100, 660)],
    "Tea": [("Green Tea 250g", 1500, 900), ("Kehwa Blend 250g", 1300, 780)],
    "Honey": [("Acacia Honey 500g", 2400, 1560), ("Wild Honey 250g", 1600, 1040)],
}
CATEGORIES = list(CATALOG)
DISCOUNTS = [0, 5, 10, 0, 15, 10, 20, 5]
QTYS = [2, 5, 1, 8, 3, 12, 4, 6, 2, 10, 1, 7]

COLUMNS = ["order_id", "order_date", "region", "category", "product",
           "channel", "quantity", "unit_price_pkr", "discount_pct",
           "revenue_pkr", "cost_pkr", "order_code"]


def make_orders(n=36):
    """36 SAMPLE orders, Nov 2026. Revenue/cost are whole PKR:
    revenue = qty*price*(100-discount)/100, cost = qty*unit_cost."""
    orders = []
    flat = [(cat, p) for cat in CATEGORIES for p in CATALOG[cat]]
    for i in range(n):
        cat, (product, price, unit_cost) = flat[i % len(flat)]
        region = REGIONS[(i * 3 + i // 5) % len(REGIONS)]
        channel = CHANNELS[i % 2]
        qty = QTYS[i % len(QTYS)]
        disc = DISCOUNTS[i % len(DISCOUNTS)]
        revenue = qty * price * (100 - disc) // 100
        assert qty * price * (100 - disc) % 100 == 0
        oid = f"SS-{i + 1:03d}"
        orders.append({
            "order_id": oid,
            "order_date": f"2026-11-{(i % 28) + 1:02d}",
            "region": region,
            "category": cat,
            "product": product,
            "channel": channel,
            "quantity": qty,
            "unit_price_pkr": price,
            "discount_pct": disc,
            "revenue_pkr": revenue,
            "cost_pkr": qty * unit_cost,
            "order_code": f"{oid}|{region}|{channel}",
        })
    return orders
