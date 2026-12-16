"""Deterministic synthetic records. Brand and style names identify sample product families."""

import csv
import io
import random
from datetime import date, timedelta
from pathlib import Path

from .database import MARKETS, CONDITIONS, STATUSES
from .ingestion import COMPARABLE, INVENTORY, OPPORTUNITY

AS_OF = "2026-01-15"
SEED = 20260115
CATALOG = (
    ("Nike", "Dunk Low Panda", "Footwear", 84),
    ("New Balance", "990v5 Grey", "Footwear", 122),
    ("Adidas", "Samba OG White", "Footwear", 79),
    ("Salomon", "XT-6 Black", "Footwear", 145),
    ("Converse", "Chuck 70 Black", "Footwear", 53),
    ("Patagonia", "Better Sweater", "Clothing", 76),
    ("Levi's", "501 Original Indigo", "Clothing", 43),
    ("Arc'teryx", "Atom Jacket", "Clothing", 174),
    ("Carhartt", "Detroit Jacket", "Clothing", 130),
    ("Lululemon", "Define Jacket", "Clothing", 70),
    ("Tiffany & Co.", "Return to Tiffany Heart Tag", "Jewelry", 217),
    ("Pandora", "Moments Bracelet", "Jewelry", 54),
    ("Mejuri", "Bold Hoops", "Jewelry", 62),
    ("David Yurman", "Cable Classics Bracelet", "Jewelry", 295),
    ("Swarovski", "Matrix Tennis Bracelet", "Jewelry", 89),
    ("Coach", "Tabby 26", "Handbags", 225),
    ("Longchamp", "Le Pliage Original", "Handbags", 86),
    ("Kate Spade", "Knott Satchel", "Handbags", 114),
    ("Fjällräven", "Kånken Tote", "Handbags", 55),
    ("Baggu", "Medium Crescent", "Handbags", 39),
    ("Ray-Ban", "Wayfarer Classic", "Accessories", 87),
    ("Herschel", "Little America Backpack", "Accessories", 52),
    ("Oakley", "Holbrook", "Accessories", 93),
    ("Gucci", "GG Marmont Belt", "Accessories", 211),
    ("Burberry", "Check Cashmere Scarf", "Accessories", 155),
)
SIZES = {
    "Footwear": ("US 7", "US 8", "US 9", "US 10", "US 11"),
    "Clothing": ("XS", "S", "M", "L", "XL"),
    "Jewelry": ("Small", "Medium", "Large", "Adjustable", "One Size"),
    "Handbags": ("Black", "Brown", "Tan", "Navy", "Green"),
    "Accessories": ("Black", "Grey", "Tan", "Blue", "Green"),
}
MARKET_PRICE = (1.04, 0.99, 1.04, 1.10, 0.92, 0.88)
MARKET_SPEED = (0.80, 1.02, 1.08, 1.24, 0.92, 1.12)
AFFINITY = {
    "Footwear": (0, 1, 3, 5), "Clothing": (0, 1, 3, 4),
    "Jewelry": (0, 2, 4, 5), "Handbags": (0, 2, 4, 5),
    "Accessories": (0, 1, 2, 5),
}
SAMPLE_FIELDS = {
    "comparables.csv": COMPARABLE, "opportunities.csv": OPPORTUNITY, "inventory.csv": INVENTORY,
}


def demo_records():
    rng = random.Random(SEED)
    as_of = date.fromisoformat(AS_OF)
    data = {name: [] for name in SAMPLE_FIELDS}
    listings, opportunities, inventory = data.values()
    for brand, model, category, base in CATALOG:
        for size in SIZES[category]:
            index = len(opportunities) + 1
            product_id = f"DP-{index:03d}"
            product = dict(product_id=product_id, brand=brand, model=model, category=category, size=size,
                           title=f"{brand} {model}")
            condition = rng.choices(CONDITIONS, (1, 4, 5, 1))[0]
            level = {"New": 1.20, "Like New": 1.05, "Good": 0.92, "Fair": 0.72}[condition]
            value = base * level * rng.uniform(0.88, 1.12)
            momentum = rng.uniform(0.4, 1.8)
            for market in rng.sample(range(len(MARKETS)), rng.randint(4, 6)):
                market_value = value * MARKET_PRICE[market]
                fit = market in AFFINITY[category]
                sold_count = max(0, round((rng.randint(2, 9) + int(fit) * 2) / momentum))
                for i in range(sold_count + rng.randint(2, 6)):
                    sold = i < sold_count
                    obs = as_of - timedelta(days=rng.randint(0, 16))
                    sale = obs - timedelta(days=rng.randint(0, 137)) if sold else None
                    days = round(rng.lognormvariate(2.65, 0.62) * momentum * MARKET_SPEED[market])
                    start = (sale or obs) - timedelta(days=days)
                    comp_condition = condition if rng.random() > 0.09 else rng.choice(CONDITIONS)
                    price = market_value * rng.uniform(0.82, 1.16)
                    if comp_condition != condition:
                        price *= 0.86 if comp_condition == "Fair" else 1.06
                    if sold and rng.random() < 0.015:
                        price *= 2.5
                    listings.append(dict(
                        listing_id=f"DL-{len(listings) + 1:06d}", **product, condition=comp_condition,
                        marketplace=MARKETS[market], asking_price=round(price * rng.uniform(1.02, 1.23), 2),
                        sold_price=round(price, 2) if sold and rng.random() > 0.04 else None,
                        shipping_cost=round(rng.uniform(4, 13), 2), currency="USD",
                        listing_date=start.isoformat(), sale_date=sale.isoformat() if sold else None,
                        status="Sold" if sold else "Active", observation_date=obs.isoformat(),
                        source_url=None, source_type="Synthetic",
                    ))
            price = round(value * rng.uniform(0.28, 1.06), 2)
            extras = round(rng.uniform(0, 12), 2)
            opportunities.append(dict(
                opportunity_id=f"DO-{index:03d}", product_id=product_id,
                condition=rng.choice(CONDITIONS) if index % 11 == 0 else condition,
                purchase_price=price, acquisition_expenses=extras,
                source=rng.choice(("Synthetic thrift purchase", "Synthetic local offer", "Synthetic estate sale")),
                notes="Demonstration opportunity",
            ))
            if index % 3 == 0:
                status = rng.choices(STATUSES, (2, 2, 5, 7, 1))[0]
                acquired = as_of - timedelta(days=rng.randint(24, 118))
                listed = acquired + timedelta(days=rng.randint(0, 8)) if status in ("Listed", "Sold") else None
                sale = min(as_of, listed + timedelta(days=rng.randint(3, 56))) if status == "Sold" else None
                inventory.append(dict(
                    inventory_id=f"DI-{index:03d}", product_id=product_id, condition=condition,
                    purchase_date=acquired.isoformat(), purchase_price=price, acquisition_expenses=extras,
                    listing_date=listed.isoformat() if listed else None,
                    asking_price=round(value * 1.12, 2) if listed else None,
                    marketplace=MARKETS[rng.choice(AFFINITY[category])] if listed else None, status=status,
                    sale_date=sale.isoformat() if sale else None,
                    sale_price=round(value * rng.uniform(0.81, 1.17), 2) if sale else None,
                    actual_expenses=round(0.12 * value + 8, 2) if sale else None,
                    planned_net_profit=round(value * 0.88 - price - extras - 8, 2),
                    notes="Demonstration inventory",
                ))
    return data


def write_demo_data(directory):
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    data = demo_records()
    outputs = {}
    for name, records in data.items():
        stream = io.StringIO(newline="")
        writer = csv.DictWriter(stream, fieldnames=SAMPLE_FIELDS[name], lineterminator="\n")
        writer.writeheader()
        writer.writerows(records)
        outputs[directory / name] = stream.getvalue().encode("utf-8")
    for path, content in outputs.items():
        if path.exists() and path.read_bytes() != content:
            raise ValueError(f"{path} differs from the synthetic sample. Choose a new directory")
    for path, content in outputs.items():
        if not path.exists():
            with path.open("xb") as file:
                file.write(content)
    return {name: len(rows) for name, rows in data.items()}
