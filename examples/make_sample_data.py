"""Generate the synthetic example dataset used by the README demo and the tests.

Usage:
    python make_sample_data.py [--out sample_sales.csv] [--rows 3000] [--seed 7]

Every value is randomly generated: no real company, customer or product is represented.
Stdlib only, so it runs anywhere the skill does.
"""

import argparse
import csv
import random
from datetime import date, timedelta
from pathlib import Path

REGIONS = ["North", "South", "East", "West"]
CHANNELS = ["Retail", "E-commerce", "Wholesale"]
CATEGORIES = {
    "Beverages": (8_000, 25_000),
    "Snacks": (5_000, 18_000),
    "Personal Care": (15_000, 60_000),
    "Household": (12_000, 45_000),
    "Dairy": (9_000, 30_000),
    "Frozen": (20_000, 70_000),
}
PRODUCTS_PER_CATEGORY = 5


def generate(rows: int, seed: int) -> list[dict]:
    rng = random.Random(seed)
    start = date(2023, 1, 1)
    span_days = (date(2025, 12, 31) - start).days
    out = []
    for i in range(rows):
        d = start + timedelta(days=rng.randint(0, span_days))
        category = rng.choice(list(CATEGORIES))
        lo, hi = CATEGORIES[category]
        product = f"{category[:3].upper()}-{rng.randint(1, PRODUCTS_PER_CATEGORY):02d}"
        units = rng.randint(1, 40)
        price = rng.randint(lo, hi) // 500 * 500
        # mild growth over time + an e-commerce tilt, so the demo has a story to tell
        growth = 1 + 0.12 * (d.year - 2023)
        channel = rng.choices(CHANNELS, weights=[5, 3 + (d.year - 2023), 2])[0]
        discount = rng.choice([0, 0, 0, 5, 10, 15])
        revenue = round(units * price * growth * (1 - discount / 100))
        out.append({
            "order_id": f"ORD-{i + 1:05d}",
            "order_date": d.isoformat(),
            "region": rng.choices(REGIONS, weights=[4, 3, 2, 2])[0],
            "channel": channel,
            "category": category,
            "product": product,
            "units": units,
            "unit_price": price,
            "discount_pct": discount,
            "revenue": revenue,
        })
    return out


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", default=str(Path(__file__).with_name("sample_sales.csv")))
    parser.add_argument("--rows", type=int, default=3000)
    parser.add_argument("--seed", type=int, default=7)
    args = parser.parse_args()

    data = generate(args.rows, args.seed)
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    with out.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=list(data[0]))
        writer.writeheader()
        writer.writerows(data)
    print(f"Wrote {len(data)} rows to {out.resolve()}")


if __name__ == "__main__":
    main()
