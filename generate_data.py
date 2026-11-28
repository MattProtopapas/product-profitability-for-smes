"""Generate a fake product dataset with Faker.

Produces a CSV with one row per product: yearly units, price, cost, return rate, handling
labour per unit, space used and market demand ceiling. A few "bestseller traps" are planted:
products with big revenue but thin margins, high returns and heavy handling, so the revenue
ranking and the true profit ranking genuinely disagree. A small percentage of rows are
deliberately corrupted so validate_data.py has real work to do - pass --error-rate 0 for a
perfectly clean dataset.
"""

import argparse
import csv
import os
import random

from faker import Faker

from product_common import CATEGORIES, CSV_FIELDS, RAW_DATA_PATH

NOUNS = {
    "Home & Garden": ["Planter", "Lantern", "Cushion", "Trellis", "Doormat"],
    "Kitchen": ["Skillet", "Blender", "Knife Set", "Kettle", "Colander"],
    "Office": ["Desk Lamp", "Organiser", "Notebook Set", "Chair Mat", "Monitor Stand"],
    "Outdoor": ["Tent", "Camping Stove", "Backpack", "Cooler", "Hammock"],
    "Pet Supplies": ["Pet Bed", "Chew Toy", "Feeder", "Leash", "Carrier"],
    "Toys": ["Puzzle", "Building Set", "Plush Toy", "Board Game", "Art Kit"],
}


def generate_product(fake: Faker, index: int, trap: bool) -> dict:
    category = random.choice(CATEGORIES)
    price = round(random.lognormvariate(3.3, 0.7), 2)  # median ~27, long right tail
    price = min(max(price, 4.0), 260.0)

    if trap:
        # Bestseller trap: sells a lot, thin gross margin, returned often, fiddly to ship.
        price = round(random.uniform(18, 55), 2)
        gross_margin = random.uniform(0.28, 0.36)
        units = int(random.uniform(14_000, 24_000))
        return_rate = random.uniform(0.10, 0.16)
        handling = random.uniform(3.5, 6)
    else:
        gross_margin = random.uniform(0.30, 0.60)
        units = int(random.uniform(300, 9_000) * min(1.5, 40 / price + 0.2))
        return_rate = random.uniform(0.005, 0.08)
        handling = random.uniform(0.3, 2.2)

    units = max(units, 120)
    return {
        "product_id": f"PRD-{index:04d}",
        "product_name": f"{fake.color_name()} {random.choice(NOUNS[category])}",
        "category": category,
        "units_sold": units,
        "unit_price": price,
        "unit_cost": round(price * (1 - gross_margin), 2),
        "return_rate": round(return_rate, 4),
        "handling_minutes": round(handling, 1),
        "space_units": round(random.uniform(0.2, 1.5) if not trap else random.uniform(1.2, 2.5), 2),
        "max_demand_units": int(units * random.uniform(1.0, 1.3)),
    }


def corrupt_row(row: dict) -> dict:
    """Introduce one realistic data-quality issue into a row, in place."""
    issue = random.choice(["negative_price", "bad_return_rate", "blank_units", "zero_space", "blank_category"])
    if issue == "negative_price":
        row["unit_price"] = -abs(row["unit_price"])
    elif issue == "bad_return_rate":
        row["return_rate"] = 1.4
    elif issue == "blank_units":
        row["units_sold"] = ""
    elif issue == "zero_space":
        row["space_units"] = 0
    elif issue == "blank_category":
        row["category"] = ""
    return row


def generate_dataset(products: int, traps: int, error_rate: float, seed: int | None) -> list[dict]:
    if seed is not None:
        random.seed(seed)
        Faker.seed(seed)
    fake = Faker()

    trap_ids = set(random.sample(range(1, products + 1), k=min(traps, products)))
    rows = [generate_product(fake, i, i in trap_ids) for i in range(1, products + 1)]

    n_errors = round(len(rows) * error_rate)
    for row in random.sample(rows, k=min(n_errors, len(rows))):
        corrupt_row(row)

    # Inject a duplicate product ID to exercise the validator's duplicate check.
    if error_rate > 0 and len(rows) > 1:
        dup = dict(rows[0])
        dup["product_id"] = rows[-1]["product_id"]
        rows.append(dup)

    return rows


def write_csv(rows: list[dict], path: str) -> None:
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        writer.writeheader()
        writer.writerows(rows)


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate fake product data for the profitability pipeline.")
    parser.add_argument("--products", type=int, default=40, help="Number of products (default: 40)")
    parser.add_argument("--traps", type=int, default=5, help="Number of 'bestseller trap' products to plant (default: 5)")
    parser.add_argument(
        "--error-rate",
        type=float,
        default=0.05,
        help="Fraction of rows (0-1) to deliberately corrupt, to exercise validate_data.py (default: 0.05)",
    )
    parser.add_argument("--seed", type=int, default=None, help="Random seed for reproducible output")
    parser.add_argument("--output", type=str, default=RAW_DATA_PATH, help="Path to write the raw CSV to")
    args = parser.parse_args()

    if args.products < 5:
        parser.error("--products must be at least 5")

    rows = generate_dataset(args.products, args.traps, args.error_rate, args.seed)
    write_csv(rows, args.output)
    print(f"Generated {len(rows)} rows ({round(args.error_rate * 100)}% target error rate) -> {args.output}")


if __name__ == "__main__":
    main()
