"""Create samples/sales.csv, a year of invented orders for a coffee shop."""

import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

SAMPLES = Path(__file__).parent / "samples"


PRODUCTS = {"Beans": [("House blend 1kg", 18.5), ("Decaf 1kg", 19.0), ("Single origin 250g", 9.5)],
            "Equipment": [("Hand grinder", 64.0), ("Pour-over kit", 38.0)],
            "Classes": [("Barista basics", 55.0), ("Latte art", 45.0)],
            "Gifts": [("Gift box", 32.0), ("Mug", 12.0)]}


def make_sales(start, end, first_id, seed, per_day):
    """Invent orders for a coffee shop, busier towards the end of the year."""
    rng = random.Random(seed)
    rows, number, day = [], first_id, start
    while day <= end:
        season = 1 + 0.6 * (day.month in (11, 12)) - 0.25 * (day.month in (1, 2))
        for _ in range(rng.randint(0, round(per_day * 2 * season))):
            category = rng.choices(list(PRODUCTS), weights=[55, 15, 12, 18])[0]
            product, price = rng.choice(PRODUCTS[category])
            quantity = rng.choices([1, 2, 3], weights=[70, 22, 8])[0]
            rows.append([f"A{number}", day.strftime("%d/%m/%Y"), category, product,
                         rng.choice(["Online", "Online", "Shop", "Market stall"]),
                         quantity, f"{price * quantity:.2f}"])
            number += 1
        day += timedelta(days=1)
    return pd.DataFrame(rows, columns=["Order ID", "Order Date", "Category", "Product",
                                       "Channel", "Quantity", "Order Total"])


def make_dashboard_sample():
    sales = make_sales(date(2026, 1, 1), date(2026, 12, 20), 1001, seed=7, per_day=1.6)
    # Give a few orders a second item, as real exports do.
    for row in range(60, 100, 8):
        sales.loc[row + 1, ["Order ID", "Order Date"]] = sales.loc[row, ["Order ID", "Order Date"]]
    # Add the sort of mess a real export has.
    sales.loc[5, "Order Total"] = "£1,280.00"
    sales.loc[9, "Order Total"] = "-19.00"
    sales.loc[14, "Order Total"] = "TBC"
    sales.loc[20, "Order Date"] = "31/02/2026"
    sales.loc[30, "Category"] = " beans "
    sales.loc[40, "Category"] = ""
    sales = pd.concat([sales, sales.iloc[[3, 50]]])
    sales.to_csv(SAMPLES / "sales.csv", index=False)


if __name__ == "__main__":
    SAMPLES.mkdir(exist_ok=True)
    make_dashboard_sample()
    print(f"Sample file saved in {SAMPLES}")
