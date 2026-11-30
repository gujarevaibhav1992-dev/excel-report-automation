"""Generate realistic, deliberately messy sample exports for the demo."""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

random.seed(7)
OUT = Path(__file__).parent / "sample_data"
OUT.mkdir(exist_ok=True)

PRODUCTS = {"Laptop": 55000, "Monitor": 12000, "Keyboard": 1500, "Mouse": 700, "Headset": 2500}
REGIONS = ["North", "South", "East", "West"]


def rows(n, start):
    for _ in range(n):
        product = random.choice(list(PRODUCTS))
        yield (start + timedelta(days=random.randint(0, 89)), random.choice(REGIONS),
               product, random.randint(1, 10), PRODUCTS[product])


# File 1: clean CSV with standard headers
df1 = pd.DataFrame(rows(120, date(2026, 1, 1)), columns=["Date", "Region", "Product", "Quantity", "Unit Price"])
df1.to_csv(OUT / "branch_north_south.csv", index=False)

# File 2: Excel export with different header names, messy casing and currency text
df2 = pd.DataFrame(rows(120, date(2026, 4, 1)), columns=["Order Date", "Zone", "Item", "Qty", "Rate"])
df2["Zone"] = df2["Zone"].str.lower() + "  "
df2["Rate"] = "₹" + df2["Rate"].map("{:,}".format)
df2.loc[5, "Qty"] = None              # missing value
df2.loc[9, "Order Date"] = "not a date"  # bad date
df2 = pd.concat([df2, df2.iloc[[0, 1]]])  # duplicates
df2.to_excel(OUT / "branch_east_west.xlsx", index=False)
print("Sample data written to", OUT)
