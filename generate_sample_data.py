"""Generate realistic, deliberately messy branch sales exports for the demo.

Each branch exports data differently, which is exactly the problem clients
bring to a freelancer:
  * Lahore.xlsx    - clean-ish headers, inconsistent product spelling, duplicates, a blank row
  * Karachi.csv    - different column names, dd/mm/yyyy dates, "Rs 1,800" prices, missing qty
  * Islamabad.xlsx - title rows above the header, ISO dates, "N/A" dates, returns (negative qty)
"""
from __future__ import annotations

import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

PRODUCTS = {
    "Wireless Mouse": 1800,
    "Mechanical Keyboard": 7500,
    "USB-C Hub": 4200,
    "27in Monitor": 52000,
    "Laptop Stand": 3500,
    "Webcam HD": 6800,
    "Headphones": 9500,
    "External SSD 1TB": 18500,
}
CUSTOMER_TYPES = ["Retail", "Corporate", "Online"]
START, END = date(2026, 6, 1), date(2026, 11, 25)
OUT = Path(__file__).parent / "sample_data"


def make_orders(n: int, seed: int) -> list[dict]:
    rng = random.Random(seed)
    span = (END - START).days
    orders = []
    for _ in range(n):
        product = rng.choice(list(PRODUCTS))
        orders.append(
            {
                "date": START + timedelta(days=rng.randint(0, span)),
                "product": product,
                "qty": rng.choices([1, 2, 3, 4, 5, 10], [40, 25, 15, 10, 7, 3])[0],
                "price": round(PRODUCTS[product] * rng.uniform(0.95, 1.05)),
                "customer": rng.choice(CUSTOMER_TYPES),
            }
        )
    return sorted(orders, key=lambda o: o["date"])


def lahore(rng: random.Random) -> None:
    rows = make_orders(420, seed=1)
    for r in rng.sample(rows, 25):  # messy spelling of product names
        r["product"] = rng.choice([r["product"].lower(), f"  {r['product']} ", r["product"].upper()])
    rows += [dict(r) for r in rng.sample(rows, 5)]  # duplicate entries
    df = pd.DataFrame(rows).rename(
        columns={"date": "Order Date", "product": "Product", "qty": "Qty", "price": "Unit Price", "customer": "Customer Type"}
    )
    df = df.sample(frac=1, random_state=1).reset_index(drop=True)
    df = pd.concat([df.iloc[:200], pd.DataFrame([{}]), df.iloc[200:]], ignore_index=True)  # blank row
    df.to_excel(OUT / "Lahore.xlsx", index=False)


def karachi(rng: random.Random) -> None:
    rows = make_orders(380, seed=2)
    for r in rows:
        r["date"] = r["date"].strftime("%d/%m/%Y")
        r["price"] = f"Rs {r['price']:,}"
    for r in rng.sample(rows, 3):
        r["qty"] = ""
    rows += [dict(r) for r in rng.sample(rows, 4)]
    df = pd.DataFrame(rows).rename(
        columns={"date": "date", "product": "item", "qty": "quantity", "price": "price (PKR)", "customer": "segment"}
    )
    df.to_csv(OUT / "Karachi.csv", index=False)


def islamabad(rng: random.Random) -> None:
    rows = make_orders(300, seed=3)
    for r in rows:
        r["date"] = r["date"].isoformat()
    for r in rng.sample(rows, 2):
        r["date"] = "N/A"
    for r in rng.sample(rows, 3):
        r["qty"] = -r["qty"]  # returns logged as negative sales
    df = pd.DataFrame(rows).rename(
        columns={"date": "Sale Date", "product": "Product Name", "qty": "Units", "price": "Rate", "customer": "Channel"}
    )
    with pd.ExcelWriter(OUT / "Islamabad.xlsx", engine="openpyxl") as writer:
        df.to_excel(writer, index=False, startrow=2)
        ws = writer.book.active
        ws["A1"] = "Islamabad Branch - Sales Export"
        ws["A2"] = "Exported: 25-11-2026"


def main() -> None:
    OUT.mkdir(exist_ok=True)
    rng = random.Random(42)
    lahore(rng)
    karachi(rng)
    islamabad(rng)
    print(f"Sample files written to {OUT}")


if __name__ == "__main__":
    main()
