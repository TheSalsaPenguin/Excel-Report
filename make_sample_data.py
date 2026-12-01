"""Generate 5 messy sales exports, like the ones small shops get from their till, webshop and staff."""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

random.seed(42)
OUT = Path(__file__).parent / "input"
OUT.mkdir(exist_ok=True)

PRODUCTS = {"Coffee beans 1kg": 189.0, "Espresso cup": 59.0, "Milk frother": 349.0,
            "Filter papers": 29.0, "Gift card": 200.0, "Grinder": 899.0}

# Every source names its columns differently and formats dates its own way.
SOURCES = [
    ("till_store_north.csv", ["Date", "Product", "Qty", "Unit price"], "%Y-%m-%d", ","),
    ("till_store_south.csv", ["date", "item", "quantity", "price"], "%d/%m/%Y", ";"),
    ("webshop_export.csv", ["Order date", "Product name", "Amount", "Price (DKK)"], "%d-%m-%Y", ","),
    ("market_stall.csv", ["DATE", "PRODUCT", "QTY", "PRICE"], "%d.%m.%Y", ","),
    ("staff_manual_entries.csv", ["Dato", "Vare", "Antal", "Pris"], "%Y/%m/%d", ";"),
]

start = date(2026, 11, 2)
for filename, headers, date_fmt, sep in SOURCES:
    rows = []
    for _ in range(random.randint(25, 40)):
        product = random.choice(list(PRODUCTS))
        d = start + timedelta(days=random.randint(0, 27))
        name = product
        if random.random() < 0.2:  # typos and casing that people type by hand
            name = random.choice([product.lower(), product.upper(), " " + product + " "])
        price = PRODUCTS[product]
        price_str = f"{price:.2f}"
        if sep == ";":  # European decimal comma
            price_str = price_str.replace(".", ",")
        rows.append([d.strftime(date_fmt), name, random.randint(1, 5), price_str])
    rows += random.sample(rows, 3)  # duplicate rows from double exports
    rows.append(["", "", "", ""])    # blank trailing line
    with open(OUT / filename, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f, delimiter=sep)
        writer.writerow(headers)
        writer.writerows(rows)
    print(f"wrote {filename} ({len(rows)} rows)")
