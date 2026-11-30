"""Create realistic, deliberately messy order exports from 3 sales channels.

Each channel exports in its own format (column names, date style, price text,
city spelling, status words), and known problems are injected so the report's
"Data Issues" sheet can be checked against `data/injected_issues.json`.
"""
import json
import random
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd

random.seed(42)
OUT = Path(__file__).parent / "data"
OUT.mkdir(exist_ok=True)

CATALOG = {  # product -> price in PKR
    "Wireless Mouse": 1800, "Mechanical Keyboard": 7500, "USB-C Hub": 4200,
    "Laptop Stand": 3200, "Bluetooth Earbuds": 5500, "Phone Charger 25W": 2100,
    "Webcam 1080p": 6800, "Power Bank 20000mAh": 4900,
}
CITIES = ["Lahore", "Karachi", "Islamabad", "Rawalpindi", "Faisalabad", "Multan"]
CITY_ALIASES = {"Lahore": ["lahore", "LHR", "Lahore "], "Karachi": ["KHI", "karachi"],
                "Islamabad": ["ISB", "islamabad"], "Rawalpindi": ["RWP", "Pindi"]}
START, DAYS = date(2026, 7, 1), 123  # Jul - Oct 2026


def messy_product(name):
    return random.choice([name, name.upper(), name.lower(), f"  {name} ", name.replace(" ", "-")])


def messy_city(city):
    if city in CITY_ALIASES and random.random() < 0.4:
        return random.choice(CITY_ALIASES[city])
    return city


def base_orders(n, prefix, start_no):
    rows = []
    for i in range(n):
        product = random.choice(list(CATALOG))
        rows.append(dict(
            order_id=f"{prefix}{start_no + i}",
            date=START + timedelta(days=random.randrange(DAYS)),
            time=f"{random.randint(8, 23):02d}:{random.randint(0, 59):02d}",
            product=product, qty=random.choices([1, 2, 3, 4], [60, 25, 10, 5])[0],
            price=CATALOG[product], city=random.choice(CITIES),
            status=random.choices(["ok", "cancelled", "returned"], [88, 8, 4])[0],
        ))
    return rows


injected = {}

# ---------- Shopify (CSV) ----------
STATUS = {"ok": "paid", "cancelled": "voided", "returned": "refunded"}
shop = [{
    "Name": f"#{o['order_id']}",
    "Created at": f"{o['date']:%Y-%m-%d} {o['time']}:00 +0500",
    "Lineitem name": messy_product(o["product"]),
    "Lineitem quantity": o["qty"], "Lineitem price": o["price"],
    "Shipping City": messy_city(o["city"]), "Financial Status": STATUS[o["status"]],
} for o in base_orders(420, "", 1001)]
shop[10]["Lineitem quantity"] = None                     # missing qty
shop[55]["Created at"] = "not available"                 # bad date
shop[90]["Lineitem quantity"] = -1                       # negative qty
shop += [dict(shop[i]) for i in (3, 77, 150)]            # 3 exact duplicates
shop.insert(200, {k: None for k in shop[0]})             # blank row
pd.DataFrame(shop).astype({"Lineitem quantity": "Int64", "Lineitem price": "Int64"}).to_csv(OUT / "shopify_orders.csv", index=False)
injected["shopify_orders.csv"] = {"duplicate": 3, "blank": 1, "missing_qty": 1,
                                  "bad_date": 1, "bad_qty": 1, "bad_price": 0,
                                  "unknown_product": 0}

# ---------- Daraz (Excel) ----------
STATUS = {"ok": "Delivered", "cancelled": "Canceled", "returned": "Returned"}
daraz = [{
    "Order Number": o["order_id"], "Order Date": f"{o['date']:%d %b %Y}",
    "Item Name": messy_product(o["product"]), "Qty": o["qty"],
    "Unit Price": f"Rs. {o['price']:,}", "City": messy_city(o["city"]),
    "Status": STATUS[o["status"]],
} for o in base_orders(380, "DZ-", 50001)]
daraz[20]["Unit Price"] = "Rs. -"                        # bad price
daraz[140]["Item Name"] = "Gaming Chair"                 # not in catalogue
daraz[141]["Item Name"] = ""                             # missing product
daraz[300]["Qty"] = 0                                    # zero qty
daraz += [dict(daraz[i]) for i in (5, 60)]               # 2 duplicates
daraz.insert(100, {k: None for k in daraz[0]})           # blank rows
daraz.insert(250, {k: None for k in daraz[0]})
pd.DataFrame(daraz).to_excel(OUT / "daraz_orders.xlsx", index=False)
injected["daraz_orders.xlsx"] = {"duplicate": 2, "blank": 2, "missing_qty": 0,
                                 "bad_date": 0, "bad_qty": 1, "bad_price": 1,
                                 "unknown_product": 2}

# ---------- WooCommerce (CSV) ----------
STATUS = {"ok": "completed", "cancelled": "cancelled", "returned": "refunded"}
woo = [{
    "order_id": o["order_id"], "date": f"{o['date']:%d/%m/%Y}",
    "product": messy_product(o["product"]), "quantity": o["qty"],
    "price": f"PKR {o['price']:.2f}", "billing_city": messy_city(o["city"]),
    "status": STATUS[o["status"]],
} for o in base_orders(300, "WC", 7001)]
woo[12]["date"] = "31/02/2026"                           # impossible date
woo[13]["date"] = ""                                     # missing date
woo[40]["quantity"] = "two"                              # text qty
woo[200]["price"] = ""                                   # missing price
woo += [dict(woo[i]) for i in (8, 99, 180, 181)]         # 4 duplicates
pd.DataFrame(woo).to_csv(OUT / "woocommerce_orders.csv", index=False)
injected["woocommerce_orders.csv"] = {"duplicate": 4, "blank": 0, "missing_qty": 0,
                                      "bad_date": 2, "bad_qty": 1, "bad_price": 1,
                                      "unknown_product": 0}

(OUT / "injected_issues.json").write_text(json.dumps(injected, indent=2))
print("wrote", *sorted(p.name for p in OUT.iterdir()))
