"""
Generates the source data files that the pipeline reads. Three CSVs:
sales transactions, expense records, and headcount by department.
Sized to look like a real mid-market company month-end close.
"""

import random
import csv
from datetime import date, timedelta
from pathlib import Path

random.seed(99)
DATA = Path(__file__).parent / "data"
DATA.mkdir(exist_ok=True)

DEPTS     = ["Sales", "Marketing", "Engineering", "Operations", "Finance", "HR"]
REGIONS   = ["North America", "EMEA", "APAC"]
PRODUCTS  = ["Pro Licence", "Enterprise Licence", "Support Pack", "Training", "Consulting"]
EXP_CATS  = ["Salaries", "Software", "Travel", "Marketing Spend", "Office", "Legal"]
MONTHS    = [date(2024, m, 1) for m in range(1, 13)]


def make_sales():
    rows = []
    sid = 1
    for month in MONTHS:
        for dept in DEPTS[:2]:   # only Sales and Marketing generate revenue
            for _ in range(random.randint(15, 30)):
                product = random.choice(PRODUCTS)
                base = {"Pro Licence": 800, "Enterprise Licence": 4500,
                        "Support Pack": 300, "Training": 600, "Consulting": 2200}[product]
                amount = round(base * random.uniform(0.85, 1.20), 2)
                rows.append({
                    "sale_id": f"S{sid:05d}",
                    "date": month.isoformat(),
                    "department": dept,
                    "region": random.choice(REGIONS),
                    "product": product,
                    "amount": amount,
                    "rep": f"Rep_{random.randint(1, 12):02d}",
                })
                sid += 1
    return rows


def make_expenses():
    rows = []
    eid = 1
    for month in MONTHS:
        for dept in DEPTS:
            for cat in EXP_CATS:
                base = {"Salaries": 45000, "Software": 3000, "Travel": 2500,
                        "Marketing Spend": 8000, "Office": 1500, "Legal": 2000}[cat]
                # scale by dept size
                scale = {"Sales": 1.4, "Engineering": 1.6, "Marketing": 1.1,
                         "Operations": 0.9, "Finance": 0.7, "HR": 0.6}[dept]
                amount = round(base * scale * random.uniform(0.88, 1.12), 2)
                rows.append({
                    "expense_id": f"E{eid:05d}",
                    "date": month.isoformat(),
                    "department": dept,
                    "category": cat,
                    "amount": amount,
                    "approved": "Yes",
                })
                eid += 1
    return rows


def make_headcount():
    rows = []
    base_hc = {"Sales": 28, "Marketing": 14, "Engineering": 42,
               "Operations": 18, "Finance": 9, "HR": 7}
    for month in MONTHS:
        for dept, base in base_hc.items():
            # slight headcount growth through the year
            hc = base + int((month.month - 1) * 0.3)
            rows.append({
                "date": month.isoformat(),
                "department": dept,
                "headcount": hc,
                "avg_salary": round(random.uniform(85000, 140000), 0),
            })
    return rows


def write(rows, name):
    path = DATA / name
    with open(path, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=rows[0].keys())
        w.writeheader()
        w.writerows(rows)
    print(f"  {name}: {len(rows):,} rows")


def run():
    print("generating source data...")
    write(make_sales(),    "sales.csv")
    write(make_expenses(), "expenses.csv")
    write(make_headcount(),"headcount.csv")
    print("done")


if __name__ == "__main__":
    run()
