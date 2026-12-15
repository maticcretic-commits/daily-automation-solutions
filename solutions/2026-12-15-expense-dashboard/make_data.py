"""Seeded fictional expense data for ExpensePulse (Apr-Sep 2026, INR)."""
import csv, random, os
random.seed(20261215)
OUT = os.path.join(os.path.dirname(__file__), "data")
os.makedirs(OUT, exist_ok=True)
CATS = {
 "Rent": (85000, 85000), "Salaries": (420000, 460000), "Utilities": (18000, 32000),
 "Travel": (8000, 65000), "Marketing": (15000, 90000), "Software": (6000, 28000),
 "Office Supplies": (3000, 14000), "Logistics": (20000, 75000),
}
DEPTS = ["Operations", "Sales", "Finance", "Admin"]
VENDORS = ["Patna Estates", "BSNL", "IndiGo", "Google Ads", "Microsoft 365",
           "Stationery Hub", "Blue Dart", "Local Cab Co", "AWS", "PrintWorks"]
MONTHS = [(2026, m) for m in range(4, 10)]
rows, budgets = [], []
for y, m in MONTHS:
    mk = f"{y}-{m:02d}"
    for cat, (lo, hi) in CATS.items():
        budgets.append([mk, cat, round((lo + hi) / 2 * 1.05)])
        # split monthly category spend into 2-5 vouchers
        total = random.randint(lo, hi)
        n = random.randint(2, 5)
        cuts = sorted(random.randint(1, total - 1) for _ in range(n - 1)) if n > 1 else []
        parts, prev = [], 0
        for c in cuts + [total]:
            parts.append(c - prev); prev = c
        for p in parts:
            rows.append([f"{y}-{m:02d}-{random.randint(1,28):02d}", cat,
                         random.choice(DEPTS), random.choice(VENDORS), p,
                         random.choice(["Bank", "UPI", "Card", "Cash"])])
rows.sort()
with open(f"{OUT}/expenses.csv", "w", newline="") as f:
    w = csv.writer(f); w.writerow(["date", "category", "department", "vendor", "amount", "mode"]); w.writerows(rows)
with open(f"{OUT}/budgets.csv", "w", newline="") as f:
    w = csv.writer(f); w.writerow(["month", "category", "budget"]); w.writerows(budgets)
print(f"expenses={len(rows)} budgets={len(budgets)} total={sum(r[4] for r in rows)}")
