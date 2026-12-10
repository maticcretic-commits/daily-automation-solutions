#!/usr/bin/env python3
"""Generate seeded sales data for SalesPatternForge.

Fictional company: Agarwal Electronics, Patna — electronics retail and
wholesale, Apr-Sep 2026. All data is invented and deterministic (seed
fixed); nothing here is a real client.

Outputs (data/):
  sales.csv         — one row per invoice line: date, invoice, product,
                      category, region, salesperson, qty, unit_price,
                      discount_pct
  ground_truth.json — independent Python totals the workbook tests check
                      the LibreOffice recalculation against.

Deliberate patterns (so the workbook's pattern sheets have something
real to find):
  * June carries one institutional bulk order (200 units of a laptop)
    that should trip the monthly SPIKE flag (net > mean + 1 stdev).
  * September is a clearance month for Audio: discount_pct drawn
    higher (10-25%) than the usual 0-10%.
  * Weekends (Sat/Sun) run ~40% more lines than weekdays.
"""
import csv
import datetime as dt
import json
import os
import random

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
SEED = 20261210
START = dt.date(2026, 4, 1)
END = dt.date(2026, 9, 30)

CATEGORIES = {
    "Mobiles": ["Galaxy A55", "Pixel 8a", "Redmi Note 13", "iPhone 13",
                "OnePlus Nord 4", "Vivo V40", "Oppo Reno 12", "Realme 12 Pro"],
    "Laptops": ["ThinkPad E14", "MacBook Air M3", "HP Pavilion 15",
                "Dell Inspiron 15", "ASUS Vivobook 16", "Lenovo IdeaPad 5"],
    "Accessories": ["USB-C Cable 1m", "65W GaN Charger", "Wireless Mouse",
                    "Laptop Sleeve 15in", "Bluetooth Earbuds", "HDMI Cable 2m",
                    "Power Bank 20000mAh", "Keyboard Combo"],
    "Home Appliances": ["Ceiling Fan 1200mm", "Mixer Grinder 750W",
                        "Electric Kettle 1.5L", "LED TV 43in", "Air Cooler 90L",
                        "Induction Cooktop"],
    "Audio": ["Soundbar 2.1", "Bluetooth Speaker", "Wired Headphones",
              "Home Theatre 5.1", "Party Speaker", "Soundbar 5.1"],
}
# (min_price, max_price, typical_qty_max, base_discount_cap)
CAT_RULES = {
    "Mobiles": (8999, 69999, 4, 0.08),
    "Laptops": (32999, 119999, 2, 0.10),
    "Accessories": (199, 2999, 12, 0.05),
    "Home Appliances": (1499, 54999, 3, 0.10),
    "Audio": (999, 24999, 5, 0.10),
}
REGIONS = ["Patna", "Gaya", "Muzaffarpur", "Bhagalpur"]
SALESPEOPLE = ["Ravi Verma", "Anita Singh", "Mohd. Imran", "Pooja Kumari",
               "Sanjay Gupta", "Neha Sharma"]


def main():
    rng = random.Random(SEED)
    os.makedirs(DATA, exist_ok=True)
    rows = []
    inv = 1000
    day = START
    while day <= END:
        # ~4 lines on a weekday, ~6 on Sat/Sun (weekend pattern)
        n = 6 if day.weekday() >= 5 else 4
        n += rng.choice([0, 0, 0, 1])
        for _ in range(n):
            cat = rng.choice(list(CATEGORIES.keys()))
            product = rng.choice(CATEGORIES[cat])
            lo, hi, qmax, dcap = CAT_RULES[cat]
            qty = rng.randint(1, qmax)
            price = rng.randint(lo, hi)
            # September Audio clearance: higher discounts
            if cat == "Audio" and day.month == 9:
                disc = round(rng.uniform(0.10, 0.25), 2)
            else:
                disc = round(rng.uniform(0.0, dcap), 2)
            inv += 1
            rows.append({
                "date": day.isoformat(),
                "invoice": f"INV-{inv}",
                "product": product,
                "category": cat,
                "region": rng.choice(REGIONS),
                "salesperson": rng.choice(SALESPEOPLE),
                "qty": qty,
                "unit_price": price,
                "discount_pct": disc,
            })
        day += dt.timedelta(days=1)
    # June institutional bulk order — the spike the workbook must flag.
    rows.append({
        "date": "2026-06-18",
        "invoice": f"INV-{inv + 1}",
        "product": "ThinkPad E14",
        "category": "Laptops",
        "region": "Patna",
        "salesperson": "Ravi Verma",
        "qty": 200,
        "unit_price": 54999,
        "discount_pct": 0.05,
    })

    with open(os.path.join(DATA, "sales.csv"), "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)

    # ---- independent ground truth (recomputed from the rows) ----
    def gross(r):
        return r["qty"] * r["unit_price"]

    def disc_amt(r):
        return gross(r) * r["discount_pct"]

    def net(r):
        return gross(r) - disc_amt(r)

    months = sorted({r["date"][:7] for r in rows})
    monthly = {}
    for m in months:
        sub = [r for r in rows if r["date"][:7] == m]
        monthly[m] = {
            "orders": len(sub),
            "qty": sum(r["qty"] for r in sub),
            "gross": sum(gross(r) for r in sub),
            "discount": round(sum(disc_amt(r) for r in sub), 2),
            "net": round(sum(net(r) for r in sub), 2),
        }
        monthly[m]["aov"] = round(monthly[m]["net"] / monthly[m]["orders"], 2)
    category = {}
    for c in CATEGORIES:
        sub = [r for r in rows if r["category"] == c]
        category[c] = {
            "orders": len(sub),
            "qty": sum(r["qty"] for r in sub),
            "gross": sum(gross(r) for r in sub),
            "discount": round(sum(disc_amt(r) for r in sub), 2),
            "net": round(sum(net(r) for r in sub), 2),
        }
    region = {}
    for reg in REGIONS:
        sub = [r for r in rows if r["region"] == reg]
        region[reg] = {
            "orders": len(sub),
            "net": round(sum(net(r) for r in sub), 2),
        }
    weekday_names = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
    weekday = {}
    for i, name in enumerate(weekday_names):
        sub = [r for r in rows
               if dt.date.fromisoformat(r["date"]).weekday() == i]
        weekday[name] = {
            "orders": len(sub),
            "net": round(sum(net(r) for r in sub), 2),
        }
    buckets = {"No discount": [], "1-5%": [], "6-10%": [], ">10%": []}
    for r in rows:
        d = r["discount_pct"]
        if d == 0:
            buckets["No discount"].append(r)
        elif d <= 0.05:
            buckets["1-5%"].append(r)
        elif d <= 0.10:
            buckets["6-10%"].append(r)
        else:
            buckets[">10%"].append(r)
    discount = {}
    for b, sub in buckets.items():
        discount[b] = {
            "orders": len(sub),
            "gross": sum(gross(r) for r in sub),
            "discount": round(sum(disc_amt(r) for r in sub), 2),
            "net": round(sum(net(r) for r in sub), 2),
        }
    products = {}
    for r in rows:
        p = products.setdefault(r["product"],
                                {"category": r["category"], "orders": 0,
                                 "net": 0.0})
        p["orders"] += 1
        p["net"] = round(p["net"] + net(r), 2)
    top10 = sorted(products.items(), key=lambda kv: -kv[1]["net"])[:10]
    net_values = [monthly[m]["net"] for m in months]
    mean_net = sum(net_values) / len(net_values)
    var = sum((v - mean_net) ** 2 for v in net_values) / len(net_values)
    spike_threshold = mean_net + var ** 0.5
    spikes = [m for m in months if monthly[m]["net"] > spike_threshold]
    total_net = round(sum(net(r) for r in rows), 2)
    total_gross = sum(gross(r) for r in rows)
    total_disc = round(sum(disc_amt(r) for r in rows), 2)
    gt = {
        "rows": len(rows),
        "total_gross": total_gross,
        "total_discount": total_disc,
        "total_net": total_net,
        "total_orders": len(rows),
        "total_qty": sum(r["qty"] for r in rows),
        "aov": round(total_net / len(rows), 2),
        "discount_rate": round(total_disc / total_gross, 4),
        "monthly": monthly,
        "category": category,
        "region": region,
        "weekday": weekday,
        "discount": discount,
        "products": products,
        "top10": [{"product": p, "category": v["category"],
                   "orders": v["orders"], "net": v["net"]}
                  for p, v in top10],
        "best_month": max(monthly, key=lambda m: monthly[m]["net"]),
        "top_category": max(category, key=lambda c: category[c]["net"]),
        "spike_threshold": round(spike_threshold, 2),
        "spike_months": spikes,
        "months": months,
    }
    with open(os.path.join(DATA, "ground_truth.json"), "w") as f:
        json.dump(gt, f, indent=2)
    print(f"rows={len(rows)} total_net={total_net} "
          f"spikes={spikes} best_month={gt['best_month']}")


if __name__ == "__main__":
    main()
