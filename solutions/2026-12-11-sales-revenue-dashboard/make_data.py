#!/usr/bin/env python3
"""Generate seeded sales data for RevenuePulse.

Fictional company: Merlion Trading Pte Ltd, Singapore — electronics
wholesale distributor selling to retailers across Singapore and
southern Malaysia, Apr-Sep 2026. All data is invented and deterministic
(seed fixed); nothing here is a real client. Currency is SGD.

Outputs (data/):
  sales.csv         — one row per invoice line: date, invoice, customer,
                      product, category, region, qty, unit_price,
                      discount_pct
  ground_truth.json — independent Python totals the workbook tests check
                      the LibreOffice recalculation against.

Deliberate patterns (so the workbook's trend sheets have something
real to find):
  * July carries one institutional bulk order (300 units of a laptop
    for a school deployment) that should trip the monthly SPIKE flag
    (net > mean + 1 stdev).
  * September is a Mid-Autumn festival month: ~35% more lines than a
    normal month, so September orders beat April orders.
  * Customer concentration: the three biggest retail-chain customers
    take over 40% of revenue (Pareto flag on the Customer sheet).
  * Monthly revenue targets are set around the actuals (factors
    0.95/1.05/1.10/0.90/1.00/0.85) so the attainment column shows a
    realistic mix above and below 100% — targets are illustrative
    management inputs, not computed from the workbook.
"""
import csv
import datetime as dt
import json
import os
import random

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
SEED = 20261211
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
# (min_price SGD, max_price SGD, typical_qty_max, base_discount_cap)
CAT_RULES = {
    "Mobiles": (199, 1499, 6, 0.08),
    "Laptops": (799, 2999, 3, 0.10),
    "Accessories": (5, 99, 20, 0.05),
    "Home Appliances": (29, 1199, 4, 0.10),
    "Audio": (19, 499, 8, 0.10),
}
# B2B retail customers with order weights (the first three dominate).
CUSTOMERS = [
    ("Courts Megastore", 5),
    ("Harvey Norman SG", 5),
    ("Challenger Retail", 4),
    ("Gain City", 3),
    ("Best Denki", 3),
    ("Audio House", 2),
    ("Mustafa Centre", 2),
    ("Sim Lim Traders", 2),
    ("JB Electronics Mart", 2),
    ("KL Gadget World", 1),
    ("Penang Tech Hub", 1),
    ("Tampines Mobile Point", 1),
]
REGIONS = ["Central", "East", "North", "North-East", "West"]
# Rough customer -> home region mapping (retailers trade mostly local).
CUSTOMER_REGION = {
    "Courts Megastore": "Central",
    "Harvey Norman SG": "West",
    "Challenger Retail": "Central",
    "Gain City": "North",
    "Best Denki": "East",
    "Audio House": "Central",
    "Mustafa Centre": "Central",
    "Sim Lim Traders": "Central",
    "JB Electronics Mart": "North",
    "KL Gadget World": "North-East",
    "Penang Tech Hub": "North-East",
    "Tampines Mobile Point": "East",
}


def main():
    rng = random.Random(SEED)
    os.makedirs(DATA, exist_ok=True)
    names = [c for c, _ in CUSTOMERS]
    weights = [w for _, w in CUSTOMERS]
    rows = []
    inv = 2000
    day = START
    while day <= END:
        # ~4 lines on a weekday, ~6 on Sat/Sun; September festival uplift.
        n = 6 if day.weekday() >= 5 else 4
        n += rng.choice([0, 0, 0, 1])
        if day.month == 9:
            n += rng.choice([1, 1, 2])
        for _ in range(n):
            cat = rng.choice(list(CATEGORIES.keys()))
            product = rng.choice(CATEGORIES[cat])
            lo, hi, qmax, dcap = CAT_RULES[cat]
            qty = rng.randint(1, qmax)
            price = rng.randint(lo, hi)
            disc = round(rng.uniform(0.0, dcap), 2)
            customer = rng.choices(names, weights=weights, k=1)[0]
            inv += 1
            rows.append({
                "date": day.isoformat(),
                "invoice": f"INV-{inv}",
                "customer": customer,
                "product": product,
                "category": cat,
                "region": CUSTOMER_REGION[customer],
                "qty": qty,
                "unit_price": price,
                "discount_pct": disc,
            })
        day += dt.timedelta(days=1)
    # July institutional bulk order — the spike the workbook must flag.
    rows.append({
        "date": "2026-07-15",
        "invoice": f"INV-{inv + 1}",
        "customer": "Courts Megastore",
        "product": "ThinkPad E14",
        "category": "Laptops",
        "region": "Central",
        "qty": 300,
        "unit_price": 1299,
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

    def week_start(d):
        return d - dt.timedelta(days=d.weekday())

    months = sorted({r["date"][:7] for r in rows})
    # Monthly revenue targets: round numbers set around the actuals.
    factors = [0.95, 1.05, 1.10, 0.90, 1.00, 0.85]
    monthly = {}
    targets = {}
    for m, f in zip(months, factors):
        sub = [r for r in rows if r["date"][:7] == m]
        mnet = round(sum(net(r) for r in sub), 2)
        tgt = round(mnet * f, -3)
        targets[m] = tgt
        monthly[m] = {
            "orders": len(sub),
            "qty": sum(r["qty"] for r in sub),
            "gross": sum(gross(r) for r in sub),
            "discount": round(sum(disc_amt(r) for r in sub), 2),
            "net": mnet,
            "target": tgt,
            "attainment": round(mnet / tgt, 4) if tgt else 0,
        }
        monthly[m]["aov"] = round(mnet / len(sub), 2)
    daily = {}
    day = START
    while day <= END:
        sub = [r for r in rows if r["date"] == day.isoformat()]
        daily[day.isoformat()] = {
            "orders": len(sub),
            "qty": sum(r["qty"] for r in sub),
            "net": round(sum(net(r) for r in sub), 2),
        }
        day += dt.timedelta(days=1)
    weekly = {}
    for r in rows:
        ws = week_start(dt.date.fromisoformat(r["date"])).isoformat()
        weekly.setdefault(ws, {"orders": 0, "qty": 0, "net": 0.0})
        weekly[ws]["orders"] += 1
        weekly[ws]["qty"] += r["qty"]
        weekly[ws]["net"] = round(weekly[ws]["net"] + net(r), 2)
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
    customers = {}
    for name in names:
        sub = [r for r in rows if r["customer"] == name]
        customers[name] = {
            "orders": len(sub),
            "net": round(sum(net(r) for r in sub), 2),
        }
    total_net = round(sum(net(r) for r in rows), 2)
    customers_sorted = sorted(customers, key=lambda n: -customers[n]["net"])
    top3_share = round(sum(customers[n]["net"] for n in customers_sorted[:3])
                       / total_net, 4)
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
        "targets": targets,
        "daily": daily,
        "weekly": weekly,
        "category": category,
        "region": region,
        "customers": customers,
        "customers_sorted": customers_sorted,
        "top3_share": top3_share,
        "top_customer": customers_sorted[0],
        "products": products,
        "top10": [{"product": p, "category": v["category"],
                   "orders": v["orders"], "net": v["net"]}
                  for p, v in top10],
        "best_month": max(monthly, key=lambda m: monthly[m]["net"]),
        "top_category": max(category, key=lambda c: category[c]["net"]),
        "top_region": max(region, key=lambda r: region[r]["net"]),
        "spike_threshold": round(spike_threshold, 2),
        "spike_months": spikes,
        "months": months,
        "week_starts": sorted(weekly),
        "focus_month": "2026-09",
        "focus_region": "Central",
    }
    gt["focus_month_net"] = monthly["2026-09"]["net"]
    gt["focus_region_net"] = region["Central"]["net"]
    gt["focus_month_attainment"] = monthly["2026-09"]["attainment"]
    with open(os.path.join(DATA, "ground_truth.json"), "w") as f:
        json.dump(gt, f, indent=2)
    print(f"rows={len(rows)} total_net=S${total_net:,.2f} "
          f"spikes={spikes} best_month={gt['best_month']} "
          f"top3_share={top3_share:.1%} sep_orders={monthly['2026-09']['orders']} "
          f"apr_orders={monthly['2026-04']['orders']}")


if __name__ == "__main__":
    main()
