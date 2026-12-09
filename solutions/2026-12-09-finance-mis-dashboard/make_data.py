#!/usr/bin/env python3
"""Generate seeded daily-dump data for FinanceMISForge.

Fictional company: Khandelwal Trading Co., Patna — FMCG wholesaler with
three branches (Patna HQ, Muzaffarpur, Gaya), Apr–Sep 2026. All data is
invented and deterministic (seed fixed); nothing here is a real client.

Outputs (data/):
  daily_sales.csv       — one row per invoice: date, branch, category,
                          invoice, customer, amount, cost, status, due_date
  daily_expenses.csv    — one row per expense: date, branch, category, amount
  daily_collections.csv — one row per receipt: date, branch, invoice,
                          customer, amount
  ground_truth.json     — independent Python totals the workbook tests check
                          the LibreOffice recalculation against.

Payment model (so the workbook's live formulas tie out exactly):
  Paid    -> full amount collected, 5-25 days after the invoice, capped
             at 2026-09-30.
  Partial -> exactly half collected, 10-20 days after, capped 2026-09-30.
  Unpaid  -> nothing collected.
"""
import csv
import datetime as dt
import json
import os
import random

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
SEED = 20261209
AS_OF = dt.date(2026, 9, 30)
START = dt.date(2026, 4, 1)
END = dt.date(2026, 9, 30)

BRANCHES = ["Gaya", "Muzaffarpur", "Patna"]
CATEGORIES = {
    "FMCG": (8000, 60000, 0.78),
    "Electronics": (15000, 120000, 0.82),
    "Stationery": (3000, 25000, 0.72),
    "Hardware": (10000, 90000, 0.80),
}
CUSTOMERS = [
    "Sharma Traders", "Verma Stores", "Gupta & Sons", "Kumari Mart",
    "Singh General Store", "Jha Enterprises", "Mishra Traders",
    "Yadav Retail", "Pandey Suppliers", "Choudhary Stores",
    "Das & Co", "Roy Brothers", "Sinha Mart", "Tiwari Traders",
    "Lal General Store",
]
EXPENSE_CATS = {
    "Rent": (12000, 18000),
    "Salaries": (45000, 95000),
    "Transport": (4000, 22000),
    "Utilities": (2500, 9000),
    "Misc": (1000, 8000),
}
MONTHS = ["2026-04", "2026-05", "2026-06",
          "2026-07", "2026-08", "2026-09"]


def daterange(start, end):
    d = start
    while d <= end:
        yield d
        d += dt.timedelta(days=1)


def main():
    rng = random.Random(SEED)
    sales, expenses, collections = [], [], []
    inv_seq = 1000

    for day in daterange(START, END):
        # Sales: 1-3 invoices per branch per day (Sundays quieter).
        for branch in BRANCHES:
            n = rng.randint(0, 2) if day.weekday() == 6 else rng.randint(1, 3)
            for _ in range(n):
                cat = rng.choice(list(CATEGORIES))
                lo, hi, cost_ratio = CATEGORIES[cat]
                amount = round(rng.uniform(lo, hi), 2)
                cost = round(amount * rng.uniform(cost_ratio - 0.04,
                                                  cost_ratio + 0.04), 2)
                inv_seq += 1
                inv = f"INV-{inv_seq}"
                customer = rng.choice(CUSTOMERS)
                status = rng.choices(["Paid", "Partial", "Unpaid"],
                                     weights=[70, 15, 15])[0]
                due = day + dt.timedelta(days=30)
                sales.append({
                    "date": day.isoformat(), "branch": branch,
                    "category": cat, "invoice": inv, "customer": customer,
                    "amount": amount, "cost": cost, "status": status,
                    "due_date": due.isoformat(),
                })
                if status == "Paid":
                    cdate = min(day + dt.timedelta(days=rng.randint(5, 25)),
                                AS_OF)
                    collections.append({
                        "date": cdate.isoformat(), "branch": branch,
                        "invoice": inv, "customer": customer,
                        "amount": amount,
                    })
                elif status == "Partial":
                    cdate = min(day + dt.timedelta(days=rng.randint(10, 20)),
                                AS_OF)
                    collections.append({
                        "date": cdate.isoformat(), "branch": branch,
                        "invoice": inv, "customer": customer,
                        "amount": round(amount / 2, 2),
                    })
        # Expenses: a few rows per branch per week.
        if day.weekday() in (0, 3):
            for branch in BRANCHES:
                cat = rng.choice(list(EXPENSE_CATS))
                lo, hi = EXPENSE_CATS[cat]
                expenses.append({
                    "date": day.isoformat(), "branch": branch,
                    "category": cat,
                    "amount": round(rng.uniform(lo, hi), 2),
                })

    sales.sort(key=lambda r: (r["date"], r["branch"], r["invoice"]))
    expenses.sort(key=lambda r: (r["date"], r["branch"]))
    collections.sort(key=lambda r: (r["date"], r["branch"], r["invoice"]))

    with open(os.path.join(DATA, "daily_sales.csv"), "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(sales[0].keys()))
        w.writeheader()
        w.writerows(sales)
    with open(os.path.join(DATA, "daily_expenses.csv"), "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(expenses[0].keys()))
        w.writeheader()
        w.writerows(expenses)
    with open(os.path.join(DATA, "daily_collections.csv"), "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(collections[0].keys()))
        w.writeheader()
        w.writerows(collections)

    # ---- independent ground truth (same rules the workbook must reproduce)
    collected = {}
    for c in collections:
        collected[c["invoice"]] = collected.get(c["invoice"], 0) + c["amount"]

    def month_of(d):
        return d[:7]

    gt = {"rows": {"sales": len(sales), "expenses": len(expenses),
                   "collections": len(collections)},
          "as_of": AS_OF.isoformat(), "focus_month": "2026-09",
          "months": [], "branches": [], "ageing": {}, "cashflow": []}
    total_sales = sum(s["amount"] for s in sales)
    total_cogs = sum(s["cost"] for s in sales)
    total_exp = sum(e["amount"] for e in expenses)
    total_coll = sum(c["amount"] for c in collections)
    gt["totals"] = {
        "sales": round(total_sales, 2), "cogs": round(total_cogs, 2),
        "gross_profit": round(total_sales - total_cogs, 2),
        "expenses": round(total_exp, 2), "collections": round(total_coll, 2),
        "net_profit": round(total_sales - total_cogs - total_exp, 2),
        "outstanding": round(sum(s["amount"] - collected.get(s["invoice"], 0)
                                 for s in sales), 2),
        "collection_efficiency": round(total_coll / total_sales, 4),
    }

    for m in MONTHS:
        ms = [s for s in sales if month_of(s["date"]) == m]
        me = [e for e in expenses if month_of(e["date"]) == m]
        mc = [c for c in collections if month_of(c["date"]) == m]
        s_sum = sum(s["amount"] for s in ms)
        c_sum = sum(s["cost"] for s in ms)
        e_sum = sum(e["amount"] for e in me)
        gt["months"].append({
            "month": m, "sales": round(s_sum, 2), "cogs": round(c_sum, 2),
            "gross_profit": round(s_sum - c_sum, 2),
            "expenses": round(e_sum, 2),
            "collections": round(sum(c["amount"] for c in mc), 2),
            "net_profit": round(s_sum - c_sum - e_sum, 2),
        })

    for b in sorted(BRANCHES):
        bs = [s for s in sales if s["branch"] == b]
        be = [e for e in expenses if e["branch"] == b]
        bc = [c for c in collections if c["branch"] == b]
        s_sum = sum(s["amount"] for s in bs)
        c_sum = sum(s["cost"] for s in bs)
        e_sum = sum(e["amount"] for e in be)
        gt["branches"].append({
            "branch": b, "sales": round(s_sum, 2), "cogs": round(c_sum, 2),
            "gross_profit": round(s_sum - c_sum, 2),
            "expenses": round(e_sum, 2),
            "net_profit": round(s_sum - c_sum - e_sum, 2),
            "collections": round(sum(c["amount"] for c in bc), 2),
            "collection_efficiency": round(
                sum(c["amount"] for c in bc) / s_sum, 4) if s_sum else 0,
        })
    gt["best_branch"] = max(gt["branches"],
                            key=lambda x: x["net_profit"])["branch"]

    buckets = {"Current": 0.0, "1-30": 0.0, "31-60": 0.0,
               "61-90": 0.0, "90+": 0.0, "Settled": 0.0}
    counts = {k: 0 for k in buckets}
    for s in sales:
        out = round(s["amount"] - collected.get(s["invoice"], 0), 2)
        if s["status"] == "Paid":
            bucket = "Settled"
        else:
            due = dt.date.fromisoformat(s["due_date"])
            overdue = max(0, (AS_OF - due).days)
            if overdue == 0:
                bucket = "Current"
            elif overdue <= 30:
                bucket = "1-30"
            elif overdue <= 60:
                bucket = "31-60"
            elif overdue <= 90:
                bucket = "61-90"
            else:
                bucket = "90+"
        buckets[bucket] = round(buckets[bucket] + out, 2)
        counts[bucket] += 1
    gt["ageing"] = {"outstanding": buckets, "counts": counts,
                    "overdue_90plus": buckets["90+"]}

    cum = 0.0
    for m in gt["months"]:
        net = round(m["collections"] - m["expenses"], 2)
        cum = round(cum + net, 2)
        gt["cashflow"].append({
            "month": m["month"], "cash_in": m["collections"],
            "cash_out": m["expenses"], "net_cash": net, "cumulative": cum,
        })

    fm = next(m for m in gt["months"] if m["month"] == gt["focus_month"])
    gt["focus_month_kpis"] = {
        "sales": fm["sales"], "gross_profit": fm["gross_profit"],
        "net_profit": fm["net_profit"],
        "collection_efficiency": round(fm["collections"] / fm["sales"], 4),
    }

    with open(os.path.join(DATA, "ground_truth.json"), "w") as f:
        json.dump(gt, f, indent=2)
    print(f"sales={len(sales)} expenses={len(expenses)} "
          f"collections={len(collections)}")
    print(f"total sales ₹{total_sales:,.2f} | net ₹"
          f"{gt['totals']['net_profit']:,.2f} | outstanding ₹"
          f"{gt['totals']['outstanding']:,.2f}")


if __name__ == "__main__":
    main()
