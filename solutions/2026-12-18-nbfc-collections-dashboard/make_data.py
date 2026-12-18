#!/usr/bin/env python3
"""Generate a fictional NBFC loan book (seeded) + ground truth.

240 accounts across 5 branches / 5 products / 8 collection agents.
All borrower names are invented account codes; no real customer data.
As-of date: 2026-12-18.
"""
import csv, json, random
from datetime import date, timedelta
from pathlib import Path

HERE = Path(__file__).parent
AS_OF = date(2026, 12, 18)
BRANCHES = ["Patna", "Gaya", "Muzaffarpur", "Bhagalpur", "Darbhanga"]
PRODUCTS = ["Micro-enterprise", "Two-wheeler", "Home improvement",
            "Personal", "Agri-allied"]
AGENTS = [f"Agent-{i:02d}" for i in range(1, 9)]
BUCKETS = ["Current", "1-30", "31-60", "61-90", "90+"]


def bucket(dpd):
    if dpd == 0: return "Current"
    if dpd <= 30: return "1-30"
    if dpd <= 60: return "31-60"
    if dpd <= 90: return "61-90"
    return "90+"


def main():
    rng = random.Random(20261218)
    rows = []
    for i in range(1, 241):
        branch = BRANCHES[i % 5]
        product = PRODUCTS[rng.randrange(5)]
        agent = AGENTS[rng.randrange(8)]
        outstanding = round(rng.uniform(18000, 850000), 0)
        emi = round(outstanding / rng.choice([12, 18, 24, 36]), 0)
        # DPD profile: ~62% current, rest spread to deep delinquency
        u = rng.random()
        if u < 0.62:
            dpd, overdue = 0, 0.0
        else:
            dpd = rng.choice([rng.randint(1, 30), rng.randint(31, 60),
                              rng.randint(61, 90), rng.randint(91, 240)])
            missed = max(1, round(dpd / 30))
            overdue = round(min(outstanding, emi * missed * rng.uniform(0.85, 1.1)), 0)
        due = AS_OF - timedelta(days=dpd) if dpd else AS_OF + timedelta(days=rng.randint(1, 28))
        last_pay = AS_OF - timedelta(days=dpd + rng.randint(0, 25)) if dpd else AS_OF - timedelta(days=rng.randint(1, 30))
        # Promise-to-pay on ~55% of delinquent accounts; some already broken
        ptp = ""
        if dpd and rng.random() < 0.55:
            ptp = (AS_OF + timedelta(days=rng.randint(-20, 14))).isoformat()
        rows.append({
            "account": f"LN-{i:04d}", "branch": branch, "product": product,
            "agent": agent, "outstanding": outstanding, "emi": emi,
            "overdue": overdue, "oldest_due": due.isoformat(),
            "last_payment": last_pay.isoformat(), "ptp_date": ptp,
            "_dpd": dpd,
        })
    (HERE / "data").mkdir(exist_ok=True)
    with open(HERE / "data" / "loans.csv", "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=[k for k in rows[0] if not k.startswith("_")])
        w.writeheader()
        for r in rows:
            w.writerow({k: v for k, v in r.items() if not k.startswith("_")})

    gt = {
        "accounts": len(rows),
        "outstanding": sum(r["outstanding"] for r in rows),
        "overdue": sum(r["overdue"] for r in rows),
        "delinquent": sum(1 for r in rows if r["_dpd"] > 0),
        "npa_accounts": sum(1 for r in rows if r["_dpd"] > 90),
        "npa_outstanding": sum(r["outstanding"] for r in rows if r["_dpd"] > 90),
        "broken_ptp": sum(1 for r in rows if r["ptp_date"]
                          and date.fromisoformat(r["ptp_date"]) < AS_OF and r["overdue"] > 0),
        "buckets": {b: {"accounts": sum(1 for r in rows if bucket(r["_dpd"]) == b),
                        "outstanding": sum(r["outstanding"] for r in rows if bucket(r["_dpd"]) == b),
                        "overdue": sum(r["overdue"] for r in rows if bucket(r["_dpd"]) == b)}
                    for b in BUCKETS},
    }
    gt["par30_outstanding"] = sum(r["outstanding"] for r in rows if r["_dpd"] > 30)
    gt["par30_pct"] = gt["par30_outstanding"] / gt["outstanding"]
    gt["gnpa_pct"] = gt["npa_outstanding"] / gt["outstanding"]
    (HERE / "data" / "ground_truth.json").write_text(json.dumps(gt, indent=1))
    print(f"{gt['accounts']} accounts, outstanding Rs {gt['outstanding']:,.0f}, "
          f"overdue Rs {gt['overdue']:,.0f}, delinquent {gt['delinquent']}, "
          f"NPA {gt['npa_accounts']} (GNPA {gt['gnpa_pct']:.1%}), "
          f"PAR30 {gt['par30_pct']:.1%}, broken PTP {gt['broken_ptp']}")


if __name__ == "__main__":
    main()
