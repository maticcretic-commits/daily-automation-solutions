"""Seeded sample data for RentPartnerForge (rental + partner accounting demo).
Deterministic: same seed -> same CSVs + ground_truth.json. Fictional data only."""
import csv, json, random
from datetime import date
from pathlib import Path

HERE = Path(__file__).parent
DATA = HERE / "data"
MONTHS = ["2026-04", "2026-05", "2026-06", "2026-07", "2026-08", "2026-09"]
PROPERTIES = ["Marina Heights", "Al Noor Residency", "Palm Court Villas"]
PARTNERS = [("Partner A", 0.50, 500000), ("Partner B", 0.30, 300000), ("Partner C", 0.20, 200000)]
TENANTS = ["Ahmed S.", "Priya N.", "John M.", "Fatima K.", "Ravi T.", "Sara L.", "Omar H.",
           "Meena D.", "Khalid R.", "Anita P.", "George V.", "Layla A.", "Vikram S.",
           "Noura B.", "Deepak M.", "Hana Y.", "Sunil K.", "Mariam F.", "Arjun R.", "Dina S."]


def main():
    rng = random.Random(20261212)
    DATA.mkdir(exist_ok=True)
    units, uid = [], 0
    for prop in PROPERTIES:
        for i in range(1, 9):
            uid += 1
            occupied = not (uid in (7, 15, 22))          # 3 vacant units
            rent = rng.choice([3500, 4000, 4500, 5000, 5500, 6000, 7500])
            units.append({
                "unit_id": f"U{uid:02d}", "property": prop, "unit_no": f"{prop[:2].upper()}-{i:02d}",
                "type": rng.choice(["Studio", "1BR", "2BR", "3BR"]),
                "tenant": TENANTS[(uid - 1) % len(TENANTS)] if occupied else "",
                "monthly_rent_aed": rent, "status": "Occupied" if occupied else "Vacant",
                "lease_start": "2026-01-01" if occupied else "",
            })
    due, collections, cid = [], [], 0
    for u in units:
        if u["status"] != "Occupied":
            continue
        for m in MONTHS:
            due.append({"unit_id": u["unit_id"], "month": m, "rent_due_aed": u["monthly_rent_aed"]})
            r = rng.random()
            if r < 0.78:
                paid = u["monthly_rent_aed"]
            elif r < 0.90:
                paid = round(u["monthly_rent_aed"] * rng.choice([0.5, 0.6, 0.75]))
            else:
                paid = 0
            if paid:
                cid += 1
                y, mo = int(m[:4]), int(m[5:])
                collections.append({"collection_id": f"C{cid:04d}", "unit_id": u["unit_id"], "month": m,
                                    "date_received": date(y, mo, rng.randint(1, 27)).isoformat(),
                                    "amount_aed": paid, "mode": rng.choice(["Bank transfer", "Cheque", "Cash"])})
    expenses, eid = [], 0
    for m in MONTHS:
        for cat, lo, hi in [("Maintenance", 800, 3500), ("Utilities", 1200, 2800),
                            ("Management fee", 2500, 2500), ("Insurance", 900, 900),
                            ("Cleaning", 600, 1400), ("Repairs", 0, 4000)]:
            amt = rng.randint(lo, hi)
            if amt == 0:
                continue
            eid += 1
            y, mo = int(m[:4]), int(m[5:])
            expenses.append({"expense_id": f"E{eid:04d}", "month": m,
                             "date": date(y, mo, rng.randint(2, 28)).isoformat(),
                             "property": rng.choice(PROPERTIES), "category": cat, "amount_aed": amt})
    partner_txns, tid = [], 0
    for name, share, capital in PARTNERS:
        tid += 1
        partner_txns.append({"txn_id": f"T{tid:03d}", "partner": name, "date": "2026-04-01",
                             "type": "Capital", "amount_aed": capital})
    for m in MONTHS[1:]:
        for name, share, _ in PARTNERS:
            if rng.random() < 0.7:
                tid += 1
                partner_txns.append({"txn_id": f"T{tid:03d}", "partner": name,
                                     "date": f"{m}-{rng.randint(5, 25):02d}", "type": "Drawing",
                                     "amount_aed": rng.choice([5000, 8000, 10000, 15000])})
    files = {"units.csv": units, "rent_due.csv": due, "collections.csv": collections,
             "expenses.csv": expenses, "partner_txns.csv": partner_txns}
    for fname, rows in files.items():
        with open(DATA / fname, "w", newline="") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys())); w.writeheader(); w.writerows(rows)
    total_due = sum(r["rent_due_aed"] for r in due)
    total_coll = sum(r["amount_aed"] for r in collections)
    total_exp = sum(r["amount_aed"] for r in expenses)
    gt = {
        "units": len(units), "occupied": sum(1 for u in units if u["status"] == "Occupied"),
        "vacant": sum(1 for u in units if u["status"] == "Vacant"),
        "due_rows": len(due), "collections": len(collections), "expenses": len(expenses),
        "total_due": total_due, "total_collected": total_coll,
        "total_outstanding": total_due - total_coll, "total_expenses": total_exp,
        "net_profit": total_coll - total_exp,
        "collection_pct": round(total_coll / total_due, 6),
        "monthly": {m: {"due": sum(r["rent_due_aed"] for r in due if r["month"] == m),
                        "collected": sum(r["amount_aed"] for r in collections if r["month"] == m),
                        "expenses": sum(r["amount_aed"] for r in expenses if r["month"] == m)}
                    for m in MONTHS},
        "partners": {name: {"share": share, "capital": capital,
                            "drawings": sum(t["amount_aed"] for t in partner_txns
                                            if t["partner"] == name and t["type"] == "Drawing")}
                     for name, share, capital in PARTNERS},
        "arrears_units": len({r["unit_id"] for r in due
                              if r["rent_due_aed"] > sum(c["amount_aed"] for c in collections
                                                         if c["unit_id"] == r["unit_id"] and c["month"] == r["month"])}),
    }
    (DATA / "ground_truth.json").write_text(json.dumps(gt, indent=1))
    print(json.dumps(gt, indent=1))


if __name__ == "__main__":
    main()
