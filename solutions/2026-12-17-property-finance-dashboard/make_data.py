#!/usr/bin/env python3
"""Generate a fictional office-property portfolio: 3 buildings, 54 units,
rent roll + 6 months of tenant invoices (Jul-Dec 2026), seeded/deterministic.
All names and figures are invented for demonstration."""
import csv, json, random
from datetime import date, timedelta
from pathlib import Path

HERE = Path(__file__).parent
AS_OF = date(2026, 12, 17)
PROPERTIES = ["Menara Arunika", "Graha Cendana", "Wisma Lestari"]
FIRST = ["Arunika", "Bumi", "Cakra", "Daya", "Eka", "Fajar", "Gama", "Hasta",
         "Indah", "Jaya", "Karya", "Laras", "Mega", "Nusa", "Ombak", "Prima",
         "Raya", "Saka", "Tirta", "Utama", "Wira", "Yasa", "Zahra", "Bintang"]
SECOND = ["Logistik", "Konsultan", "Teknologi", "Properti", "Media", "Farmanusa",
          "Distribusi", "Konstruksi", "Digital", "Sejahtera", "Mandiri", "Global"]


def main():
    rng = random.Random(20261217)
    names = [f"PT {a} {b}" for a in FIRST for b in SECOND]
    rng.shuffle(names)
    units, invoices = [], []
    name_i = inv_i = 0
    for p, prop in enumerate(PROPERTIES):
        for u in range(18):
            floor = 2 + u // 3
            unit = f"{chr(65 + p)}{floor:02d}-{u % 3 + 1}"
            area = rng.choice([45, 60, 75, 90, 120, 150, 180, 240, 320, 420])
            rent_psm = round(rng.uniform(17, 32), 2)
            cam_psm = round(rng.uniform(3.5, 6.5), 2)
            occupied = rng.random() < 0.85
            if not occupied:
                units.append(dict(unit=unit, property=prop, tenant="", status="Vacant",
                                  area_sqm=area, rent_per_sqm=rent_psm, cam_per_sqm=cam_psm,
                                  deposit_held=0, lease_start="", lease_end=""))
                continue
            tenant = names[name_i]; name_i += 1
            monthly = round(area * (rent_psm + cam_psm), 2)
            deposit = round(area * rent_psm * rng.choice([2, 3, 3, 6]), 2)
            # Lease ends spread: some expired, a cluster inside 90 days, rest later.
            r = rng.random()
            if r < 0.08:
                end = AS_OF - timedelta(days=rng.randint(5, 75))
            elif r < 0.30:
                end = AS_OF + timedelta(days=rng.randint(10, 90))
            elif r < 0.55:
                end = AS_OF + timedelta(days=rng.randint(91, 365))
            else:
                end = AS_OF + timedelta(days=rng.randint(366, 900))
            start = end - timedelta(days=rng.choice([365, 730, 1095]))
            units.append(dict(unit=unit, property=prop, tenant=tenant, status="Occupied",
                              area_sqm=area, rent_per_sqm=rent_psm, cam_per_sqm=cam_psm,
                              deposit_held=deposit, lease_start=start.isoformat(),
                              lease_end=end.isoformat()))
            # Payment behaviour profile drives arrears ageing.
            profile = rng.choices(["good", "slow", "distressed"], weights=[68, 21, 11])[0]
            for m in range(7, 13):  # Jul..Dec 2026
                inv_i += 1
                due = date(2026, m, 5)
                age_days = (AS_OF - due).days
                if profile == "good":
                    paid_frac = 1.0 if age_days > 12 else rng.choice([1.0, 1.0, 0.0])
                elif profile == "slow":
                    paid_frac = 1.0 if age_days > 75 else rng.choice([0.0, 0.5, 0.5, 1.0])
                else:
                    paid_frac = rng.choice([0.0, 0.0, 0.25, 0.5]) if age_days > 40 \
                        else rng.choice([0.0, 0.0, 0.25])
                invoices.append(dict(
                    invoice=f"INV-2026-{inv_i:04d}", unit=unit, property=prop,
                    tenant=tenant, period=date(2026, m, 1).isoformat(),
                    due_date=due.isoformat(), billed=monthly,
                    paid=round(monthly * paid_frac, 2)))
    data = HERE / "data"; data.mkdir(exist_ok=True)
    with open(data / "rent_roll.csv", "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(units[0])); w.writeheader(); w.writerows(units)
    with open(data / "invoices.csv", "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(invoices[0])); w.writeheader(); w.writerows(invoices)

    occ = [u for u in units if u["status"] == "Occupied"]
    monthly_rent = sum(u["area_sqm"] * u["rent_per_sqm"] for u in occ)
    monthly_cam = sum(u["area_sqm"] * u["cam_per_sqm"] for u in occ)
    billed = sum(i["billed"] for i in invoices)
    paid = sum(i["paid"] for i in invoices)
    buckets = {"0-30": 0.0, "31-60": 0.0, "61-90": 0.0, "90+": 0.0}
    for i in invoices:
        out = i["billed"] - i["paid"]
        if out <= 0:
            continue
        d = (AS_OF - date.fromisoformat(i["due_date"])).days
        buckets["0-30" if d <= 30 else "31-60" if d <= 60 else "61-90" if d <= 90 else "90+"] += out
    exp90 = [u for u in occ if 0 <= (date.fromisoformat(u["lease_end"]) - AS_OF).days <= 90]
    gt = dict(as_of=AS_OF.isoformat(), units=len(units), occupied=len(occ),
              occupancy=len(occ) / len(units), monthly_rent=round(monthly_rent, 2),
              monthly_cam=round(monthly_cam, 2),
              deposits=round(sum(u["deposit_held"] for u in occ), 2),
              billed=round(billed, 2), paid=round(paid, 2),
              outstanding=round(billed - paid, 2),
              collection_rate=round(paid / billed, 6),
              buckets={k: round(v, 2) for k, v in buckets.items()},
              expiring_90=len(exp90),
              rent_at_risk_90=round(sum(u["area_sqm"] * u["rent_per_sqm"] for u in exp90), 2),
              expired=sum(1 for u in occ if date.fromisoformat(u["lease_end"]) < AS_OF),
              invoices=len(invoices))
    (data / "ground_truth.json").write_text(json.dumps(gt, indent=2))
    print(json.dumps(gt, indent=2))


if __name__ == "__main__":
    main()
