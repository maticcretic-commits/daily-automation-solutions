"""Seeded fictional marketplace orders + settlements with known exceptions."""
import csv, json, random
from collections import Counter
from datetime import date, timedelta
from pathlib import Path

HERE = Path(__file__).parent
rng = random.Random(20261222)
CHANNELS = [("Amazon", 15), ("Flipkart", 12), ("Meesho", 8), ("Own Website", 3)]  # commission %
orders, settlements = [], []
start = date(2026, 10, 1)

for n in range(1, 321):
    oid = f"ORD-{n:04d}"
    channel, comm = CHANNELS[rng.randrange(len(CHANNELS))]
    d = start + timedelta(days=rng.randrange(82))  # Oct 1 - Dec 21
    gross = rng.randrange(499, 9999)
    fee = rng.choice([0, 25, 40, 60])
    expected = gross - int(gross * comm / 100 + 0.5) - fee  # Excel ROUND half-up
    orders.append(dict(order=oid, date=d.isoformat(), channel=channel,
                       payment=rng.choice(["Prepaid", "Prepaid", "COD"]),
                       gross=gross, commission_pct=comm, fixed_fee=fee, expected=expected))

# Exception buckets (disjoint, by index)
idx = list(range(len(orders))); rng.shuffle(idx)
missing = set(idx[:12]); explained = set(idx[12:22]); unexplained = set(idx[22:30]); overpaid = set(idx[30:34])
sid = 0
for i, o in enumerate(orders):
    if i in missing:
        continue
    sid += 1
    ded, received = 0, o["expected"]
    if i in explained:
        ded = rng.randrange(200, max(201, o["expected"] // 3)); received -= ded
    elif i in unexplained:
        received -= rng.randrange(100, 900)
    elif i in overpaid:
        received += rng.randrange(50, 500)
    sdate = date.fromisoformat(o["date"]) + timedelta(days=rng.randrange(3, 15))
    settlements.append(dict(settlement=f"SET-{sid:04d}", order=o["order"], date=sdate.isoformat(),
                            channel=o["channel"], received=received, deductions=ded,
                            deduction_reason="Refund / return" if ded else ""))
# Settlements with no matching order (duplicate / unknown remittances)
for k in range(5):
    sid += 1
    settlements.append(dict(settlement=f"SET-{sid:04d}", order=f"ORD-9{k:03d}",
                            date=(start + timedelta(days=rng.randrange(82))).isoformat(),
                            channel=CHANNELS[k % 4][0], received=rng.randrange(500, 5000),
                            deductions=0, deduction_reason=""))

def status(o, s):
    if o is None: return "ONLY IN SETTLEMENT"
    if s is None: return "MISSING SETTLEMENT"
    diff = o["expected"] - s["received"]
    if diff == 0: return "MATCHED"
    if diff < 0: return "OVERPAID"
    return "SHORT - EXPLAINED" if diff - s["deductions"] == 0 else "SHORT - UNEXPLAINED"

smap = {s["order"]: s for s in settlements}
counts = Counter(status(o, smap.get(o["order"])) for o in orders)
counts["ONLY IN SETTLEMENT"] = 5
gt = dict(
    orders=len(orders), settlements=len(settlements),
    gross=sum(o["gross"] for o in orders), expected=sum(o["expected"] for o in orders),
    received=sum(s["received"] for s in settlements), deductions=sum(s["deductions"] for s in settlements),
    matched=counts["MATCHED"], missing=counts["MISSING SETTLEMENT"],
    explained=counts["SHORT - EXPLAINED"], unexplained=counts["SHORT - UNEXPLAINED"],
    overpaid=counts["OVERPAID"], only_settlement=counts["ONLY IN SETTLEMENT"],
    unexplained_amount=sum(o["expected"] - smap[o["order"]]["received"] - smap[o["order"]]["deductions"]
                           for o in orders if o["order"] in smap
                           and o["expected"] - smap[o["order"]]["received"] - smap[o["order"]]["deductions"] > 0),
    missing_amount=sum(o["expected"] for o in orders if o["order"] not in smap),
)
with open(HERE / "data" / "orders.csv", "w", newline="") as f:
    w = csv.DictWriter(f, fieldnames=["order", "date", "channel", "payment", "gross", "commission_pct", "fixed_fee"])
    w.writeheader(); [w.writerow({k: o[k] for k in w.fieldnames}) for o in orders]
with open(HERE / "data" / "settlements.csv", "w", newline="") as f:
    w = csv.DictWriter(f, fieldnames=list(settlements[0])); w.writeheader(); w.writerows(settlements)
(HERE / "data" / "ground_truth.json").write_text(json.dumps(gt, indent=2))
print(gt)
