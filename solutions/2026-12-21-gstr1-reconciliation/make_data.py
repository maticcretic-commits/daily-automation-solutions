"""Fictional FY2025-26 books-vs-GSTR-1 data with known injected exceptions.

Seeded/deterministic. No real customer, GSTIN or invoice data.
Exceptions injected (ground truth for tests):
  8 invoices in books, missing in GSTR-1
  6 invoices in both, taxable value differs in GSTR-1
  5 invoices only in GSTR-1 (not in books)
 12 credit notes in books, 10 reported in GSTR-1 (2 missing)
  4 debit notes in both
 18 customer advances received, 14 adjusted against invoices, 4 open
"""
import csv, json, random
from pathlib import Path

HERE = Path(__file__).parent
rng = random.Random(20261221)
CUSTOMERS = [f"Customer {i:02d} Traders" for i in range(1, 31)]
GSTINS = [f"10ABCDE{1000+i}F1Z{i%10}" for i in range(30)]  # fictional pattern
MONTHS = [(2025, m) for m in range(4, 13)] + [(2026, m) for m in range(1, 4)]

books, gstr1 = [], []
missing_idx = set(rng.sample(range(240), 8))
mismatch_idx = set(rng.sample([i for i in range(240) if i not in missing_idx], 6))

for i in range(240):
    y, m = MONTHS[i % 12]
    day = rng.randint(1, 28)
    cust = rng.randrange(30)
    rate = rng.choice([5, 12, 18, 18, 18])
    taxable = rng.randrange(8_000, 420_000, 100)
    tax = round(taxable * rate / 100)
    inv = f"INV-{i+1:04d}"
    date = f"{y}-{m:02d}-{day:02d}"
    books.append([inv, date, CUSTOMERS[cust], GSTINS[cust], rate, taxable, tax, taxable + tax])
    if i in missing_idx:
        continue
    g_taxable = taxable + rng.choice([-5000, -2500, 3000, 7500]) if i in mismatch_idx else taxable
    g_tax = round(g_taxable * rate / 100)
    gstr1.append([inv, date, CUSTOMERS[cust], GSTINS[cust], rate, g_taxable, g_tax, g_taxable + g_tax])

for j in range(5):  # only in GSTR-1
    y, m = MONTHS[rng.randrange(12)]
    cust = rng.randrange(30)
    taxable = rng.randrange(15_000, 180_000, 100)
    tax = round(taxable * 18 / 100)
    gstr1.append([f"INV-X{j+1:03d}", f"{y}-{m:02d}-{rng.randint(1,28):02d}",
                  CUSTOMERS[cust], GSTINS[cust], 18, taxable, tax, taxable + tax])

notes = []  # type, no, date, customer, taxable, tax, in_gstr1
for j in range(12):
    y, m = MONTHS[rng.randrange(12)]
    taxable = rng.randrange(2_000, 60_000, 100)
    notes.append(["Credit Note", f"CN-{j+1:03d}", f"{y}-{m:02d}-{rng.randint(1,28):02d}",
                  CUSTOMERS[rng.randrange(30)], taxable, round(taxable * .18), "No" if j >= 10 else "Yes"])
for j in range(4):
    y, m = MONTHS[rng.randrange(12)]
    taxable = rng.randrange(1_500, 40_000, 100)
    notes.append(["Debit Note", f"DN-{j+1:03d}", f"{y}-{m:02d}-{rng.randint(1,28):02d}",
                  CUSTOMERS[rng.randrange(30)], taxable, round(taxable * .18), "Yes"])

advances = []  # no, date, customer, amount, adjusted, invoice
for j in range(18):
    y, m = MONTHS[rng.randrange(12)]
    amt = rng.randrange(20_000, 300_000, 1000)
    adjusted = amt if j < 14 else 0
    advances.append([f"ADV-{j+1:03d}", f"{y}-{m:02d}-{rng.randint(1,28):02d}",
                     CUSTOMERS[rng.randrange(30)], amt, adjusted,
                     f"INV-{rng.randint(1,240):04d}" if j < 14 else ""])

books.sort(key=lambda r: (r[1], r[0])); gstr1.sort(key=lambda r: (r[1], r[0]))
(HERE / "data").mkdir(exist_ok=True)
def dump(name, head, rows):
    with open(HERE / "data" / name, "w", newline="") as f:
        w = csv.writer(f); w.writerow(head); w.writerows(rows)
dump("books_sales.csv", ["invoice","date","customer","gstin","rate","taxable","tax","total"], books)
dump("gstr1_outward.csv", ["invoice","date","customer","gstin","rate","taxable","tax","total"], gstr1)
dump("notes.csv", ["type","number","date","customer","taxable","tax","in_gstr1"], notes)
dump("advances.csv", ["number","date","customer","amount","adjusted","invoice"], advances)

gt = {
    "books_invoices": len(books), "gstr1_invoices": len(gstr1),
    "matched": 240 - 8 - 6, "missing_in_gstr1": 8, "amount_mismatch": 6, "only_in_gstr1": 5,
    "books_taxable": sum(r[5] for r in books), "gstr1_taxable": sum(r[5] for r in gstr1),
    "books_tax": sum(r[6] for r in books), "gstr1_tax": sum(r[6] for r in gstr1),
    "credit_notes": 12, "credit_notes_missing": 2, "debit_notes": 4,
    "advances_received": sum(r[3] for r in advances),
    "advances_adjusted": sum(r[4] for r in advances),
    "advances_open": sum(r[3] - r[4] for r in advances),
}
(HERE / "data" / "ground_truth.json").write_text(json.dumps(gt, indent=1))
print(gt)
