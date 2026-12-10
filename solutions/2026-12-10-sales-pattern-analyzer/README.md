# SalesPatternForge — Sales Pattern Analyzer

A working demo of the sales-pattern analysis in the Freelancer brief
**"Analyze Sales Data Patterns"** (ID 40857938, Pune, ₹12,500–37,500):
raw sales lines in, summary + charts + KPIs out — every figure a live
Excel formula, nothing hard-coded.

## What it builds

`sales-pattern-analyzer.xlsx` — a genuine 10-sheet formula-driven
workbook for fictional **Agarwal Electronics, Patna** (879 invoice
lines, Apr–Sep 2026):

| Sheet | Contents |
|---|---|
| Guide | Walkthrough, refresh steps, sheet map, patterns found |
| Raw_Sales | Invoice lines + live Gross / Discount Amt / Net / Month / Weekday / Discount Bucket columns |
| Monthly_Trend | Orders, qty, gross, discount, net, AOV, MoM growth, SPIKE flag (net > mean + 1 std dev) |
| Category | Net, share % and avg discount % per category |
| Region | Net, share % and AOV per region |
| Weekday | Orders and net by day of week |
| Discount | Orders, gross, discount and net per discount band |
| Top_Products | Per-product totals + a live Top-10 block (unique-rank INDEX/MATCH) |
| Checks | 12 integrity checks vs an independent Python ground truth |
| Dashboard | 6 KPIs + monthly table + 3 native charts |

## Patterns the demo data shows

- **June spikes** — one 200-unit institutional laptop order lifts June
  net sales past mean + 1 std dev; the SPIKE flag catches it.
- **Weekends outsell weekdays** — Sat/Sun average ~161 orders vs ~111
  on a weekday.
- **September Audio clearance** — Audio discounts run 10–25% in Sep,
  visible in the >10% discount bucket.
- **Laptops dominate** — the top category by net sales, led by the
  ThinkPad E14.

## How to run it

```bash
python3 make_data.py    # regenerates data/sales.csv + ground_truth.json
python3 generate.py     # rebuilds sales-pattern-analyzer.xlsx
python3 -m unittest discover -s tests -v   # 26 tests
```

## How to refresh it with real data

Paste new invoice lines into `Raw_Sales` below the last row (the
SUMIFS/COUNTIFS ranges run to row 2000), then re-check the `Checks`
sheet — all 12 checks must read PASS.

## Verification

26/26 tests pass, including a LibreOffice headless recalculation of
the workbook against the independent Python ground truth
(total net sales ₹6,17,41,119.82 · best month 2026-06 · top category
Laptops · zero formula errors · all 12 checks PASS).

Two formula gotchas caught by the tests before this shipped:

- `STDEV.P` is not recognised by LibreOffice (`#NAME?`) — the spike
  flag uses `STDEVP`, which both Excel and LibreOffice accept.
- A `COUNTIFS`/`SUMIFS` criteria of `">10%"` parses as a comparison
  operator, not a literal — the Discount sheet uses `"="&cell`
  criteria so the bucket matches literally.

## Files

- `README.md` — this file
- `make_data.py` — seeded data generator (deterministic, seed 20261210)
- `generate.py` — workbook builder (Python + openpyxl)
- `data/sales.csv` — 879 invoice lines
- `data/ground_truth.json` — independent Python totals for the tests
- `tests/test_generate.py` — 26 tests
- `sales-pattern-analyzer.xlsx` — the built workbook
