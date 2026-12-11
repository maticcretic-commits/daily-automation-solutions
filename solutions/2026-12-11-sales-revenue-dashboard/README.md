# RevenuePulse — Sales Revenue Dashboard

A working demo of the sales-revenue dashboard in the Freelancer brief
**"Sales Revenue Excel Dashboard"** ($30–250 SGD, data-visualization
board): raw invoice lines in, daily / weekly / monthly trends,
product / customer / region cuts, targets vs actual and KPIs out.

Fictional company: **Merlion Trading Pte Ltd, Singapore** — electronics
wholesale distributor selling to retailers across Singapore and southern
Malaysia, Apr–Sep 2026, 933 invoice lines, SGD. All data is invented
and deterministic (seed `20261211`); nothing here is a real client.

## What it builds

`sales-revenue-dashboard.xlsx` — a genuine formula-driven workbook
(openpyxl; every computed figure is a live A1-style formula, no
hard-coded results, no Table objects, no structured references):

| Sheet | Contents |
|---|---|
| Guide | Walkthrough, refresh instructions, sheet map, patterns found |
| Raw_Sales | Invoice lines + live Gross / Discount Amt / Net / Month / Week Start / Quarter |
| Daily_Trend | Orders, Qty, Net and trailing 7-day average Net per day |
| Weekly_Trend | Orders, Qty, Net and week-on-week growth per Monday-start week |
| Monthly_Trend | Orders, Qty, Gross, Discount, Net, Target, Attainment %, MoM growth, SPIKE flag (net > mean + 1 std dev) |
| Targets | Monthly revenue targets (inputs) + actual Net + Attainment % |
| Product | Net, Share %, Avg Discount % per product + live Top-10 block |
| Customer | Net, Share %, Cumulative Share % per customer (net desc) + Pareto flag at 80% cumulative |
| Region | Net, Share %, AOV per region |
| Checks | 17 integrity checks vs an independent Python ground truth |
| Dashboard | Focus Month + Region selectors driving 7 KPIs + monthly Net vs Target table + 3 native charts |

## How to run it

```bash
python3 make_data.py    # regenerates data/sales.csv + data/ground_truth.json
python3 generate.py     # builds sales-revenue-dashboard.xlsx
python3 -m unittest discover -s tests -v   # 34 tests, incl. LibreOffice recalc
```

## How to refresh it (the client's workflow)

1. Paste new invoice lines into `Raw_Sales` below the last row — the
   SUMIFS ranges run to row 2000, so new rows are picked up.
2. Type the new month's target into `Targets`.
3. Re-check the `Checks` sheet — all 17 checks must read PASS.
4. Use the Dashboard selectors to focus the KPIs on one month and one
   region.

## Patterns this demo data shows

- **July spikes** — one 300-unit ThinkPad order for a school deployment
  lifts July net past mean + 1 std dev; the SPIKE flag catches it, and
  July beats its target by 11%.
- **September festival uplift** — Mid-Autumn season lifts September to
  188 orders vs 143 in April, the busiest month by volume.
- **Customer concentration** — the top 3 retail chains take 53.6% of
  revenue; the Pareto flag marks where 80% cumulative is reached.
- **June misses target** — June attains 90.8% of its target, the only
  month under 95% besides May (95.2%).

## Verification

- **34/34 tests pass**, including a LibreOffice headless recalculation
  of the generated workbook against the independent Python ground
  truth in `data/ground_truth.json`: total net revenue S$2,245,315.29,
  zero formula errors, all 17 checks PASS.
- Key figures: total orders 933 · best month 2026-07 · top customer
  Courts Megastore · top region Central · discount rate 4.62%.

## Files

- `README.md` — this file
- `make_data.py` — seeded data + ground-truth generator
- `generate.py` — workbook builder (openpyxl)
- `data/sales.csv` — 933 invoice lines
- `data/ground_truth.json` — independent Python totals for the tests
- `tests/test_generate.py` — 34 tests (data sanity, formula hygiene,
  LibreOffice recalc)
- `sales-revenue-dashboard.xlsx` — the built workbook
