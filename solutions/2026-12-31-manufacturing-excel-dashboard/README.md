# Automated Manufacturing Excel Dashboard

Reference implementation built around a representative client brief: *an
automated Excel dashboard for manufacturing metrics — production, scrap,
labour and downtime, with drill-downs and charts*. All data is fictional.

## The problem

Shift production exports arrive dirty — mixed date formats, line-name
aliases ("L2", "LINE-1"), exact duplicate rows, blank quantities, scrap
greater than production, unknown lines, negative labour hours. Reporting
straight off that file overstates output and hides which line is bleeding
scrap.

## The approach

1. **Clean with an audit trail** (`generate.py`): normalise dates and line
   names; drop exact duplicates; log every rejected row with its reason
   (`Rejects_Log`) — nothing is silently discarded. Result here: 747 messy
   rows → 711 clean shift records + 36 rejects (18 duplicates removed).
2. **Live-formula dashboard** (`manufacturing-dashboard.xlsx`): every figure
   is an Excel formula over the cleaned ledger, not a pasted value. Paste
   new cleaned rows into `Production` (headroom to row 2000) and the whole
   pack refreshes — the Power Query / scheduled-refresh pattern, in plain
   formulas any plant office can audit.

## Workbook

| Sheet | What it shows |
|---|---|
| `Guide` | How to use, definitions |
| `Dashboard` | 11 KPI cards + scrap-% and produced-by-line charts |
| `Production` | Cleaned shift ledger (711 rows, 1 Oct – 31 Dec 2026) + formula yield/scrap/productivity columns |
| `By_Line` / `By_Product` / `By_Month` | `SUMIFS` splits that tie to the totals |
| `Scrap_Pareto` | Scrap reasons ranked with share and cumulative % |
| `Rejects_Log` | 36 dirty rows with reasons |
| `Checks` | 7 tie-out checks, all must read `PASS` |

Definitions: scrap % = scrap ÷ produced · yield = good ÷ produced · plan
attainment = produced ÷ planned · productivity = good units per labour hour.

## Headline numbers (fictional demo)

- Produced 621,632 units against 678,400 planned — 91.63% attainment
- Scrap 19,370 units (3.12%); **Line 3 is the problem at 5.15%** vs Line 1 at 1.70%
- Top scrap causes: tool wear (6,622) and material defect (5,088)
- 18.89 good units per labour hour; 382.8 downtime hours in the quarter

## How to run

```bash
python3 generate.py            # rebuilds data/ + manufacturing-dashboard.xlsx, prints ground truth
python3 tests/test_generate.py # verifies cleaning, identities and workbook formulas
```

Requires Python 3 with `openpyxl`. Ground truth in `data/ground_truth.json`
is computed independently in Python; the workbook must agree after
recalculation (verified with LibreOffice headless, 7/7 checks PASS).
