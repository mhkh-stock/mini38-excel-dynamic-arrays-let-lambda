# Mini #38 — Excel Dynamic Arrays & LET/LAMBDA Pack

**SAMPLE / DEMO data only.** Saffron Shelf is a fictional store I invented
for this pack (name checked against my earlier minis — not reused).
36 fictional orders, Nov 2026. Never claimed as real client work.

Modern Excel in one pack: FILTER, SORT/SORTBY, UNIQUE, SEQUENCE,
TAKE/DROP, TEXTSPLIT/TEXTBEFORE/TEXTAFTER, VSTACK/HSTACK, LET,
LAMBDA named functions, and MAP/REDUCE/SCAN/BYROW/BYCOL — 10 lessons,
each with a business question, the formula, a live Excel 365 formula
in the workbook, and the expected result computed independently in
Python from the SAMPLE data.

## Headline numbers (verified, SAMPLE data)

| Measure | Value |
|---|---|
| Orders | 36 |
| Total revenue (PKR) | **219,090** |
| Total cost (PKR) | 148,360 |
| Gross profit (PKR) | **70,730** (32.28% margin) |
| Top order | SS-006 — Kehwa Blend 250g, PKR 14,040 |
| Top 5 orders revenue (PKR) | 63,460 (SS-006, SS-030, SS-016, SS-022, SS-019) |
| Karachi orders ≥ PKR 10,000 (FILTER) | 3 orders, PKR 40,240 |
| Unique categories / regions | 4 / 4 |
| DISCOUNTED(3200, 15) LAMBDA | PKR 2,720 |
| REDUCE / SCAN last (PKR) | 219,090 / 219,090 |

## The 10 lessons

1. **FILTER** — Karachi orders ≥ PKR 10,000, with if_empty guard.
2. **SORT / SORTBY** — rank all 36 orders by revenue.
3. **UNIQUE** — categories/regions actually sold in; exactly-once mode.
4. **SEQUENCE** — rank numbers and date spines without typing.
5. **TAKE / DROP** — top 5, then page 2 (orders 6–10).
6. **TEXTSPLIT / TEXTBEFORE / TEXTAFTER** — unpack `SS-001|Karachi|Online`.
7. **VSTACK / HSTACK** — stack November halves (22 + 14 = 36 rows); profit beside revenue.
8. **LET** — gross profit + margin %, each range named once.
9. **LAMBDA** — reusable named DISCOUNTED(price,pct); recursion guard note.
10. **MAP / REDUCE / SCAN / BYROW / BYCOL** — margins, running total, column sums, no helper columns.

## Honest execution status

- **Executed here (LibreOffice 24.2.7.2 headless recalc):** the classic
  formulas — Data_SAMPLE revenue/cost columns and the whole Proof_LO
  sheet (SUM, SUMIF, COUNTIF, MAX, COUNTA). `src/checks.py` recalculates
  and compares every value.
- **Read-verified only:** every dynamic-array / LET / LAMBDA formula.
  LibreOffice 24.2.7.2 does not implement them — verified 26 Dec 2026,
  they return `#NAME?` (FILTER `#VALUE!`) even as array formulas. They
  are shipped as live Excel 365 formulas in correct `_xlfn` storage
  form; open in Microsoft 365 and each anchor spills to match the
  expected table beside it. I do not claim Excel execution that did
  not happen — the Python twin is the proof of the expected numbers.
- Version need: FILTER/SORT/UNIQUE/SEQUENCE/LET/LAMBDA need Excel 2021+
  / Microsoft 365; TEXTSPLIT, VSTACK/HSTACK, TAKE/DROP and the
  MAP/REDUCE/SCAN/BYROW/BYCOL family are Microsoft 365.

## Spill behaviour (the part that bites)

One formula in the anchor cell fills ("spills into") neighbouring
cells; `anchor#` references the whole spill. Anything in the spill
range — a stray value, merged cells, an Excel Table — gives `#SPILL!`.
FILTER with no matches and no if_empty gives `#CALC!`. LET names must
not look like cell references and redefining a name shadows the first
definition. Recursive LAMBDAs need a base-case guard or they end in
`#NUM!`. Full notes per lesson in the workbook and guide PDF.

## How to run

```bash
pip install -r requirements.txt
python3 src/build.py    # regenerate data, workbook, CSVs, charts, guide PDF, docs
python3 src/checks.py   # independent verification (exit 0 = pass)
```

## Verification

- **113 checks, 0 failures** (`src/checks.py`): every headline number recomputed
  from `data/orders_SAMPLE.csv` by independent code; workbook formula
  cells asserted cell-by-cell; expected tables asserted; LibreOffice
  recalc of Proof_LO + data columns compared; README numbers asserted.
- Edge cases in checks: empty FILTER result (if_empty path), UNIQUE
  with duplicates and exactly-once mode, LET name shadowing and
  cell-reference-like names, TAKE/DROP paging covering all rows once,
  TEXTSPLIT missing-delimiter guard.

## Files

| File | What it is |
|---|---|
| `outputs/excel_dynamic_arrays_let_lambda_SAMPLE.xlsx` | Deliverable — Cover, data, 10 lesson sheets, Proof_LO, Guide |
| `outputs/dynamic_arrays_guide.pdf` | Printable lesson guide |
| `outputs/chart_revenue_by_category.png` / `chart_revenue_by_region.png` | SAMPLE revenue charts |
| `outputs/01..05_*.csv` | Verified lesson result tables |
| `data/orders_SAMPLE.csv` | SAMPLE source data (36 orders) |
| `src/build.py` / `src/common.py` | Builder + deterministic SAMPLE generator |
| `src/checks.py` | Independent verification |
| `docs/cheatsheet.md` | One-page function reference |

## Limits

SAMPLE data only; one fictional store, one month. Dynamic-array
formulas are read-verified + Python-twinned, not executed in Excel
here (see execution status). No Power Query / PivotTable content —
that is Mini #11 / Mini #17 territory.
