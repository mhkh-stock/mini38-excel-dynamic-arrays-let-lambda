# Mini #38 — Documentation

SAMPLE data only (fictional Saffron Shelf). Built 26 Dec 2026.
Local build; publishing is a separate step.

## Layout

- `src/common.py` — paths + deterministic SAMPLE generator (36 orders,
  pattern-based, no RNG; revenue = qty*price*(100-discount)/100 whole PKR).
- `src/build.py` — Python twin of all 10 lessons; writes CSVs, workbook
  (live `_xlfn` Excel 365 formulas + expected tables), charts, guide PDF,
  README (numbers injected from the twin, never hand-typed).
- `src/checks.py` — independent recomputation from the CSV (does not
  import the lesson twin), workbook cell assertions, LibreOffice recalc
  of classic formulas, README number assertions, edge cases.
- `docs/cheatsheet.md` — one-page reference.

## Data model

`orders_SAMPLE.csv` (36 rows): order_id, order_date, region, category, product, channel, quantity, unit_price_pkr, discount_pct, revenue_pkr, cost_pkr, order_code.
`order_code` packs `order_id|region|channel` for the TEXT lesson.
Categories: Spices, Dry Fruit, Tea, Honey.
Regions: Islamabad, Karachi, Lahore, Peshawar.

## Execution honesty

LibreOffice 24.2.7.2 (this machine) returns #NAME?/#VALUE! for every
dynamic-array/LET/LAMBDA function in this pack — probed 26 Dec 2026
with plain, `_xlfn`, `_xlfn._xlws` and array-formula forms. So:
classic formulas are executed and compared; dynamic formulas are
read-verified against Microsoft's documented syntax and their expected
outputs are proven by the Python twin. In Excel 365 the anchors spill.

## Headline numbers

Revenue PKR 219,090; cost PKR 148,360;
gross profit PKR 70,730 (32.28%);
top order SS-006 PKR 14,040;
Karachi ≥10k FILTER: 3 orders /
PKR 40,240.
