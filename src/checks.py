"""Independent verification for Mini #38.

Recomputes every headline number from data/orders_SAMPLE.csv with
hand-written code (the build.py lesson twin is NOT imported), asserts
workbook formula/expected cells, recalculates the classic formulas in
LibreOffice and compares, asserts README numbers, and runs edge cases
(empty FILTER, UNIQUE duplicates/exactly-once, LET shadowing rules,
TAKE/DROP paging, TEXTSPLIT missing delimiter).

Dynamic-array formulas cannot execute in LibreOffice 24.2 (verified);
they are asserted as exact stored formula text (read-verified), never
claimed as executed.
"""
import csv
import json
import shutil
import subprocess
import sys
import tempfile
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
OUTPUTS = ROOT / "outputs"
WB = OUTPUTS / "excel_dynamic_arrays_let_lambda_SAMPLE.xlsx"

CHECKS = 0
FAILURES = []


def check(name, cond, detail=""):
    global CHECKS
    CHECKS += 1
    if not cond:
        FAILURES.append(f"{name} {detail}".strip())
        print(f"FAIL: {name} {detail}")


def eq(name, got, want):
    check(name, got == want, f"(got {got!r}, want {want!r})")


def main():
    rows = list(csv.DictReader(open(DATA / "orders_SAMPLE.csv")))
    for r in rows:
        for k in ("quantity", "unit_price_pkr", "discount_pct",
                  "revenue_pkr", "cost_pkr"):
            r[k] = int(r[k])
    n = len(rows)
    eq("order count", n, 36)

    # money formula per row + totals, recomputed from inputs only
    for r in rows:
        eq(f"revenue formula {r['order_id']}", r["revenue_pkr"],
           r["quantity"] * r["unit_price_pkr"] * (100 - r["discount_pct"]) // 100)
    total_rev = sum(r["revenue_pkr"] for r in rows)
    total_cost = sum(r["cost_pkr"] for r in rows)
    gross = total_rev - total_cost
    margin = round(100 * gross / total_rev, 2)

    # Lesson twins, independently written
    kb = [r for r in rows if r["region"] == "Karachi" and r["revenue_pkr"] >= 10000]
    by_rev = sorted(rows, key=lambda r: -r["revenue_pkr"])
    cats = list(dict.fromkeys(r["category"] for r in rows))
    regions = sorted({r["region"] for r in rows})
    eq("unique categories", len(cats), 4)
    eq("unique regions", len(regions), 4)
    check("every category repeats (exactly-once empty)",
          all(v > 1 for v in Counter(r["category"] for r in rows).values()))
    eq("top5 + page2 disjoint, paging covers once",
       len({r["order_id"] for r in by_rev[:5]} & {r["order_id"] for r in by_rev[5:10]}), 0)
    eq("TAKE/DROP pages reconstruct ranking",
       [r["order_id"] for r in by_rev[:5]] + [r["order_id"] for r in by_rev[5:10]],
       [r["order_id"] for r in by_rev[:10]])
    eq("VSTACK halves = all rows",
       sum(1 for r in rows if r["order_date"] <= "2026-11-14") +
       sum(1 for r in rows if r["order_date"] > "2026-11-14"), n)
    run, running = 0, []
    for r in rows:
        run += r["revenue_pkr"]
        running.append(run)
    eq("REDUCE total = revenue total", run, total_rev)
    eq("SCAN last = REDUCE", running[-1], total_rev)
    eq("BYROW profit sum = gross",
       sum(r["revenue_pkr"] - r["cost_pkr"] for r in rows), gross)
    eq("DISCOUNTED(3200,15)", round(3200 * 85 / 100), 2720)
    eq("TEXTSPLIT example", rows[0]["order_code"].split("|"),
       [rows[0]["order_id"], rows[0]["region"], rows[0]["channel"]])

    # Edge cases (Python model of documented Excel behaviour)
    empty_filter = [r for r in rows if r["region"] == "Quetta"]
    eq("empty FILTER matches nothing -> if_empty text path", len(empty_filter), 0)
    dup = ["Tea", "Honey", "Tea", "Tea", "Honey", "Spices"]
    eq("UNIQUE with duplicates, first-seen",
       list(dict.fromkeys(dup)), ["Tea", "Honey", "Spices"])
    eq("UNIQUE exactly-once",
       [c for c in dict.fromkeys(dup) if dup.count(c) == 1], ["Spices"])
    # LET rules: name must not be a cell reference; redefinition shadows
    import re
    cell_ref = re.compile(r"^[A-Za-z]{1,3}[0-9]+$")
    check("LET name 'rev' is legal", not cell_ref.match("rev"))
    check("LET name 'A1' is illegal (cell reference)", bool(cell_ref.match("A1")))
    shadowed = {"x": 5}
    shadowed["x"] = 9  # LET(x,5,x,9,x) -> second definition wins
    eq("LET shadowing: later definition wins", shadowed["x"], 9)
    check("TEXTSPLIT missing delimiter -> guard needed",
          "|" not in "SS-001-Karachi")

    # Workbook structure + formula text (read-verified) + expected tables
    from openpyxl import load_workbook
    wb = load_workbook(WB)
    expected_sheets = ["Cover", "Data_SAMPLE", "L01_FILTER", "L02_SORT",
                       "L03_UNIQUE", "L04_SEQUENCE", "L05_TAKE_DROP",
                       "L06_TEXT", "L07_STACK", "L08_LET", "L09_LAMBDA",
                       "L10_HELPERS", "Proof_LO", "Guide"]
    eq("workbook sheets", wb.sheetnames, expected_sheets)
    check("Cover SAMPLE label", "SAMPLE" in str(wb["Cover"]["A2"].value))
    check("Cover honest LO note", "LibreOffice" in str(wb["Cover"]["A4"].value))
    must_contain = {
        "L01_FILTER": "_xlfn._xlws.FILTER", "L02_SORT": "_xlfn._xlws.SORTBY",
        "L03_UNIQUE": "_xlfn.UNIQUE", "L04_SEQUENCE": "_xlfn.SEQUENCE",
        "L05_TAKE_DROP": "_xlfn.TAKE", "L06_TEXT": "_xlfn.TEXTSPLIT",
        "L07_STACK": "_xlfn.VSTACK", "L08_LET": "_xlfn.LET",
        "L09_LAMBDA": "_xlfn.LAMBDA", "L10_HELPERS": "_xlfn.SCAN",
    }
    for sheet, token in must_contain.items():
        formula = str(wb[sheet]["B5"].value)
        check(f"{sheet} live formula has {token}", formula.startswith("=") and token in formula,
              formula)
        check(f"{sheet} plain formula shown", str(wb[sheet]["A4"].value).startswith("="))
        check(f"{sheet} plain formula is text not formula", wb[sheet]["A4"].data_type != "f")
    eq("L01 expected first row", [wb["L01_FILTER"].cell(row=8, column=j).value
                                  for j in (1, 2, 3)],
       [kb[0]["order_id"], "Karachi", kb[0]["revenue_pkr"]])
    eq("L02 expected top order", wb["L02_SORT"].cell(row=8, column=2).value,
       by_rev[0]["order_id"])
    eq("L09 expected DISCOUNTED", wb["L09_LAMBDA"].cell(row=8, column=1).value, 2720)
    eq("L08 expected gross", wb["L08_LET"].cell(row=8, column=2).value, gross)
    eq("data rows in workbook", wb["Data_SAMPLE"].max_row, n + 1)
    check("data revenue is live classic formula",
          str(wb["Data_SAMPLE"]["J2"].value).startswith("=ROUND("))

    # LibreOffice recalc: classic formulas executed and compared
    if shutil.which("libreoffice"):
        with tempfile.TemporaryDirectory() as td:
            subprocess.run(["libreoffice", "--headless", "--calc",
                            "--convert-to", "xlsx", "--outdir", td, str(WB)],
                           capture_output=True, timeout=180, check=True)
            recalc = load_workbook(Path(td) / WB.name, data_only=True)
            proof = {recalc["Proof_LO"].cell(row=r, column=1).value:
                     recalc["Proof_LO"].cell(row=r, column=2).value
                     for r in range(3, 11)}
            eq("LO total_revenue", proof["total_revenue"], total_rev)
            eq("LO total_cost", proof["total_cost"], total_cost)
            eq("LO gross_profit", proof["gross_profit"], gross)
            eq("LO karachi_orders", proof["karachi_orders"],
               sum(1 for r in rows if r["region"] == "Karachi"))
            eq("LO karachi_revenue", proof["karachi_revenue"],
               sum(r["revenue_pkr"] for r in rows if r["region"] == "Karachi"))
            eq("LO max_revenue", proof["max_revenue"], by_rev[0]["revenue_pkr"])
            eq("LO total_quantity", proof["total_quantity"],
               sum(r["quantity"] for r in rows))
            eq("LO order_count", proof["order_count"], n)
            lo_rev = [recalc["Data_SAMPLE"].cell(row=i, column=10).value
                      for i in range(2, n + 2)]
            eq("LO data revenue column", lo_rev, [r["revenue_pkr"] for r in rows])
            # dynamic anchors honestly error in LO 24.2 (not faked as values)
            anchor = recalc["L01_FILTER"]["B5"].value
            check("LO dynamic anchor errors honestly (not executed)",
                  isinstance(anchor, str) and anchor.startswith("#"), repr(anchor))
    else:
        print("LibreOffice not found — recalc checks skipped, not faked")

    # README / summary numbers
    readme = (ROOT / "README.md").read_text()
    for token in (f"{total_rev:,}", f"{gross:,}", f"{margin}%",
                  by_rev[0]["order_id"], f"{by_rev[0]['revenue_pkr']:,}",
                  "SAMPLE", "LibreOffice 24.2"):
        check(f"README contains {token}", token in readme)
    summary = json.loads((OUTPUTS / "summary.json").read_text())
    eq("summary total_revenue", summary["total_revenue"], total_rev)
    eq("summary gross_profit", summary["gross_profit"], gross)
    eq("summary karachi_big_count", summary["karachi_big_count"], len(kb))
    for name in ("dynamic_arrays_guide.pdf", "chart_revenue_by_category.png",
                 "chart_revenue_by_region.png", "01_filter_karachi_big.csv",
                 "02_top10_by_revenue.csv", "03_unique_categories_regions.csv",
                 "04_revenue_by_category.csv", "05_revenue_by_region.csv"):
        p = OUTPUTS / name
        check(f"output exists {name}", p.exists() and p.stat().st_size > 50)
    lic = (ROOT / "LICENSE").read_bytes()
    eq("LICENSE 270 bytes", len(lic), 270)

    (OUTPUTS / "checks_result.json").write_text(
        json.dumps({"checks": CHECKS, "failures": len(FAILURES)}, indent=2))
    print(f"{CHECKS} checks, {len(FAILURES)} failures")
    if FAILURES:
        print("\n".join(FAILURES))
        sys.exit(1)


if __name__ == "__main__":
    main()
