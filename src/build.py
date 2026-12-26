"""Build Mini #38 — Excel Dynamic Arrays & LET/LAMBDA Pack.

Generates: SAMPLE CSV, workbook (live Excel 365 dynamic-array formulas
+ Python-computed expected tables), lesson CSVs, charts, guide PDF,
README/DOCUMENTATION with computed headline numbers.

Honest execution note: LibreOffice 24.2.7.2 on this machine does not
implement FILTER/SORT/UNIQUE/SEQUENCE/TAKE/DROP/TEXTSPLIT/VSTACK/
HSTACK/LET/LAMBDA/MAP/REDUCE/SCAN/BYROW/BYCOL (verified 26 Dec 2026:
#NAME? / #VALUE!). The dynamic formulas are shipped as live Excel 365
formulas (correct _xlfn storage form) and every expected result is
computed by the Python twin below; a Proof_LO sheet of classic
formulas IS executed by LibreOffice in checks.py.
"""
import csv
import json
from collections import Counter, OrderedDict
from pathlib import Path

from common import COLUMNS, DATA, OUTPUTS, ROOT, STORE, make_orders

ORDERS = make_orders()
N = len(ORDERS)          # 36
LAST = N + 1             # last data row on Data_SAMPLE (header row 1)
D = "Data_SAMPLE"
# Data columns: A order_id B date C region D category E product
# F channel G qty H price I discount J revenue K cost L order_code
R = {c: f"{D}!${chr(65+i)}$2:${chr(65+i)}${LAST}" for i, c in enumerate(COLUMNS)}


def lessons():
    """Python twin of every Excel lesson. Returns OrderedDict."""
    o = ORDERS
    total_rev = sum(x["revenue_pkr"] for x in o)
    total_cost = sum(x["cost_pkr"] for x in o)
    karachi_big = [x for x in o if x["region"] == "Karachi" and x["revenue_pkr"] >= 10000]
    by_rev_desc = sorted(o, key=lambda x: -x["revenue_pkr"])
    cats_first_seen = list(OrderedDict.fromkeys(x["category"] for x in o))
    cat_counts = Counter(x["category"] for x in o)
    exactly_once_cats = [c for c in cats_first_seen if cat_counts[c] == 1]
    regions_sorted = sorted(set(x["region"] for x in o))
    top5 = by_rev_desc[:5]
    page2 = by_rev_desc[5:10]                      # DROP 5, TAKE 5
    split0 = o[0]["order_code"].split("|")
    nov_first_half = [x for x in o if x["order_date"] <= "2026-11-14"]
    nov_second_half = [x for x in o if x["order_date"] > "2026-11-14"]
    gross = total_rev - total_cost
    margin_pct = round(100 * gross / total_rev, 2)
    discounted_example = round(3200 * (100 - 15) / 100)   # LAMBDA DISCOUNTED(3200,15)
    running, run = [], 0
    for x in o:
        run += x["revenue_pkr"]
        running.append(run)
    byrow_profit = [x["revenue_pkr"] - x["cost_pkr"] for x in o]
    bycol_sums = [sum(x["quantity"] for x in o), total_rev, total_cost]
    map_margin = [round(100 * (x["revenue_pkr"] - x["cost_pkr"]) / x["revenue_pkr"], 1)
                  for x in o]
    rev_by_cat = {c: sum(x["revenue_pkr"] for x in o if x["category"] == c)
                  for c in cats_first_seen}
    rev_by_region = {r: sum(x["revenue_pkr"] for x in o if x["region"] == r)
                     for r in regions_sorted}
    return OrderedDict(
        total_revenue=total_rev, total_cost=total_cost, gross_profit=gross,
        margin_pct=margin_pct, orders=N,
        karachi_big_count=len(karachi_big),
        karachi_big_revenue=sum(x["revenue_pkr"] for x in karachi_big),
        karachi_big_ids=[x["order_id"] for x in karachi_big],
        top_order_id=by_rev_desc[0]["order_id"],
        top_order_revenue=by_rev_desc[0]["revenue_pkr"],
        top_product=by_rev_desc[0]["product"],
        bottom_order_revenue=by_rev_desc[-1]["revenue_pkr"],
        unique_categories=cats_first_seen, unique_regions=regions_sorted,
        exactly_once_categories=exactly_once_cats,
        sequence_1_12=list(range(1, 13)),
        top5_ids=[x["order_id"] for x in top5],
        top5_revenue=sum(x["revenue_pkr"] for x in top5),
        page2_ids=[x["order_id"] for x in page2],
        split_example=split0,
        textbefore_example=split0[0], textafter_example="|".join(split0[1:]),
        vstack_rows=len(nov_first_half) + len(nov_second_half),
        first_half_rows=len(nov_first_half), second_half_rows=len(nov_second_half),
        discounted_example=discounted_example,
        reduce_total=run, scan_last=running[-1], scan_first3=running[:3],
        byrow_profit_total=sum(byrow_profit), byrow_max=max(byrow_profit),
        bycol_sums=bycol_sums, map_margin_first=map_margin[0],
        rev_by_cat=rev_by_cat, rev_by_region=rev_by_region,
        karachi_count=sum(1 for x in o if x["region"] == "Karachi"),
        karachi_revenue=sum(x["revenue_pkr"] for x in o if x["region"] == "Karachi"),
        max_revenue=max(x["revenue_pkr"] for x in o),
        total_qty=sum(x["quantity"] for x in o),
    )


L = lessons()

# (sheet, title, business question, plain formula, stored Excel formula,
#  expected header, expected rows, spill note)
def lesson_sheets():
    o = ORDERS
    kb = [x for x in o if x["order_id"] in L["karachi_big_ids"]]
    by_rev = sorted(o, key=lambda x: -x["revenue_pkr"])
    return [
        ("L01_FILTER", "Lesson 1 — FILTER",
         "Which Karachi orders brought in at least PKR 10,000?",
         f'=FILTER({D}!A2:L{LAST},({R["region"]}="Karachi")*({R["revenue_pkr"]}>=10000),"No matching orders")',
         f'=_xlfn._xlws.FILTER({D}!A2:L{LAST},({R["region"]}="Karachi")*({R["revenue_pkr"]}>=10000),"No matching orders")',
         ["order_id", "region", "revenue_pkr"],
         [[x["order_id"], x["region"], x["revenue_pkr"]] for x in kb],
         "Spills one row per match. The if_empty text is the empty-result "
         "guard: without it an empty FILTER returns #CALC!. Blocked spill "
         "range -> #SPILL!."),
        ("L02_SORT", "Lesson 2 — SORT / SORTBY",
         "Rank every order by revenue, biggest first.",
         f'=SORTBY({R["order_id"]},{R["revenue_pkr"]},-1)',
         f'=_xlfn._xlws.SORTBY({R["order_id"]},{R["revenue_pkr"]},-1)',
         ["rank", "order_id", "revenue_pkr"],
         [[i + 1, x["order_id"], x["revenue_pkr"]] for i, x in enumerate(by_rev[:10])],
         "SORT sorts by a column inside the array; SORTBY sorts one array "
         "by another. -1 = descending. Expected table shows top 10 of 36."),
        ("L03_UNIQUE", "Lesson 3 — UNIQUE",
         "Which categories and regions do we actually sell in?",
         f'=SORT(UNIQUE({R["category"]}))',
         f'=_xlfn._xlws.SORT(_xlfn.UNIQUE({R["category"]}))',
         ["unique_category"], [[c] for c in sorted(L["unique_categories"])],
         "UNIQUE keeps first-seen order; wrap in SORT for A-Z. Third "
         "argument TRUE = exactly-once values only (here: none, every "
         "category repeats — see checks)."),
        ("L04_SEQUENCE", "Lesson 4 — SEQUENCE",
         "Generate rank numbers / a date spine without typing them.",
         "=SEQUENCE(12)",
         "=_xlfn.SEQUENCE(12)",
         ["n"], [[n] for n in L["sequence_1_12"]],
         "SEQUENCE(rows,[cols],[start],[step]). SEQUENCE(7,1,TODAY()) is "
         "the classic next-7-days spine. Spills vertically by default."),
        ("L05_TAKE_DROP", "Lesson 5 — TAKE / DROP",
         "Top 5 orders, then page 2 (orders 6-10) for a report.",
         f'=TAKE(SORTBY({R["order_id"]},{R["revenue_pkr"]},-1),5)',
         f'=_xlfn.TAKE(_xlfn._xlws.SORTBY({R["order_id"]},{R["revenue_pkr"]},-1),5)',
         ["top5_order_id"], [[i] for i in L["top5_ids"]],
         "TAKE(array,5) = first 5; DROP(array,5) then TAKE 5 = page 2. "
         "Negative counts take from the end: TAKE(array,-5) = bottom 5."),
        ("L06_TEXT", "Lesson 6 — TEXTSPLIT / TEXTBEFORE / TEXTAFTER",
         "Split the packed order_code 'SS-001|Karachi|Online' into fields.",
         f'=TEXTSPLIT({D}!L2,"|")',
         f'=_xlfn.TEXTSPLIT({D}!L2,"|")',
         ["part"], [[p] for p in L["split_example"]],
         "TEXTSPLIT spills across columns. TEXTBEFORE(code,\"|\") = "
         f"{L['textbefore_example']}; TEXTAFTER(code,\"|\") = "
         f"{L['textafter_example']}. Missing delimiter -> #N/A unless "
         "you pass the if_not_found argument."),
        ("L07_STACK", "Lesson 7 — VSTACK / HSTACK",
         "Stack the two halves of November; add a profit column beside revenue.",
         f'=VSTACK(FILTER({R["order_id"]},{R["order_date"]}<="2026-11-14"),'
         f'FILTER({R["order_id"]},{R["order_date"]}>"2026-11-14"))',
         f'=_xlfn.VSTACK(_xlfn._xlws.FILTER({R["order_id"]},{R["order_date"]}<="2026-11-14"),'
         f'_xlfn._xlws.FILTER({R["order_id"]},{R["order_date"]}>"2026-11-14"))',
         ["stacked_rows"], [[L["vstack_rows"]]],
         f"VSTACK rows = {L['first_half_rows']} + {L['second_half_rows']} = "
         f"{L['vstack_rows']} (all orders back). HSTACK(revenue, revenue-cost) "
         "puts profit beside revenue; mismatched sizes pad with #N/A."),
        ("L08_LET", "Lesson 8 — LET",
         "Gross profit and margin % in one readable formula, ranges named once.",
         f'=LET(rev,SUM({R["revenue_pkr"]}),cost,SUM({R["cost_pkr"]}),'
         f'profit,rev-cost,profit/rev)',
         f'=_xlfn.LET(rev,SUM({R["revenue_pkr"]}),cost,SUM({R["cost_pkr"]}),'
         f'profit,rev-cost,profit/rev)',
         ["measure", "value"],
         [["gross_profit_pkr", L["gross_profit"]], ["margin_pct", L["margin_pct"]]],
         "LET names intermediate values so each range is written once. "
         "Shadowing trap: LET(rev,...,rev,...) redefinition or naming a "
         "variable like a cell reference (A1, R1C1) breaks the formula — "
         "checks cover both. Format the live cell as % in Excel."),
        ("L09_LAMBDA", "Lesson 9 — LAMBDA (named reusable functions)",
         "Define DISCOUNTED(price,pct) once in Name Manager, reuse everywhere.",
         "=LAMBDA(price,pct,ROUND(price*(100-pct)/100,0))(3200,15)",
         "=_xlfn.LAMBDA(price,pct,ROUND(price*(100-pct)/100,0))(3200,15)",
         ["DISCOUNTED(3200,15)"], [[L["discounted_example"]]],
         "In Excel: Formulas > Name Manager > New, name DISCOUNTED, "
         "RefersTo =LAMBDA(price,pct,...). Then =DISCOUNTED(H2,I2) anywhere. "
         "Recursive LAMBDAs must call themselves by their defined name and "
         "need a base-case guard (IF(n<=1,1,...)) or they recurse until "
         "#NUM! — recursion example is read-verified only, not shipped live."),
        ("L10_HELPERS", "Lesson 10 — MAP / REDUCE / SCAN / BYROW / BYCOL",
         "Row margins, running revenue, column totals — no helper columns.",
         f'=SCAN(0,{R["revenue_pkr"]},LAMBDA(acc,v,acc+v))',
         f'=_xlfn.SCAN(0,{R["revenue_pkr"]},_xlfn.LAMBDA(acc,v,acc+v))',
         ["scan_running_revenue_first3"], [[v] for v in L["scan_first3"]],
         f"REDUCE(0,revenue,LAMBDA(a,v,a+v)) = {L['reduce_total']:,}; "
         f"SCAN spills the running total (last = {L['scan_last']:,}); "
         f"BYROW profit max = {L['byrow_max']:,}; BYCOL sums "
         f"(qty, revenue, cost) = {L['bycol_sums']}; MAP margin% first "
         f"row = {L['map_margin_first']}%."),
    ]


def fmt(n):
    return f"{n:,}" if isinstance(n, int) else str(n)


def write_csvs():
    DATA.mkdir(parents=True, exist_ok=True)
    OUTPUTS.mkdir(parents=True, exist_ok=True)
    with open(DATA / "orders_SAMPLE.csv", "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=COLUMNS)
        w.writeheader()
        w.writerows(ORDERS)
    rows = [
        ("01_filter_karachi_big.csv", ["order_id", "region", "revenue_pkr"],
         [[x["order_id"], x["region"], x["revenue_pkr"]] for x in ORDERS
          if x["order_id"] in L["karachi_big_ids"]]),
        ("02_top10_by_revenue.csv", ["rank", "order_id", "revenue_pkr"],
         [[i + 1, x["order_id"], x["revenue_pkr"]] for i, x in
          enumerate(sorted(ORDERS, key=lambda x: -x["revenue_pkr"])[:10])]),
        ("03_unique_categories_regions.csv", ["type", "value"],
         [["category", c] for c in L["unique_categories"]] +
         [["region", r] for r in L["unique_regions"]]),
        ("04_revenue_by_category.csv", ["category", "revenue_pkr"],
         [[c, v] for c, v in L["rev_by_cat"].items()]),
        ("05_revenue_by_region.csv", ["region", "revenue_pkr"],
         [[r, v] for r, v in L["rev_by_region"].items()]),
    ]
    for name, header, data in rows:
        with open(OUTPUTS / name, "w", newline="") as f:
            w = csv.writer(f)
            w.writerow(header)
            w.writerows(data)


def write_workbook():
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    title_f = Font(bold=True, size=14)
    head_f = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="7A4A12")
    wrap = Alignment(wrap_text=True, vertical="top")

    ws = wb.active
    ws.title = "Cover"
    ws.sheet_properties.tabColor = "7A4A12"
    cover = [
        (f"Mini #38 — Excel Dynamic Arrays & LET/LAMBDA Pack", title_f),
        (f"SAMPLE / DEMO data only. {STORE} is a fictional store invented "
         f"for this pack; {N} fictional orders, Nov 2026. Never real client data.", None),
        ("Each lesson sheet: business question, the formula in plain text, "
         "the SAME formula live (Excel 365 spills from the anchor cell), "
         "and the expected result computed independently in Python.", None),
        ("Honest execution note: LibreOffice 24.2.7.2 does not implement "
         "these dynamic-array functions (verified: #NAME?/#VALUE!), so in "
         "LibreOffice the live anchors show errors and the expected tables "
         "are the proof. In Excel 365 the anchors spill and must match the "
         "expected tables. Proof_LO holds classic formulas that LibreOffice "
         "does execute and checks.py verifies.", None),
        (f"Headline: revenue PKR {fmt(L['total_revenue'])}, gross profit "
         f"PKR {fmt(L['gross_profit'])} ({L['margin_pct']}% margin), "
         f"top order {L['top_order_id']} PKR {fmt(L['top_order_revenue'])}.", None),
    ]
    for i, (text, font) in enumerate(cover, start=1):
        c = ws.cell(row=i, column=1, value=text)
        c.alignment = wrap
        if font:
            c.font = font
        ws.row_dimensions[i].height = 42
    ws.column_dimensions["A"].width = 110

    ws = wb.create_sheet(D)
    ws.append(COLUMNS)
    for c in ws[1]:
        c.font, c.fill = head_f, head_fill
    for i, x in enumerate(ORDERS, start=2):
        row = [x[c] for c in COLUMNS]
        ws.append(row)
        # revenue/cost as live classic formulas (LibreOffice-executable)
        ws.cell(row=i, column=10, value=f"=ROUND(G{i}*H{i}*(100-I{i})/100,0)")
        ws.cell(row=i, column=11, value=f"=G{i}*{x['cost_pkr'] // x['quantity']}")
    widths = [10, 12, 11, 11, 20, 9, 9, 13, 12, 13, 11, 26]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:L{LAST}"

    for sheet, title, question, plain, stored, header, rows, note in lesson_sheets():
        ws = wb.create_sheet(sheet)
        ws.column_dimensions["A"].width = 34
        ws.column_dimensions["B"].width = 30
        ws.column_dimensions["C"].width = 30
        ws.column_dimensions["D"].width = 30
        ws["A1"] = title
        ws["A1"].font = title_f
        ws["A2"] = f"Business question: {question}"
        ws["A3"] = "Formula (plain text):"
        ws["A4"] = plain
        ws["A4"].data_type = "s"  # plain-text display, not a live formula
        ws["A5"] = ("Live Excel 365 formula in B5 (spills from there; "
                    "keep the spill range empty or Excel shows #SPILL!). "
                    "LibreOffice 24.2 shows #NAME? here — expected table below is the proof.")
        ws["B5"] = stored
        ws["A6"] = "Expected result (Python twin, SAMPLE data):"
        for j, h in enumerate(header, start=1):
            c = ws.cell(row=7, column=j, value=h)
            c.font, c.fill = head_f, head_fill
        for i, row in enumerate(rows, start=8):
            for j, v in enumerate(row, start=1):
                ws.cell(row=i, column=j, value=v)
        note_row = 8 + len(rows) + 1
        ws.cell(row=note_row, column=1, value=f"Spill / edge note: {note}")
        for r in (2, 4, note_row):
            ws.cell(row=r, column=1).alignment = wrap
            ws.row_dimensions[r].height = 45
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        # row 5 NOT merged: B5 holds the live formula anchor
        ws.cell(row=5, column=1).alignment = wrap
        ws.row_dimensions[5].height = 75

    ws = wb.create_sheet("Proof_LO")
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 60
    ws["A1"] = "Classic-formula proof (executed by LibreOffice in checks.py)"
    ws["A1"].font = title_f
    proof = [
        ("total_revenue", f"=SUM({R['revenue_pkr']})", L["total_revenue"]),
        ("total_cost", f"=SUM({R['cost_pkr']})", L["total_cost"]),
        ("gross_profit", f"=SUM({R['revenue_pkr']})-SUM({R['cost_pkr']})", L["gross_profit"]),
        ("karachi_orders", f'=COUNTIF({R["region"]},"Karachi")', L["karachi_count"]),
        ("karachi_revenue", f'=SUMIF({R["region"]},"Karachi",{R["revenue_pkr"]})', L["karachi_revenue"]),
        ("max_revenue", f"=MAX({R['revenue_pkr']})", L["max_revenue"]),
        ("total_quantity", f"=SUM({R['quantity']})", L["total_qty"]),
        ("order_count", f"=COUNTA({R['order_id']})", N),
    ]
    ws.append([])  # row 2 blank spacer after title row handling below
    r = 3
    for name, formula, expected in proof:
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=2, value=formula)
        ws.cell(row=r, column=3, value=f"expected {expected}")
        r += 1

    ws = wb.create_sheet("Guide")
    ws.column_dimensions["A"].width = 110
    guide_lines = [
        "Dynamic arrays in one page (SAMPLE pack — see docs/cheatsheet.md)",
        "Spill: one formula in the anchor cell fills neighbouring cells. "
        "Reference the whole spill with anchor# (e.g. B5#).",
        "#SPILL!: something blocks the spill range — clear those cells; "
        "merged cells and Tables also block spills.",
        "#CALC!: FILTER matched nothing and no if_empty was given.",
        "LET: name once, reuse; names must not look like cell references.",
        "LAMBDA: define in Name Manager to reuse; recursion needs a "
        "base-case guard and calls itself by its defined name.",
        "Version need: Microsoft 365 / Excel 2021+ for FILTER/SORT/UNIQUE/"
        "SEQUENCE/LET/LAMBDA; TEXTSPLIT/VSTACK/TAKE/DROP/MAP family is "
        "Microsoft 365. LibreOffice 24.2 does not execute them (verified).",
    ]
    for i, line in enumerate(guide_lines, start=1):
        c = ws.cell(row=i, column=1, value=line)
        c.alignment = wrap
        ws.row_dimensions[i].height = 36
    ws["A1"].font = title_f

    path = OUTPUTS / "excel_dynamic_arrays_let_lambda_SAMPLE.xlsx"
    wb.save(path)
    return path


def write_charts():
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    for name, data, title in [
        ("chart_revenue_by_category.png", L["rev_by_cat"], "Revenue by category (SAMPLE)"),
        ("chart_revenue_by_region.png", L["rev_by_region"], "Revenue by region (SAMPLE)"),
    ]:
        fig, ax = plt.subplots(figsize=(7, 4))
        ax.bar(list(data), list(data.values()), color="#7A4A12")
        ax.set_title(f"{title} — {STORE}")
        ax.set_ylabel("PKR")
        for i, v in enumerate(data.values()):
            ax.text(i, v, f"{v:,}", ha="center", va="bottom", fontsize=9)
        fig.tight_layout()
        fig.savefig(OUTPUTS / name, dpi=150)
        plt.close(fig)


def write_guide_pdf():
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.platypus import (Paragraph, SimpleDocTemplate, Spacer,
                                    Table, TableStyle)
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet

    styles = getSampleStyleSheet()
    story = [Paragraph("Mini #38 — Excel Dynamic Arrays &amp; LET/LAMBDA Guide",
                       styles["Title"]),
             Paragraph(f"SAMPLE / DEMO data only — {STORE}, a fictional store, "
                       f"{N} fictional orders (Nov 2026). Expected results are "
                       "computed by the Python twin in src/build.py; the live "
                       "formulas need Excel 365 (LibreOffice 24.2 does not "
                       "execute them — verified, see README).", styles["BodyText"]),
             Spacer(1, 6 * mm)]
    for sheet, title, question, plain, stored, header, rows, note in lesson_sheets():
        story.append(Paragraph(title, styles["Heading2"]))
        story.append(Paragraph(f"<b>Question:</b> {question}", styles["BodyText"]))
        story.append(Paragraph(f"<b>Formula:</b> <font face='Courier' size='8'>{plain}</font>",
                               styles["BodyText"]))
        data = [header] + [[str(v) for v in row] for row in rows[:6]]
        t = Table(data, hAlign="LEFT")
        t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#7A4A12")),
                               ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                               ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                               ("FONTSIZE", (0, 0), (-1, -1), 9)]))
        story += [Spacer(1, 2 * mm), t, Spacer(1, 2 * mm),
                  Paragraph(note, styles["BodyText"]), Spacer(1, 4 * mm)]
    doc = SimpleDocTemplate(str(OUTPUTS / "dynamic_arrays_guide.pdf"),
                            pagesize=A4, topMargin=15 * mm, bottomMargin=15 * mm)
    doc.build(story)


def check_count():
    p = OUTPUTS / "checks_result.json"
    if p.exists():
        return json.loads(p.read_text())["checks"]
    return None


def write_docs():
    cc = check_count()
    cc_text = f"{cc} checks, 0 failures" if cc else "run src/checks.py"
    readme = f"""# Mini #38 — Excel Dynamic Arrays & LET/LAMBDA Pack

**SAMPLE / DEMO data only.** {STORE} is a fictional store I invented
for this pack (name checked against my earlier minis — not reused).
{N} fictional orders, Nov 2026. Never claimed as real client work.

Modern Excel in one pack: FILTER, SORT/SORTBY, UNIQUE, SEQUENCE,
TAKE/DROP, TEXTSPLIT/TEXTBEFORE/TEXTAFTER, VSTACK/HSTACK, LET,
LAMBDA named functions, and MAP/REDUCE/SCAN/BYROW/BYCOL — 10 lessons,
each with a business question, the formula, a live Excel 365 formula
in the workbook, and the expected result computed independently in
Python from the SAMPLE data.

## Headline numbers (verified, SAMPLE data)

| Measure | Value |
|---|---|
| Orders | {N} |
| Total revenue (PKR) | **{fmt(L['total_revenue'])}** |
| Total cost (PKR) | {fmt(L['total_cost'])} |
| Gross profit (PKR) | **{fmt(L['gross_profit'])}** ({L['margin_pct']}% margin) |
| Top order | {L['top_order_id']} — {L['top_product']}, PKR {fmt(L['top_order_revenue'])} |
| Top 5 orders revenue (PKR) | {fmt(L['top5_revenue'])} ({', '.join(L['top5_ids'])}) |
| Karachi orders ≥ PKR 10,000 (FILTER) | {L['karachi_big_count']} orders, PKR {fmt(L['karachi_big_revenue'])} |
| Unique categories / regions | {len(L['unique_categories'])} / {len(L['unique_regions'])} |
| DISCOUNTED(3200, 15) LAMBDA | PKR {fmt(L['discounted_example'])} |
| REDUCE / SCAN last (PKR) | {fmt(L['reduce_total'])} / {fmt(L['scan_last'])} |

## The 10 lessons

1. **FILTER** — Karachi orders ≥ PKR 10,000, with if_empty guard.
2. **SORT / SORTBY** — rank all {N} orders by revenue.
3. **UNIQUE** — categories/regions actually sold in; exactly-once mode.
4. **SEQUENCE** — rank numbers and date spines without typing.
5. **TAKE / DROP** — top 5, then page 2 (orders 6–10).
6. **TEXTSPLIT / TEXTBEFORE / TEXTAFTER** — unpack `SS-001|Karachi|Online`.
7. **VSTACK / HSTACK** — stack November halves ({L['first_half_rows']} + {L['second_half_rows']} = {L['vstack_rows']} rows); profit beside revenue.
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

- **{cc_text}** (`src/checks.py`): every headline number recomputed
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
| `data/orders_SAMPLE.csv` | SAMPLE source data ({N} orders) |
| `src/build.py` / `src/common.py` | Builder + deterministic SAMPLE generator |
| `src/checks.py` | Independent verification |
| `docs/cheatsheet.md` | One-page function reference |

## Limits

SAMPLE data only; one fictional store, one month. Dynamic-array
formulas are read-verified + Python-twinned, not executed in Excel
here (see execution status). No Power Query / PivotTable content —
that is Mini #11 / Mini #17 territory.
"""
    (ROOT / "README.md").write_text(readme)

    doc = f"""# Mini #38 — Documentation

SAMPLE data only (fictional {STORE}). Built 26 Dec 2026.
Local build; publishing is a separate step.

## Layout

- `src/common.py` — paths + deterministic SAMPLE generator ({N} orders,
  pattern-based, no RNG; revenue = qty*price*(100-discount)/100 whole PKR).
- `src/build.py` — Python twin of all 10 lessons; writes CSVs, workbook
  (live `_xlfn` Excel 365 formulas + expected tables), charts, guide PDF,
  README (numbers injected from the twin, never hand-typed).
- `src/checks.py` — independent recomputation from the CSV (does not
  import the lesson twin), workbook cell assertions, LibreOffice recalc
  of classic formulas, README number assertions, edge cases.
- `docs/cheatsheet.md` — one-page reference.

## Data model

`orders_SAMPLE.csv` ({N} rows): {', '.join(COLUMNS)}.
`order_code` packs `order_id|region|channel` for the TEXT lesson.
Categories: {', '.join(L['unique_categories'])}.
Regions: {', '.join(L['unique_regions'])}.

## Execution honesty

LibreOffice 24.2.7.2 (this machine) returns #NAME?/#VALUE! for every
dynamic-array/LET/LAMBDA function in this pack — probed 26 Dec 2026
with plain, `_xlfn`, `_xlfn._xlws` and array-formula forms. So:
classic formulas are executed and compared; dynamic formulas are
read-verified against Microsoft's documented syntax and their expected
outputs are proven by the Python twin. In Excel 365 the anchors spill.

## Headline numbers

Revenue PKR {fmt(L['total_revenue'])}; cost PKR {fmt(L['total_cost'])};
gross profit PKR {fmt(L['gross_profit'])} ({L['margin_pct']}%);
top order {L['top_order_id']} PKR {fmt(L['top_order_revenue'])};
Karachi ≥10k FILTER: {L['karachi_big_count']} orders /
PKR {fmt(L['karachi_big_revenue'])}.
"""
    (ROOT / "DOCUMENTATION.md").write_text(doc)

    (DATA / "README.md").write_text(f"""# Data dictionary — Mini #38 (SAMPLE)

{STORE} is fictional; all {N} orders are invented SAMPLE data.

| Column | Meaning |
|---|---|
| order_id | SS-001 … SS-{N:03d} |
| order_date | Nov 2026 |
| region | {', '.join(L['unique_regions'])} |
| category | {', '.join(L['unique_categories'])} |
| product | 8 SAMPLE products, 2 per category |
| channel | Online / Retail |
| quantity, unit_price_pkr, discount_pct | order inputs |
| revenue_pkr | quantity * unit_price * (100 - discount) / 100 |
| cost_pkr | quantity * unit cost |
| order_code | order_id\\|region\\|channel (packed for TEXTSPLIT lesson) |
""")

    (ROOT / "docs" / "cheatsheet.md").write_text("""# Dynamic arrays & LET/LAMBDA — cheatsheet (Mini #38, SAMPLE pack)

| Function | Shape | Remember |
|---|---|---|
| FILTER(array, include, [if_empty]) | rows matching a condition | no match + no if_empty = #CALC! |
| SORT(array, [col], [order]) | sorted array | order -1 = descending |
| SORTBY(array, by, [order], ...) | sort by another array | multi-key supported |
| UNIQUE(array, [by_col], [exactly_once]) | distinct values | first-seen order; wrap in SORT for A-Z |
| SEQUENCE(rows, [cols], [start], [step]) | number grid | date spines: SEQUENCE(7,1,TODAY()) |
| TAKE / DROP(array, rows, [cols]) | first/last slice | negative = from the end |
| TEXTSPLIT(text, col_delim, [row_delim]) | split to grid | spills across columns |
| TEXTBEFORE / TEXTAFTER(text, delim) | one side of a delimiter | missing delim = #N/A |
| VSTACK / HSTACK(a, b, ...) | join arrays | size mismatch pads #N/A |
| LET(name, value, ..., result) | named intermediates | names must not look like cell refs |
| LAMBDA(params, calc) | reusable function | define in Name Manager; recursion needs base case |
| MAP(array, LAMBDA) | transform each value | |
| REDUCE(init, array, LAMBDA(acc,v)) | fold to one value | |
| SCAN(init, array, LAMBDA(acc,v)) | running fold, spills | last cell = REDUCE result |
| BYROW / BYCOL(array, LAMBDA) | per-row / per-column result | |

Spill rules: anchor# = whole spill; blocked range = #SPILL!;
merged cells and Tables block spills. Needs Excel 2021+/Microsoft 365
(TEXTSPLIT/VSTACK/TAKE/MAP family: Microsoft 365).
""")

    (ROOT / "requirements.txt").write_text(
        "openpyxl==3.1.2\nmatplotlib==3.6.3\nreportlab==5.0.1\n")
    (ROOT / ".gitignore").write_text("__pycache__/\n*.db\noutputs/checks_result.json\n")

    summary = {k: v for k, v in L.items()}
    (OUTPUTS / "summary.json").write_text(json.dumps(summary, indent=2))
    (OUTPUTS / "SUMMARY.md").write_text(
        f"# Mini #38 summary (SAMPLE)\n\n{N} orders, revenue PKR "
        f"{fmt(L['total_revenue'])}, gross profit PKR {fmt(L['gross_profit'])} "
        f"({L['margin_pct']}%), top order {L['top_order_id']} "
        f"PKR {fmt(L['top_order_revenue'])}. Checks: {cc_text}.\n")


def main():
    write_csvs()
    path = write_workbook()
    write_charts()
    write_guide_pdf()
    write_docs()
    print(f"Built Mini #38: {N} SAMPLE orders, revenue PKR {fmt(L['total_revenue'])}, "
          f"workbook {path.name}")


if __name__ == "__main__":
    main()
