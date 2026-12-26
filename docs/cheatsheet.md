# Dynamic arrays & LET/LAMBDA — cheatsheet (Mini #38, SAMPLE pack)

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
