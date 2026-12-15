#!/usr/bin/env python3
"""Write one spreadsheet-formula guide to entry.txt (deterministic, stdlib)."""
import os

ENTRY = """Excel 365: one-cell pivot — category totals + counts, auto-updating
Paste in D1; keep D:F clear below/right:
=LET(c,A2:A1000,a,B2:B1000,u,SORT(UNIQUE(FILTER(c,c<>""))),HSTACK(u,MAP(u,LAMBDA(x,SUMIFS(a,c,x))),MAP(u,LAMBDA(x,COUNTIF(c,x)))))
A1=Category, B1=Amount, data A2:B1000.
Example (A|B) -> result (D|E|F):
Food|12 -> Food|20|2
Rent|800 -> Rent|700|2
Food|8 -> Travel|50|1
Travel|50
Rent|-100
When to use: month-end expenses/sales — skip building/refreshing a PivotTable or dragging SUMIF/COUNTIF down for each new category; add rows in A2:B1000 and the sorted summary rebuilds itself.
Error checklist:
- #SPILL!: something sits in D:F; clear it.
- #NAME?: not Excel 365 (LET/UNIQUE/MAP missing); update.
- Total too low/0: B amounts stored as text (leading '); retype as numbers.
- Row missing: blank A is ignored by FILTER; fill it. 'Food' vs 'Food ' are separate; standardize spelling/spaces.
- Rows past 1000 missed: extend A and B ranges equally."""


def main() -> None:
    out_dir = os.environ.get("MAKEFUN_OUTPUT_DIR") or "/output"
    os.makedirs(out_dir, exist_ok=True)
    with open(os.path.join(out_dir, "entry.txt"), "w", encoding="utf-8") as f:
        f.write(ENTRY)


if __name__ == "__main__":
    main()
