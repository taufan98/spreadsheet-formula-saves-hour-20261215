#!/usr/bin/env python3
"""Write one spreadsheet-formula guide to entry.txt (deterministic, stdlib)."""
import os

ENTRY = """Excel 365 one-cell pivot: category totals+counts, auto
Paste in D1 only (no fill-down); keep D:F below/right empty:
=LET(c,A2:A1000,a,B2:B1000,u,SORT(UNIQUE(FILTER(c,c<>""))),HSTACK(u,MAP(u,LAMBDA(x,SUMIFS(a,c,x))),MAP(u,LAMBDA(x,COUNTIF(c,x)))))
A1=Category, B1=Amount, data A2:B1000; result D=Category, E=Total, F=Count, A-Z.
Example (A|B) -> result (D|E|F):
Food|12 -> Food|20|2
Rent|800 -> Rent|700|2
Food|8 -> Travel|50|1
Travel|50
Rent|-100
When to use: month-end expenses/sales — no PivotTable refresh or SUMIF drag-down for new categories; add rows, summary rebuilds (refunds net in).
Error checklist:
- #SPILL!: value in D:F spill area; clear it.
- #NAME?: not Excel 365 (LET/UNIQUE/MAP missing); update.
- #CALC!: A2:A1000 all blank; add a category row.
- Total low/0: B stored as text (leading '); retype as numbers.
- Split/missing category: blank A ignored; 'Food' vs 'Foods' separate — standardize names.
- Rows past 1000 missed: extend both ranges equally (A5000/B5000)."""


def main() -> None:
    out_dir = os.environ.get("MAKEFUN_OUTPUT_DIR") or "/output"
    os.makedirs(out_dir, exist_ok=True)
    with open(os.path.join(out_dir, "entry.txt"), "w", encoding="utf-8") as f:
        f.write(ENTRY)


if __name__ == "__main__":
    main()
