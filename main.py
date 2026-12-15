import os

ENTRY = """Excel 365: duplicate-payment audit, one cell
A=invoice ID, B=vendor, C=amount (rows 2-999):
=IFERROR(LET(i,A2:A999,c,C2:C999,u,UNIQUE(FILTER(i,i<>"")),d,FILTER(u,MAP(u,LAMBDA(k,COUNTIF(i,k)>1))),SORT(HSTACK(d,MAP(d,LAMBDA(k,COUNTIF(i,k))),MAP(d,LAMBDA(k,SUMIF(i,k,c))),MAP(d,LAMBDA(k,SUMIF(i,k,c)-XLOOKUP(k,i,c)))),4,-1)),"No duplicates")
In A|B|C:
AP1|Acme|120
AP2|Globex|100
AP3|Cy|75
AP1|Acme|120
AP2|Globex|100
AP2|Globex|100
AP4|Dee|40
Spills ID|times|total|extra over 1st:
AP2|3|300|200
AP1|2|240|120
When to use: month-end AP/bank audit - repeated IDs ranked by refund to chase, not an hour eyeballing rows.
Errors:
- Text amounts: SUMIF skips them, totals read low - convert to numbers.
- Mixed ID types/lost leading zeros break XLOOKUP: format A as text pre-import.
- Blank amount counts as a charge, adds 0: fill/delete the row.
- Rows past 999 invisible: extend both ranges together.
- #SPILL!: clear 4 columns below/right.
- Legit split payments flag too: check before chasing.
"""


def main() -> None:
    os.makedirs("/output", exist_ok=True)
    path = "/output/entry.txt"
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(ENTRY)
    os.chmod(path, 0o644)


if __name__ == "__main__":
    main()
