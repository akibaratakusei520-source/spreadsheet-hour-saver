"""One Spreadsheet Formula That Saves an Hour.

Writes entry.txt: a single Excel 365 formula that lists everything in
one list that is missing from another, with a tiny example table, a
when-to-use line and an error checklist (under the 1000-character cap).
"""
import os

ENTRY = """THE FORMULA (Excel 365, paste anywhere; results spill down)
=FILTER(A2:A100,(A2:A100<>"")*ISNA(MATCH(A2:A100,C2:C100,0)))

WHAT IT DOES
Lists every value in A missing from C: unpaid invoices, missing
submissions, uncounted SKUs. No helper column, no eyeballing 500 rows.

EXAMPLE
A expected   C received   Result
INV-101      INV-102      INV-101
INV-102      INV-104      INV-103
INV-103                   INV-105
INV-104
INV-105

WHEN TO USE IT
Whenever two lists should match and you need the gaps: reconciliations,
missing forms, stock counts, RSVPs.

ERROR CHECKLIST
- #CALC! = no gaps, all matched. Wrap: IFERROR(formula,"All matched").
- "101" (text) never matches 101 (number): VALUE/TEXT both sides alike.
- Trailing spaces break MATCH: TRIM the source lists first.
- Ranges must cover the whole list, or values below row 100 look missing.
- Duplicates in A repeat: wrap in UNIQUE(...) to dedupe.
- Needs Microsoft 365 / Excel 2021+; old Excel has no FILTER.
"""


def main() -> None:
    out_dir = os.environ.get("MAKEFUN_OUTPUT_DIR", "/output")
    os.makedirs(out_dir, exist_ok=True)
    assert 1 <= len(ENTRY) <= 1000, len(ENTRY)
    with open(os.path.join(out_dir, "entry.txt"), "w", encoding="utf-8") as fh:
        fh.write(ENTRY)


if __name__ == "__main__":
    main()
