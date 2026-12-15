"""Write the one-formula guide to /output/entry.txt (gate: 1-1000 chars)."""

import os

ENTRY = """Find every unpaid invoice in one cell (Excel 365)
Paste in E2; it spills down alone:
=SORT(UNIQUE(FILTER(TRIM(A2:A1000),(TRIM(A2:A1000)<>"")*ISNA(XMATCH(TRIM(A2:A1000),TRIM(C2:C1000))))))

When: month-end reconciliation. Skip Ctrl-F per ID and the VLOOKUP helper + filter + dedupe + sort over thousands of rows: each invoice in A with no match in payments C, once, A-Z, live as payments land.

Example (headers row 1):
A Invoice | C Paid | E Result
INV-101 | INV-102 | INV-101
INV-102 | INV-104 | INV-103
INV-103 | |
INV-102 | |
(blank) | |
Paid/duplicate INV-102, stray INV-104, blank drop out.

Error checklist:
- #SPILL!: clear below E2; only E2 holds the formula.
- #CALC!: no match - all paid, or a range is wrong.
- False unpaid: text "00123" is not number 123; store both lists alike. Stray spaces are trimmed for you.
- Rows missing: past row 1000 raise both 1000s together; headers stay out (row 2 start) or one shows unpaid.
- #NAME?: needs Excel 365/2021+ (FILTER/XMATCH/UNIQUE spill).
"""


def main() -> None:
    text = ENTRY.strip() + "\n"
    assert 1 <= len(text) <= 1000, len(text)
    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8") as fh:
        fh.write(text)


if __name__ == "__main__":
    main()
