#!/usr/bin/env python3
"""Stop the Double Payment: one Excel 365 formula guide.

Writes the entry text (formula + example + when-to-use + traps) to
entry.txt. Deterministic: no network, randomness, or clock.
"""

import os

TEXT = """STOP THE DOUBLE PAYMENT — Excel 365
Paste in E2; A=Vendor B=Amount C=Date, rows 2:1001:
=IFERROR(FILTER(A2:C1001,(A2:A1001<>"")*(COUNTIFS(A2:A1001,A2:A1001,B2:B1001,B2:B1001,C2:C1001,C2:C1001)>1)),"No duplicates")
Spills every row whose vendor+amount+date repeats: one invoice paid twice.
Example (Vendor | Amount | Date):
Acme | 1200 | 2026-12-01
Beta | 340 | 2026-12-02
Acme | 1200 | 2026-12-01
Acme | 1200 | 2026-12-08
Returns both Acme 1200 2026-12-01 rows; 12-08 stays out: same money, new day = new bill.
Use when: before a payment run over hundreds of rows — replaces sorting, helper columns and an hour of eyeballing, while you can still stop the money.
Traps: text "1,200" never matches 1200, text dates never match real dates: retype as values. "Acme " ≠ "Acme": TRIM vendors. Blank amount/date rows flag each other: fill or delete. Extend all four 1001s together. #SPILL! = clear cells under E2. Genuine same-day twins flag too: check invoice numbers before voiding."""


def main() -> None:
    assert 1 <= len(TEXT) <= 1000, f"length {len(TEXT)} outside 1..1000"
    for marker in ("Excel 365", "FILTER", "COUNTIFS", "Example",
                   "Use when:", "Traps:", "No duplicates"):
        assert marker in TEXT, f"missing marker: {marker}"
    # Read-back self-check: replay the example table through the same
    # rule the formula encodes (vendor+amount+date count > 1, vendor
    # non-blank) and confirm the stated result, near-miss included.
    from collections import Counter

    rows = [tuple(part.strip() for part in line.split("|"))
            for line in TEXT.splitlines()
            if " | " in line and not line.startswith("Example")]
    assert len(rows) == 4, rows
    counts = Counter(rows)
    flagged = [row for row in rows if row[0] and counts[row] > 1]
    assert flagged == [("Acme", "1200", "2026-12-01")] * 2, flagged
    out = os.environ.get("OUTPUT_DIR", "/output")
    os.makedirs(out, exist_ok=True)
    path = os.path.join(out, "entry.txt")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(TEXT)
    print(f"wrote {path}: {len(TEXT)} characters")


if __name__ == "__main__":
    main()
