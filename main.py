"""Entry for make.fun bounty: One Spreadsheet Formula That Saves an Hour.

Writes the entry text to /output/entry.txt (UTF-8, 1-1000 characters).
ENTRY_OUT overrides the path for local testing only.
"""

import os

ENTRY = """One formula: raw dump in, summary table out (Sheets/Excel 365). Paste in E2; A=date, B=category, C=amount:

=LET(data,A2:C1000,key,INDEX(data,,2),u,UNIQUE(FILTER(key,key<>"")),HSTACK(u,MAP(u,LAMBDA(k,SUMIF(key,k,INDEX(data,,3))))))

It spills one row per category with its total, auto-updating as rows arrive. No pivot to rebuild, no helper columns, no dragging formulas.

Example (B,C): Food 42 / Travel 18 / Food 27 / Rent 900 / Travel 22 / Food 15. Output: Food 84, Travel 40, Rent 900.

When to use: expense/invoice exports, CRM dumps, logs - anywhere you rebuild the same pivot when fresh data lands.

Error checklist:
- #CALC!/blank: range misses data, or INDEX columns don't match your layout.
- Totals doubled: range overlaps output or includes headers; start below header.
- Amounts ignored: imported as text; fix import or wrap with VALUE().
- "Food " vs "Food" split: trailing spaces; TRIM on import.
- Older Excel: LET/MAP/LAMBDA need 365; fallback =SUMIF($B$2:$B$1000,E2,$C$2:$C$1000).
"""


def main() -> None:
    out = os.environ.get("ENTRY_OUT", "/output/entry.txt")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8") as f:
        f.write(ENTRY)


if __name__ == "__main__":
    main()
