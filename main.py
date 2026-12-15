"""Write the spreadsheet-formula entry text to /output/entry.txt.

The gate wants UTF-8 text of 1 to 1000 characters, not only white
space, so the text is checked against that cap before writing, and
the file lands via a same-directory rename with mode 0644 (the
grader reads output as a different user).
"""

import os
import tempfile

TEXT = """THE MISSING-NAMES LIST - Google Sheets / Excel 365
One cell spills the sorted names in A absent from B: no helper
column, no VLOOKUP dragged down 1,000 rows, no weekly re-filter.

=IFERROR(SORT(UNIQUE(FILTER(A2:A1000,A2:A1000<>"",ISNA(MATCH(A2:A1000,B2:B1000,0))))),"All present")

A Expected | B Arrived -> spills:
Ada | Ben    Ada
Ben | Dee    Cid
Cid |        Eli
Dee |
Eli |

When: chasing who has not submitted, paid or RSVP'd; it updates
itself as B grows.

Error checklist:
- Nobody missing gives "All present" (the IFERROR; bare FILTER
  shows #N/A in Sheets, #CALC! in Excel).
- Text "001" never matches number 1: format both columns alike,
  or run IDs through VALUE.
- "Ada " is not "Ada": trailing spaces break matches (case does
  not) - TRIM pasted lists.
- Rows past 1000 are invisible: raise both 1000s, keeping the
  A-ranges equal height.
- Duplicates in A show once (UNIQUE); drop it for one line per
  row. Pre-365 Excel lacks these functions - use Sheets.
"""


def main():
    if not 1 <= len(TEXT) <= 1000 or not TEXT.strip():
        raise SystemExit("entry text outside the 1-1000 character gate")
    out_dir = os.environ.get("MAKEFUN_OUTPUT_DIR") or "/output"
    os.makedirs(out_dir, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=out_dir, prefix=".entry-")
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(TEXT)
        os.chmod(tmp, 0o644)
        os.replace(tmp, os.path.join(out_dir, "entry.txt"))
    except BaseException:
        if os.path.exists(tmp):
            os.unlink(tmp)
        raise


if __name__ == "__main__":
    main()
