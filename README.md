# Excel Formula Check - Lite

A tiny, read-only Excel error scanner in one Python file. Point it at an `.xlsx`
workbook and it lists every cell holding a basic Excel error (`#REF!`, `#DIV/0!`,
`#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`) plus any typed-in number that looks like a
hard-coded total.

No uploads, no account, no telemetry. The workbook is opened read-only and is never
modified.

---

## What it does

- **Finds basic error cells.** Literal error values in cells, plus formulas whose
  text contains a broken reference such as `=SUM(#REF!B5:B9)`.
- **Reads cached errors too.** When a file was last saved by Excel, its stored error
  results (for example a `#DIV/0!` left behind by a formula) are reported as well.
- **Flags suspected hard-coded totals.** A typed number (not a formula) in a row whose
  label, or a column whose header, contains a total keyword
  (`total`, `subtotal`, `sub-total`, `grand total`, `sum`, `overall`).
- **Clean output.** Readable text by default; `--json` gives a machine-readable report;
  `--out PATH` writes the report to a file at the same time.
- **Script-friendly exit codes.** `0` = no error cells, `1` = error cell(s) found,
  `2` = the workbook could not be read.

## Quickstart

```bash
python3 -m pip install openpyxl
python3 check_errors_lite.py sample_broken_demo.xlsx
```

Other ways to call it:

```bash
python3 check_errors_lite.py sample_broken_demo.xlsx --json
python3 check_errors_lite.py book.xlsx --json --out report.json
```

## Sample output

This is the real output of the quickstart command above on the included
`sample_broken_demo.xlsx` (a synthetic workbook whose seeded errors are intentional):

```text
Excel Formula Check - Lite v1.0.0  (read-only scan)
File: sample_broken_demo.xlsx

Sheets scanned: 3    Non-empty cells scanned: 80

ERROR CELLS: 8
  #REF!    2
  #DIV/0!  2
  #VALUE!  1
  #NAME?   1
  #N/A     1
  #NUM!    1

  Sheet          Cell  Error    Source       Detail
  -------------  ----  -------  -----------  ---------------------------
  Budget         B12   #DIV/0!  error_value  literal error value in cell
  Budget         B14   #REF!    formula      =SUM(#REF!B5:B9)
  Error Gallery  B5    #REF!    error_value  literal error value in cell
  Error Gallery  B6    #DIV/0!  error_value  literal error value in cell
  Error Gallery  B7    #VALUE!  error_value  literal error value in cell
  Error Gallery  B8    #NAME?   error_value  literal error value in cell
  Error Gallery  B9    #N/A     error_value  literal error value in cell
  Error Gallery  B10   #NUM!    error_value  literal error value in cell

HARDCODED TOTAL SUSPECTS: 2
  Sheet   Cell  Value  Label (cell)
  ------  ----  -----  -----------------------------
  Budget  E9    7210   Total (A9)
  Budget  E16   8000   Total incl. contingency (A16)

Result: 8 error cell(s) and 2 hardcoded total suspect(s).
```

The `Source` column tells you where the match came from:

| Source | Meaning |
|---|---|
| `error_value` | A literal error value stored in the cell |
| `formula` | The formula text contains an error token (e.g. a deleted sheet reference) |
| `cached_value` | The last calculated result stored in the file is an error |

### JSON output (shape)

```json
{
  "tool": "excel-formula-check-lite",
  "version": "1.0.0",
  "file": "sample_broken_demo.xlsx",
  "sheets_scanned": ["Budget", "Error Gallery", "Demo Notes"],
  "cells_scanned": 80,
  "error_cell_count": 8,
  "error_counts_by_type": {"#REF!": 2, "#DIV/0!": 2, "#VALUE!": 1, "#NAME?": 1, "#N/A": 1, "#NUM!": 1},
  "error_cells": [
    {"sheet": "Budget", "cell": "B12", "error": "#DIV/0!", "source": "error_value", "formula": null, "detail": "literal error value in cell"}
  ],
  "hardcoded_total_count": 2,
  "hardcoded_total_cells": [
    {"sheet": "Budget", "cell": "E9", "value": 7210, "label": "Total", "label_cell": "A9", "matched": "row_label"}
  ],
  "total_issues": 10
}
```

## Included files

| File | Purpose |
|---|---|
| `check_errors_lite.py` | The scanner (single file, Python 3.9+, `openpyxl` only) |
| `sample_broken_demo.xlsx` | Synthetic demo workbook with intentional errors |
| `README.md` | This file |
| `LICENSE` | MIT License |
| `.gitignore` | Ignores Python caches and OS clutter |

## Requirements

- Python 3.9 or newer
- `openpyxl` (tested with 3.1.5): `python3 -m pip install openpyxl`
- Any operating system (Windows, macOS, Linux). Only `.xlsx` files are accepted.

## How detection works (short version)

1. The workbook is opened twice, read-only: once for formulas and cell values, once for
   the cached results Excel saved from its last calculation.
2. Every non-empty cell is checked for the six error tokens, and formulas are checked for
   the same tokens (text inside quotes in a formula is ignored).
3. A typed number is flagged as a hard-coded total suspect when the nearest text cell to
   its left in the same row, or the nearest text cell above it in the same column, contains
   a total keyword.

This is a heuristic, not a verdict. Treat hard-coded total suspects as a prompt to look at
the cell, not as a guaranteed bug.

## Limitations / What's NOT included

The Lite edition only reports. It never repairs anything, and it covers a deliberately
small slice of formula auditing. The full paid **Excel Formula Audit & Repair Agent Kit**
adds the rest of the pipeline:

- **Lossless XML patching**: fix formulas at the XML level without re-saving through
  openpyxl, so charts, styles, conditional formatting and print settings survive.
- **R1C1 drag-slip detection**: formulas dragged from the wrong row or column, plus
  `SUM` range gaps.
- **Semantic formula checks**: `(Rate - 1)` inverted-rate typos, hard-coded constants
  inside formulas, and other consistency rules.
- **LibreOffice recalculation diff**: headless recalculation of the before and after
  files, proving the error count dropped to zero.
- **Agent `SKILL.md`**: a ready-to-use skill for Claude Code, Codex, Cursor and Claude
  Desktop that runs the full audit, patch and verify workflow.

Also not in the Lite scanner:

- `.xls`, `.xlsm`, `.csv` and password-protected workbooks (plain `.xlsx` only).
- Logical bugs that raise no error, such as an off-by-one `SUM(B5:B8)`.
- Any kind of repair or editing of your file.

## License

MIT - see [LICENSE](LICENSE).

---

If you want the complete audit-and-repair toolkit with XML patching and a recalculation proof, the paid kit ($29) is available here: https://4622128285302.gumroad.com/l/excel-formula-audit-repair-kit

More small local-first tools from the same maker are on Apify: https://apify.com/richasheet/listing-image-ai-auditor

More from the same maker on the product-image side: **Listing Image Spec Validator API** on Zyla API Hub (API ID 17601) — https://zylalabs.com/api-marketplace/visual+recognition+%26+imaging/listing+image+spec+validator+api/17601 — and a guide to Amazon, Etsy, Shopify, Gumroad and SmartStore image specs: https://dev.to/richasheet/product-image-specs-for-amazon-etsy-shopify-gumroad-and-smartstore-the-traps-thresholds-and-a-2cf7
