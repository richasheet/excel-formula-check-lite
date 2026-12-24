#!/usr/bin/env python3
"""Excel Formula Check - Lite.

A single-file, read-only scanner for basic Excel error cells and
suspected hard-coded totals.

What it checks
--------------
1. Error cells whose value (or formula text) is one of:
   #REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!
2. Suspected hard-coded totals: a typed number (not a formula) in a row
   whose label, or a column whose header, contains a total keyword
   (total, subtotal, sub-total, grand total, sum, overall).

The workbook is opened read-only and is never modified. Nothing leaves
this machine.

Usage
-----
    python3 check_errors_lite.py workbook.xlsx
    python3 check_errors_lite.py workbook.xlsx --json
    python3 check_errors_lite.py workbook.xlsx --json --out report.json

Exit codes
----------
    0   no error cells found (hard-coded total suspects are advisory)
    1   at least one error cell found
    2   the workbook could not be read, or the arguments were invalid

Requires: Python 3.9+ and openpyxl (python3 -m pip install openpyxl).
License: MIT (see LICENSE).
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

TOOL_NAME = "excel-formula-check-lite"
TOOL_VERSION = "1.0.0"

# The six error tokens the free Lite scanner looks for.
ERROR_TOKENS: Tuple[str, ...] = (
    "#REF!",
    "#DIV/0!",
    "#VALUE!",
    "#NAME?",
    "#N/A",
    "#NUM!",
)
ERROR_TOKEN_SET = frozenset(ERROR_TOKENS)

# Matches any of the six error tokens inside a formula (after string literals
# have been blanked out).
_TOKEN_RE = re.compile(r"#(?:REF!|DIV/0!|VALUE!|NAME\?|N/A|NUM!)", re.IGNORECASE)
_STRING_LITERAL_RE = re.compile(r'"(?:[^"]|"")*"')

# Labels / headers that make a nearby typed number look like a hard-coded total.
_TOTAL_LABEL_RE = re.compile(
    r"\b(?:grand\s+total|sub-?total|total|sum|overall)\b", re.IGNORECASE
)


class ScanError(Exception):
    """Raised when the workbook cannot be read."""


@dataclass
class ErrorFinding:
    sheet: str
    cell: str
    row: int
    column: int
    error: str
    source: str  # "formula" | "error_value" | "cached_value"
    detail: str
    formula: Optional[str] = None

    def to_dict(self) -> Dict[str, Any]:
        return {
            "sheet": self.sheet,
            "cell": self.cell,
            "error": self.error,
            "source": self.source,
            "formula": self.formula,
            "detail": self.detail,
        }


@dataclass
class TotalSuspect:
    sheet: str
    cell: str
    row: int
    column: int
    value: Any
    label: str
    label_cell: str
    matched: str  # "row_label" | "column_header"

    def to_dict(self) -> Dict[str, Any]:
        return {
            "sheet": self.sheet,
            "cell": self.cell,
            "value": self.value,
            "label": self.label,
            "label_cell": self.label_cell,
            "matched": self.matched,
        }


def _load_openpyxl():
    try:
        from openpyxl import load_workbook  # type: ignore
    except ImportError:
        return None
    return load_workbook


def _formula_text(value: Any) -> Optional[str]:
    """Return the formula text if the cell holds a formula, else None."""
    if isinstance(value, str) and value.startswith("="):
        return value
    text = getattr(value, "text", None)  # ArrayFormula and friends
    if isinstance(text, str) and text.startswith("="):
        return text
    return None


def _is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _format_number(value: Any) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _clean_number(value: Any) -> Any:
    """Keep JSON output tidy: 7210.0 -> 7210, everything else unchanged."""
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def _error_token(value: Any) -> Optional[str]:
    if not isinstance(value, str):
        return None
    token = value.strip().upper()
    if token in ERROR_TOKEN_SET:
        return token
    return None


def _formula_error_tokens(formula: str) -> List[str]:
    """Error tokens that appear in a formula, ignoring quoted strings."""
    without_strings = _STRING_LITERAL_RE.sub('""', formula)
    found: List[str] = []
    for match in _TOKEN_RE.finditer(without_strings):
        token = match.group(0).upper()
        if token not in found:
            found.append(token)
    return found


def scan_workbook(path: Path) -> Dict[str, Any]:
    """Scan an .xlsx workbook (read-only) and return the report dict."""
    load_workbook = _load_openpyxl()
    if load_workbook is None:
        raise ScanError(
            "openpyxl is not installed. Install it with: python3 -m pip install openpyxl"
        )

    if not path.exists():
        raise ScanError(f"Workbook not found: {path}")
    if not path.is_file():
        raise ScanError(f"Not a file: {path}")
    if path.name.startswith("~$"):
        raise ScanError(
            f"{path.name} looks like an Excel lock file (a workbook is open). "
            "Close the workbook and pass the real .xlsx file instead."
        )
    if path.suffix.lower() != ".xlsx":
        suffix = path.suffix or "(no extension)"
        raise ScanError(f"Only .xlsx files are supported (got {suffix}): {path}")

    try:
        wb_formula = load_workbook(filename=str(path), read_only=True, data_only=False)
        wb_cached = load_workbook(filename=str(path), read_only=True, data_only=True)
    except Exception as exc:  # openpyxl raises several types for bad/encrypted files
        raise ScanError(
            f"Could not open {path.name} as an .xlsx workbook ({type(exc).__name__}: {exc})"
        ) from exc

    try:
        return _scan_open_workbooks(path, wb_formula, wb_cached)
    except ScanError:
        raise
    except Exception as exc:
        raise ScanError(
            f"Could not read {path.name} ({type(exc).__name__}: {exc})"
        ) from exc
    finally:
        try:
            wb_formula.close()
        except Exception:
            pass
        try:
            wb_cached.close()
        except Exception:
            pass


def _scan_open_workbooks(path: Path, wb_formula: Any, wb_cached: Any) -> Dict[str, Any]:
    sheet_names: List[str] = [ws.title for ws in wb_formula.worksheets]
    sheet_index = {name: i for i, name in enumerate(sheet_names)}

    # Cached (last calculated) values from the stored file, per sheet.
    cached_by_sheet: Dict[str, Dict[str, Any]] = {}
    for ws in wb_cached.worksheets:
        cache: Dict[str, Any] = {}
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    cache[cell.coordinate] = cell.value
        cached_by_sheet[ws.title] = cache

    findings: List[ErrorFinding] = []
    suspects: List[TotalSuspect] = []
    cells_scanned = 0

    for ws in wb_formula.worksheets:
        sheet = ws.title
        cached_map = cached_by_sheet.get(sheet, {})

        cells: List[Tuple[int, int, str, Any]] = []
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    cells.append((cell.row, cell.column, cell.coordinate, cell.value))

        cells_scanned += len(cells)

        # 1) Error cells -------------------------------------------------
        seen_coords = set()
        for r, c, coord, value in cells:
            seen_coords.add(coord)
            formula = _formula_text(value)
            if formula is not None:
                tokens = _formula_error_tokens(formula)
                if tokens:
                    for token in tokens:
                        findings.append(
                            ErrorFinding(
                                sheet=sheet,
                                cell=coord,
                                row=r,
                                column=c,
                                error=token,
                                source="formula",
                                detail=formula,
                                formula=formula,
                            )
                        )
                    continue
                cached_token = _error_token(cached_map.get(coord))
                if cached_token:
                    findings.append(
                        ErrorFinding(
                            sheet=sheet,
                            cell=coord,
                            row=r,
                            column=c,
                            error=cached_token,
                            source="cached_value",
                            detail=f"cached result of {formula}",
                            formula=formula,
                        )
                    )
                continue

            literal_token = _error_token(value)
            if literal_token:
                findings.append(
                    ErrorFinding(
                        sheet=sheet,
                        cell=coord,
                        row=r,
                        column=c,
                        error=literal_token,
                        source="error_value",
                        detail="literal error value in cell",
                    )
                )

        # Cells that only carry a cached value (rare, but do not miss them).
        for coord, cached_value in cached_map.items():
            if coord in seen_coords:
                continue
            token = _error_token(cached_value)
            if token:
                cells_scanned += 1
                row, col = _split_coordinate(coord)
                findings.append(
                    ErrorFinding(
                        sheet=sheet,
                        cell=coord,
                        row=row,
                        column=col,
                        error=token,
                        source="cached_value",
                        detail="cached error value",
                    )
                )

        # 2) Suspected hard-coded totals ---------------------------------
        labels: List[Tuple[int, int, str, str]] = []
        for r, c, coord, value in cells:
            if isinstance(value, str) and not value.startswith("="):
                if _TOTAL_LABEL_RE.search(value):
                    labels.append((r, c, coord, value))

        if labels:
            for r, c, coord, value in cells:
                if not _is_number(value):
                    continue
                match = _find_total_label(r, c, labels)
                if match is None:
                    continue
                _, _, label_cell, label_text, matched = match
                suspects.append(
                    TotalSuspect(
                        sheet=sheet,
                        cell=coord,
                        row=r,
                        column=c,
                        value=_clean_number(value),
                        label=label_text,
                        label_cell=label_cell,
                        matched=matched,
                    )
                )

    findings.sort(key=lambda f: (sheet_index.get(f.sheet, 0), f.row, f.column))
    suspects.sort(key=lambda s: (sheet_index.get(s.sheet, 0), s.row, s.column))

    counts_by_type = {token: 0 for token in ERROR_TOKENS}
    for finding in findings:
        counts_by_type[finding.error] = counts_by_type.get(finding.error, 0) + 1

    return {
        "tool": TOOL_NAME,
        "version": TOOL_VERSION,
        "file": str(path),
        "sheets_scanned": sheet_names,
        "cells_scanned": cells_scanned,
        "error_cell_count": len(findings),
        "error_counts_by_type": counts_by_type,
        "error_cells": [f.to_dict() for f in findings],
        "hardcoded_total_count": len(suspects),
        "hardcoded_total_cells": [s.to_dict() for s in suspects],
        "total_issues": len(findings) + len(suspects),
    }


def _find_total_label(
    row: int, column: int, labels: Sequence[Tuple[int, int, str, str]]
) -> Optional[Tuple[int, int, str, str, str]]:
    """Return the closest total label to the left in the same row, else above
    in the same column: (row, col, cell, text, matched)."""
    row_label: Optional[Tuple[int, int, str, str]] = None
    col_label: Optional[Tuple[int, int, str, str]] = None
    for lr, lc, lcell, ltext in labels:
        if lr == row and lc < column:
            if row_label is None or lc > row_label[1]:
                row_label = (lr, lc, lcell, ltext)
        elif lc == column and lr < row:
            if col_label is None or lr > col_label[0]:
                col_label = (lr, lc, lcell, ltext)
    if row_label is not None:
        return row_label[0], row_label[1], row_label[2], row_label[3], "row_label"
    if col_label is not None:
        return col_label[0], col_label[1], col_label[2], col_label[3], "column_header"
    return None


def _split_coordinate(coord: str) -> Tuple[int, int]:
    match = re.match(r"([A-Za-z]+)(\d+)", coord)
    if not match:
        return 0, 0
    col_letters = match.group(1).upper()
    col = 0
    for ch in col_letters:
        col = col * 26 + (ord(ch) - ord("A") + 1)
    return int(match.group(2)), col


def _render_table(header: Sequence[str], rows: Sequence[Sequence[str]]) -> List[str]:
    widths = [len(str(h)) for h in header]
    for row in rows:
        for i, value in enumerate(row):
            widths[i] = max(widths[i], len(str(value)))

    def render(values: Sequence[str]) -> str:
        parts = [str(v).ljust(widths[i]) for i, v in enumerate(values)]
        return ("  " + "  ".join(parts)).rstrip()

    lines = [render(header)]
    lines.append("  " + "  ".join("-" * w for w in widths))
    for row in rows:
        lines.append(render(row))
    return lines


def format_text(report: Dict[str, Any]) -> str:
    """Render the report as a compact, human-readable text block."""
    lines: List[str] = []
    lines.append(
        f"Excel Formula Check - Lite v{report['version']}  (read-only scan)"
    )
    lines.append(f"File: {report['file']}")
    lines.append("")
    lines.append(
        f"Sheets scanned: {len(report['sheets_scanned'])}    "
        f"Non-empty cells scanned: {report['cells_scanned']}"
    )
    lines.append("")

    error_cells = report["error_cells"]
    counts = report["error_counts_by_type"]
    lines.append(f"ERROR CELLS: {report['error_cell_count']}")
    if error_cells:
        for token in ERROR_TOKENS:
            if counts.get(token):
                lines.append(f"  {token:<8} {counts[token]}")
        lines.append("")
        header = ["Sheet", "Cell", "Error", "Source", "Detail"]
        rows = [
            [
                item["sheet"],
                item["cell"],
                item["error"],
                item["source"],
                item["detail"],
            ]
            for item in error_cells
        ]
        lines.extend(_render_table(header, rows))
    else:
        lines.append("  (none)")
    lines.append("")

    suspects = report["hardcoded_total_cells"]
    lines.append(f"HARDCODED TOTAL SUSPECTS: {report['hardcoded_total_count']}")
    if suspects:
        header = ["Sheet", "Cell", "Value", "Label (cell)"]
        rows = [
            [
                item["sheet"],
                item["cell"],
                _format_number(item["value"]),
                f"{item['label']} ({item['label_cell']})",
            ]
            for item in suspects
        ]
        lines.extend(_render_table(header, rows))
    else:
        lines.append("  (none)")
    lines.append("")

    lines.append(
        f"Result: {report['error_cell_count']} error cell(s) and "
        f"{report['hardcoded_total_count']} hardcoded total suspect(s)."
    )
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="check_errors_lite.py",
        description=(
            "Read-only scan of an .xlsx workbook for basic Excel error cells "
            "(#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!) and suspected "
            "hard-coded total cells."
        ),
    )
    parser.add_argument("workbook", help="path to the .xlsx workbook to scan")
    parser.add_argument(
        "--json",
        action="store_true",
        dest="as_json",
        help="print the report as JSON instead of text",
    )
    parser.add_argument(
        "--out",
        metavar="PATH",
        help="also write the report to PATH (same format as the printed report)",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {TOOL_VERSION}",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    path = Path(args.workbook)

    try:
        report = scan_workbook(path)
    except ScanError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2

    if args.as_json:
        output = json.dumps(report, indent=2, ensure_ascii=False)
    else:
        output = format_text(report)

    print(output)

    if args.out:
        out_path = Path(args.out)
        try:
            out_path.parent.mkdir(parents=True, exist_ok=True)
            out_path.write_text(output + "\n", encoding="utf-8")
        except OSError as exc:
            print(f"error: could not write {out_path}: {exc}", file=sys.stderr)
            return 2

    return 1 if report["error_cell_count"] > 0 else 0


if __name__ == "__main__":
    sys.exit(main())
