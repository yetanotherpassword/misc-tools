#!/usr/bin/env python3
# python3 xlsx_diff.py FY24-25-Charlie.xlsx FY24-25-Delta.xlsx --html diff_report.html 
"""
xlsx_diff.py  —  Compare two Excel workbooks sheet-by-sheet, cell-by-cell.

Usage:
    python3 xlsx_diff.py <file_a.xlsx> <file_b.xlsx> [--html report.html]

Outputs:
    • Coloured terminal summary (via ANSI codes)
    • Optional HTML report  (--html <filename>)

Dependencies:
    pip install openpyxl --break-system-packages
"""

import sys
import argparse
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


# ── ANSI colour helpers ───────────────────────────────────────────────────────

RESET  = "\033[0m"
RED    = "\033[31m"
GREEN  = "\033[32m"
YELLOW = "\033[33m"
CYAN   = "\033[36m"
BOLD   = "\033[1m"

def red(s):    return f"{RED}{s}{RESET}"
def green(s):  return f"{GREEN}{s}{RESET}"
def yellow(s): return f"{YELLOW}{s}{RESET}"
def cyan(s):   return f"{CYAN}{s}{RESET}"
def bold(s):   return f"{BOLD}{s}{RESET}"


# ── Cell-value normaliser ─────────────────────────────────────────────────────

def normalise(value):
    """Strip whitespace from strings; leave other types unchanged."""
    if isinstance(value, str):
        return value.strip()
    return value


# ── Load workbook ─────────────────────────────────────────────────────────────
# NOTE: read_only=True is intentionally NOT used — it does not support
#       random cell access and causes segfaults on larger sheets.
#       data_only=True reads cached formula results rather than formula strings.

def load_wb(path):
    try:
        return load_workbook(path, data_only=True)
    except FileNotFoundError:
        print(red(f"ERROR: File not found — {path}"))
        sys.exit(1)


# ── Sheet → dict of {(row, col): value} ──────────────────────────────────────

def sheet_to_dict(ws):
    """
    Iterate the worksheet row-by-row (safe, no random access) and return
    a dict keyed by (row, col) containing non-None normalised values.
    """
    data = {}
    for row in ws.iter_rows():
        for cell in row:
            v = normalise(cell.value)
            if v is not None:
                data[(cell.row, cell.column)] = v
    return data


# ── Sheet-level diff ──────────────────────────────────────────────────────────

def diff_sheets(ws_a, ws_b):
    """
    Compare two worksheets via their cell dicts.
    Returns a list of dicts: { cell, val_a, val_b }
    """
    dict_a = sheet_to_dict(ws_a)
    dict_b = sheet_to_dict(ws_b)

    # Union of all occupied cell addresses in either sheet
    all_keys = set(dict_a.keys()) | set(dict_b.keys())

    diffs = []
    for (row, col) in sorted(all_keys):
        val_a = dict_a.get((row, col))
        val_b = dict_b.get((row, col))
        if val_a != val_b:
            cell_addr = f"{get_column_letter(col)}{row}"
            diffs.append({"cell": cell_addr, "val_a": val_a, "val_b": val_b})

    return diffs


# ── Terminal report ───────────────────────────────────────────────────────────

def print_report(name_a, name_b, only_a, only_b, common_diffs):
    """Print a formatted diff summary to stdout."""

    total_changes = sum(len(v) for v in common_diffs.values())

    print()
    print(bold("═" * 70))
    print(bold(f"  EXCEL DIFF REPORT"))
    print(bold(f"  A  →  {name_a}"))
    print(bold(f"  B  →  {name_b}"))
    print(bold("═" * 70))

    # ── Sheets only in A ──────────────────────────────────────────────────────
    if only_a:
        print()
        print(red(f"  Sheets in A only ({len(only_a)}):"))
        for s in sorted(only_a):
            print(red(f"    ✗  {s}"))

    # ── Sheets only in B ──────────────────────────────────────────────────────
    if only_b:
        print()
        print(green(f"  Sheets in B only ({len(only_b)}):"))
        for s in sorted(only_b):
            print(green(f"    ✚  {s}"))

    # ── Cell-level diffs in common sheets ────────────────────────────────────
    if common_diffs:
        print()
        print(cyan(f"  Cell differences across common sheets: {total_changes} change(s)"))
        print()

        for sheet_name in sorted(common_diffs):
            diffs = common_diffs[sheet_name]
            if not diffs:
                continue

            print(bold(f"  ┌─ Sheet: {sheet_name}  ({len(diffs)} change(s))"))

            for d in diffs:
                cell  = d["cell"]
                val_a = repr(d["val_a"])
                val_b = repr(d["val_b"])
                print(f"  │  {yellow(cell):20s}  "
                      f"{red('A:'):3s} {val_a:40s}  "
                      f"{green('B:'):3s} {val_b}")

            print(f"  └{'─' * 60}")
            print()

    # ── Summary line ─────────────────────────────────────────────────────────
    print(bold("─" * 70))
    print(bold(f"  SUMMARY:  "
               f"{len(only_a)} sheet(s) removed,  "
               f"{len(only_b)} sheet(s) added,  "
               f"{total_changes} cell(s) changed"))
    print(bold("═" * 70))
    print()


# ── HTML report ───────────────────────────────────────────────────────────────

def write_html(path, name_a, name_b, only_a, only_b, common_diffs):
    """Write a self-contained HTML diff report."""

    total_changes = sum(len(v) for v in common_diffs.values())

    rows_html = ""

    # Sheets only in A
    for s in sorted(only_a):
        rows_html += (
            f'<tr class="removed"><td colspan="3"><strong>{s}</strong> '
            f'— only in A (removed)</td></tr>\n'
        )

    # Sheets only in B
    for s in sorted(only_b):
        rows_html += (
            f'<tr class="added"><td colspan="3"><strong>{s}</strong> '
            f'— only in B (added)</td></tr>\n'
        )

    # Cell diffs per sheet
    for sheet_name in sorted(common_diffs):
        diffs = common_diffs[sheet_name]
        if not diffs:
            continue

        rows_html += (
            f'<tr class="sheet-header">'
            f'<td colspan="3">Sheet: <strong>{sheet_name}</strong> '
            f'— {len(diffs)} change(s)</td></tr>\n'
        )
        for d in diffs:
            cell  = d["cell"]
            val_a = "" if d["val_a"] is None else str(d["val_a"])
            val_b = "" if d["val_b"] is None else str(d["val_b"])
            rows_html += (
                f'<tr>'
                f'<td class="cell-ref">{cell}</td>'
                f'<td class="val-a">{val_a}</td>'
                f'<td class="val-b">{val_b}</td>'
                f'</tr>\n'
            )

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <title>Excel Diff — {name_a} vs {name_b}</title>
  <style>
    body          {{ font-family: Arial, sans-serif; font-size: 13px;
                    background: #f5f5f5; margin: 30px; }}
    h1            {{ color: #333; }}
    .meta         {{ color: #666; margin-bottom: 20px; }}
    table         {{ border-collapse: collapse; width: 100%;
                    background: #fff; box-shadow: 0 1px 4px rgba(0,0,0,.15); }}
    th            {{ background: #2c3e50; color: #fff; padding: 8px 12px;
                    text-align: left; }}
    td            {{ padding: 6px 12px; border-bottom: 1px solid #e0e0e0; }}
    .sheet-header td {{ background: #ecf0f1; font-weight: bold;
                       color: #2c3e50; padding: 8px 12px; }}
    .removed td   {{ background: #fdecea; color: #c0392b; }}
    .added   td   {{ background: #eafaf1; color: #1e8449; }}
    .cell-ref     {{ font-family: monospace; color: #7f8c8d; width: 80px; }}
    .val-a        {{ color: #c0392b; }}
    .val-b        {{ color: #1e8449; }}
    .summary      {{ margin-top: 16px; color: #555; }}
  </style>
</head>
<body>
  <h1>Excel Diff Report</h1>
  <div class="meta">
    <strong>A:</strong> {name_a} &nbsp;|&nbsp;
    <strong>B:</strong> {name_b}
  </div>

  <table>
    <thead>
      <tr>
        <th style="width:80px">Cell</th>
        <th>A — {name_a} (old)</th>
        <th>B — {name_b} (new)</th>
      </tr>
    </thead>
    <tbody>
      {rows_html}
    </tbody>
  </table>

  <div class="summary">
    <strong>Summary:</strong>
    {len(only_a)} sheet(s) removed &nbsp;|&nbsp;
    {len(only_b)} sheet(s) added &nbsp;|&nbsp;
    {total_changes} cell(s) changed
  </div>
</body>
</html>
"""

    with open(path, "w", encoding="utf-8") as fh:
        fh.write(html)

    print(green(f"  HTML report written → {path}"))


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Diff two Excel workbooks sheet-by-sheet, cell-by-cell."
    )
    parser.add_argument("file_a", help="First workbook  (treated as 'old')")
    parser.add_argument("file_b", help="Second workbook (treated as 'new')")
    parser.add_argument("--html", metavar="FILE",
                        help="Write an HTML diff report to FILE")
    args = parser.parse_args()

    print(f"\nLoading  A: {args.file_a} …")
    wb_a = load_wb(args.file_a)

    print(f"Loading  B: {args.file_b} …")
    wb_b = load_wb(args.file_b)

    sheets_a = set(wb_a.sheetnames)
    sheets_b = set(wb_b.sheetnames)

    only_a  = sheets_a - sheets_b    # sheets removed in B
    only_b  = sheets_b - sheets_a    # sheets added in B
    common  = sheets_a & sheets_b    # sheets present in both

    # Diff every common sheet
    common_diffs = {}
    for sheet_name in sorted(common):
        print(f"  Diffing sheet: {sheet_name} …")
        common_diffs[sheet_name] = diff_sheets(wb_a[sheet_name], wb_b[sheet_name])

    # Print terminal report
    print_report(args.file_a, args.file_b, only_a, only_b, common_diffs)

    # Optionally write HTML
    if args.html:
        write_html(args.html, args.file_a, args.file_b, only_a, only_b, common_diffs)


if __name__ == "__main__":
    main()
