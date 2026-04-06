# xlsx_diff

A command-line tool to compare two Excel workbooks sheet-by-sheet and cell-by-cell. Produces a coloured terminal summary and an optional self-contained HTML report.

## Features

- Compares every sheet present in both workbooks, cell by cell
- Reports sheets added or removed between the two files
- Reads cached formula results (not raw formulas) via `data_only=True`
- Coloured ANSI output in the terminal
- Optional HTML report with a clean, styled table layout

## Requirements

Python 3 and `openpyxl`:

```bash
pip install openpyxl
```

## Usage

```bash
python3 xlsx_diff.py <file_a.xlsx> <file_b.xlsx> [--html report.html]
```

| Argument | Description |
|---|---|
| `file_a` | First workbook — treated as the "old" / baseline version |
| `file_b` | Second workbook — treated as the "new" / updated version |
| `--html FILE` | (Optional) Write a self-contained HTML report to `FILE` |

### Example

```bash
python3 xlsx_diff.py FY24-25-Charlie.xlsx FY24-25-Delta.xlsx --html diff_report.html
```

## Output

### Terminal

```
══════════════════════════════════════════════════════════════════════
  EXCEL DIFF REPORT
  A  →  FY24-25-Charlie.xlsx
  B  →  FY24-25-Delta.xlsx
══════════════════════════════════════════════════════════════════════

  Cell differences across common sheets: 3 change(s)

  ┌─ Sheet: Budget  (3 change(s))
  │  B4     A: 12000    B: 15000
  │  C7     A: 'Draft'  B: 'Final'
  │  D12    A: None     B: 9500
  └────────────────────────────────────────────────────────────

──────────────────────────────────────────────────────────────────────
  SUMMARY:  0 sheet(s) removed,  0 sheet(s) added,  3 cell(s) changed
══════════════════════════════════════════════════════════════════════
```

### HTML Report

When `--html` is provided, a self-contained HTML file is written with:
- A header row per sheet showing change count
- Red highlighting for values from file A (old)
- Green highlighting for values from file B (new)
- Rows for any sheets added or removed

## Notes

- `read_only=True` is intentionally **not** used — it does not support random cell access and can cause segfaults on larger sheets.
- Empty cells (value `None`) are excluded from the comparison dict; a cell going from empty to a value (or vice versa) is reported as a change.
- String values are stripped of leading/trailing whitespace before comparison.
