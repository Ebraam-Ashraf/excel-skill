---
name: excel-readwrite
description: >-
  Read, inspect, create, edit, format, recalculate, and verify Excel and tabular files
  on Windows (.xlsx, .xlsm, .xls, .csv). Use for any task involving spreadsheets:
  data analysis, workbook creation, cell/range edits, formula authoring or debugging,
  formatting, or CSV-to-Excel conversion.
---

# Excel Read / Write Skill (Windows)

Use the project `.venv` Python (`.\.venv\Scripts\python.exe`, or `py` if configured on your system) from the repository root.

## Workflow: Inspect -> Plan -> Act -> Verify

1. **Inspect**: Always run `inspect_xlsx.py` first to check sheet names, headers, formulas, and embedded objects.
2. **Plan**: Pick the right tool (`openpyxl` vs `pandas` vs `Excel COM`) and target output path (`<name>_edited.xlsx`).
3. **Act**: Read slices with `read_xlsx.py`, create with `write_xlsx.py`, or modify with `edit_xlsx.py`.
4. **Verify**: Run `recalc_check.py` after any formula creation or edit, then spot-check values with `read_xlsx.py`.

## Windows Command Lines

```powershell
# 1. Inspect structure, formulas, tables, merged cells, and embedded objects
.\.venv\Scripts\python.exe .agents\skills\excel-readwrite\scripts\inspect_xlsx.py "C:\path\file.xlsx"

# 2. Read a sheet or range (markdown | csv | json, values | formulas)
.\.venv\Scripts\python.exe .agents\skills\excel-readwrite\scripts\read_xlsx.py "C:\path\file.xlsx" --sheet Sheet1 --range A1:F50 --format markdown --mode values --max-rows 50

# 3. Create a styled workbook from JSON spec or CSV
.\.venv\Scripts\python.exe .agents\skills\excel-readwrite\scripts\write_xlsx.py --spec spec.json --out "C:\path\out.xlsx"
.\.venv\Scripts\python.exe .agents\skills\excel-readwrite\scripts\write_xlsx.py --csv data.csv --out "C:\path\out.xlsx"

# 4. Edit an existing workbook safely (saves to <name>_edited.xlsx by default)
.\.venv\Scripts\python.exe .agents\skills\excel-readwrite\scripts\edit_xlsx.py "C:\path\file.xlsx" --ops ops.json --out "C:\path\file_edited.xlsx"

# 5. Recalculate (Excel COM -> LibreOffice) and scan for formula errors
.\.venv\Scripts\python.exe .agents\skills\excel-readwrite\scripts\recalc_check.py "C:\path\file_edited.xlsx"
```

## Tool Choice: `openpyxl` vs `pandas` vs `Excel COM`

| Tool | Best For | Avoid When |
| :--- | :--- | :--- |
| `openpyxl` (scripts) | Creating/editing `.xlsx`/`.xlsm`, formulas, cell styles, tables, targeted reads | Files with charts/shapes/slicers/pivots (may drop on save) or `.xls` |
| `pandas` | Fast aggregation/filtering, `.csv`/`.tsv`/`.xls`, 100k+ row analysis | Preserving workbook formatting, formulas, or multi-sheet styles |
| `Excel COM` (`pywin32`) | Recalculating formulas (`recalc_check.py`), editing workbooks with charts/pivots/slicers/form controls, `.xls` -> `.xlsx` | Unattended headless machines without Microsoft Excel |

## Mandatory Rules

1. **Never overwrite the original file.** Save to `<name>_edited.xlsx` unless the user explicitly says otherwise.
2. **Always run `inspect_xlsx.py` before changing anything.**
3. **Avoid the `data_only=True` save trap.** Loading with `data_only=True` reads cached values, but saving that workbook permanently destroys all formulas. Open twice (`data_only=False` and `data_only=True`) when you need both.
4. **Recalculate after writing formulas.** Files written by `openpyxl` have `None` cached values until Excel/LibreOffice recalculates them; always run `recalc_check.py`.
5. **Preserve complex objects.** `openpyxl` may silently drop shapes, slicers, form controls, and some charts/images/pivots on save. If `inspect_xlsx.py` warns about them, stop and use `Excel COM` (`pywin32`) or inform the user.
6. **Handle Windows file locks (`PermissionError`).** If the workbook is open in Excel, catch `PermissionError` and ask the user to close the file.
7. **Write valid live formulas.** Start with `=`, use English function names and comma `,` separators. Prefer formulas over hardcoded results for dynamic sheets.
8. **Use real dates and numbers.** Store dates as `datetime.date`/`datetime.datetime` objects with a `number_format` (e.g. `yyyy-mm-dd`), never strings; keep numbers numeric.
9. **Scale cleanly for 100k+ rows.** Use `read_only=True` / `write_only=True` in `openpyxl` or `pandas` instead of loading full cell object trees.

## References & Self-Test

- Detailed edge cases: [gotchas.md](references/gotchas.md)
- Smoke test suite: `.\.venv\Scripts\python.exe .agents\skills\excel-readwrite\tests\smoke_test.py`
