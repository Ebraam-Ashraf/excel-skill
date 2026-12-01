# Excel on Windows: Rules & Gotchas

## 1. Never Overwrite the Original File
- Always write edits to `<name>_edited.xlsx` (or another explicit `--out` path) unless the user explicitly asks to overwrite the source.
- `edit_xlsx.py` enforces this by refusing when the resolved `--out` path matches the input path.

## 2. Always Inspect Before Changing Anything
- Run `inspect_xlsx.py` first to discover:
  - Hidden sheets (`hidden` / `veryHidden`)
  - Non-row-1 headers (common in corporate payroll/ERP exports)
  - Existing formulas, merged cells, Excel Tables, data validations, and conditional formats
  - Embedded objects (charts, images, drawings, pivots, slicers, form controls, VBA macros)

## 3. The `openpyxl` `data_only=True` Trap
- `load_workbook(path, data_only=True)` returns the last cached formula results, **stripping out the formula strings themselves**.
- **NEVER call `.save()` on a workbook loaded with `data_only=True`** — every formula in the file will be permanently replaced with static values (or `None` if uncached).
- When you need both formulas and computed values, open the file twice in read mode (`data_only=False` and `data_only=True`).

## 4. `openpyxl` Does Not Calculate Formulas
- Writing `ws["E2"] = "=C2*D2"` stores the formula text, leaving its cached result as `None`.
- Reading that file back immediately with `data_only=True` or `pandas.read_excel()` will yield `None`/`NaN` for formula cells until Excel or LibreOffice opens and recalculates it.
- Always run `recalc_check.py` after writing or editing formulas.

## 5. Embedded Objects Silently Dropped by `openpyxl`
- On `.save()`, `openpyxl` may silently strip shapes, text boxes, slicers, form controls (`ctrlProps`), SmartArt, and some charts, images, or pivot tables.
- `.xlsm` macros are also stripped unless `keep_vba=True` is passed.
- If `inspect_xlsx.py` reports charts, drawings/shapes, pivots, slicers, or form controls, **do not save over or edit that workbook with `openpyxl`** without warning the user; use Excel COM (`win32com.client`) instead.

## 6. Windows File Locks & `~$` Temp Files
- When Excel has `Report.xlsx` open, Windows holds an exclusive write lock and creates a hidden `~$Report.xlsx` owner file.
- Writing with `openpyxl` or Excel COM raises `PermissionError` (or COM `0x800A03EC`). Catch `PermissionError`, exit cleanly (exit code 2), and ask the user to close the file in Excel.

## 7. Formula Syntax Rules
- Always start formula strings with `=` (e.g., `"=SUM(E2:E10)"`).
- Always use **English** function names (`SUM`, `AVERAGE`, `XLOOKUP`, `IF`, `SUMIFS`) and **comma** `,` argument separators in `.xlsx` XML—even if the Windows UI displays localized names or semicolons `;`.

## 8. Real Dates and Numbers
- Store dates as Python `datetime.date` or `datetime.datetime` objects with an explicit `number_format` such as `"yyyy-mm-dd"` or `"dd-mmm-yyyy"`.
- Never write numeric values as quoted strings (`"1250.50"`) or dates as plain strings (`"2026-01-15"`), or Excel `SUM`/`AVERAGE`/date filtering will ignore them.

## 9. Large Workbooks (100k+ Rows)
- Normal `openpyxl.load_workbook()` allocates Python `Cell` objects for every cell and can consume gigabytes of RAM on 100k+ row sheets.
- Use `read_only=True` for streaming reads, `write_only=True` for large exports, or `pandas` for tabular analytics.

## Windows / PowerShell Specifics
- **UTF-8 console output**: PowerShell defaults can garble Arabic/Unicode sheet names or cell values; all skill scripts reconfigure `stdout`/`stderr` to `utf-8`.
- **Excel COM cleanup**: Always use `DispatchEx("Excel.Application")`, set `Visible = False` and `DisplayAlerts = False`, pass absolute resolved paths to `Workbooks.Open()`, and call `wb.Close()` + `excel.Quit()` in `finally` so orphan `EXCEL.EXE` processes don't linger.
- **Excel Tables vs AutoFilter / Merged Cells**: Never put merged cells inside an Excel Table range, and never set `ws.auto_filter.ref` on a sheet that already contains an Excel `Table` (Excel treats duplicate autofilter XML as file corruption).
- **`py.exe` vs `.venv`**: If the Windows `py` launcher points to a missing Python version, invoke the workspace venv directly: `.\.venv\Scripts\python.exe`.
