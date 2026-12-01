"""Read a sheet or cell range from an Excel (.xlsx/.xlsm/.xls) or CSV file.

Examples (Windows PowerShell):
  .venv\\Scripts\\python.exe .agents\\skills\\excel-readwrite\\scripts\\read_xlsx.py "C:\\data\\report.xlsx" --sheet Summary --range A1:F30 --format markdown --mode values --max-rows 30
  .venv\\Scripts\\python.exe .agents\\skills\\excel-readwrite\\scripts\\read_xlsx.py "C:\\data\\report.xlsx" --sheet 0 --range A1:E10 --format json --mode formulas
  .venv\\Scripts\\python.exe .agents\\skills\\excel-readwrite\\scripts\\read_xlsx.py "C:\\data\\export.csv" --format csv --max-rows 25
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import sys
from pathlib import Path
from typing import Any


def _configure_stdio() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def _serialize_val(val: Any) -> Any:
    if val is None:
        return None
    if isinstance(val, dt.datetime):
        return val.strftime("%Y-%m-%d %H:%M:%S") if (val.hour or val.minute or val.second) else val.strftime("%Y-%m-%d")
    if isinstance(val, dt.date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, dt.time):
        return val.strftime("%H:%M:%S")
    return val


def _format_markdown(rows: list[list[Any]], headers: list[str] | None = None) -> str:
    if not rows and not headers:
        return "_(empty range)_"
    col_count = len(headers) if headers else max((len(r) for r in rows), default=0)
    if col_count == 0:
        return "_(empty range)_"

    def _cell_str(v: Any) -> str:
        s = "" if v is None else str(_serialize_val(v))
        return s.replace("|", "\\|").replace("\r", " ").replace("\n", " ")

    if headers:
        head = [_cell_str(h) for h in headers]
        body = rows
    else:
        head = [_cell_str(v) for v in rows[0]]
        body = rows[1:]
    head += [""] * (col_count - len(head))

    lines = [
        "| " + " | ".join(head) + " |",
        "| " + " | ".join(["---"] * col_count) + " |",
    ]
    for row in body:
        padded = [_cell_str(v) for v in row] + [""] * (col_count - len(row))
        lines.append("| " + " | ".join(padded[:col_count]) + " |")
    return "\n".join(lines)


def _format_csv(rows: list[list[Any]]) -> str:
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\n")
    for row in rows:
        writer.writerow(["" if v is None else _serialize_val(v) for v in row])
    return buf.getvalue().rstrip("\r\n")


def _format_json(rows: list[list[Any]], sheet_name: str, cell_range: str, mode: str) -> str:
    payload = {
        "sheet": sheet_name,
        "range": cell_range,
        "mode": mode,
        "row_count": len(rows),
        "rows": [[_serialize_val(v) for v in row] for row in rows],
    }
    return json.dumps(payload, ensure_ascii=False, indent=2)


def _read_tabular_pandas(path: Path, sheet: str | None, max_rows: int, fmt: str, mode: str) -> int:
    try:
        import pandas as pd
    except ImportError as exc:
        print(f"ERROR: pandas is required for {path.suffix} files ({exc}).", file=sys.stderr)
        return 1

    ext = path.suffix.lower()
    if mode == "formulas":
        print(f"WARNING: --mode formulas has no effect on {ext} files; returning values.", file=sys.stderr)

    sheet_label = "CSV"
    if ext == ".csv":
        df = None
        last_err: Exception | None = None
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
            try:
                df = pd.read_csv(path, encoding=enc)
                break
            except UnicodeDecodeError as err:
                last_err = err
        if df is None:
            print(f"ERROR: Failed to decode CSV '{path}': {last_err}", file=sys.stderr)
            return 1
    else:
        target_sheet: Any = 0
        if sheet is not None:
            target_sheet = int(sheet) if sheet.isdigit() else sheet
            sheet_label = str(target_sheet)
        else:
            sheet_label = "0"
        df = pd.read_excel(path, sheet_name=target_sheet)

    total_data_rows = len(df)
    data_limit = max(max_rows - 1, 0)
    sliced = df.iloc[:data_limit]
    if total_data_rows > data_limit:
        print(
            f"NOTE: Output truncated to {max_rows} total rows (1 header + {data_limit} data rows of {total_data_rows}).",
            file=sys.stderr,
        )

    headers = [str(c) for c in sliced.columns]
    rows: list[list[Any]] = [headers]
    for _, row in sliced.iterrows():
        rows.append([None if pd.isna(v) else v for v in row.tolist()])

    if fmt == "markdown":
        print(_format_markdown(rows[1:], headers=headers))
    elif fmt == "csv":
        print(_format_csv(rows))
    else:
        print(_format_json(rows, sheet_label, f"A1:{len(headers)}x{len(rows)}", mode))
    return 0


def _read_openpyxl(
    path: Path,
    sheet: str | None,
    cell_range: str | None,
    fmt: str,
    mode: str,
    max_rows: int,
) -> int:
    try:
        import openpyxl
        from openpyxl.utils import get_column_letter
        from openpyxl.utils.cell import range_boundaries
    except ImportError as exc:
        print(f"ERROR: openpyxl is required ({exc}).", file=sys.stderr)
        return 1

    wb = None
    try:
        wb = openpyxl.load_workbook(path, data_only=(mode == "values"), read_only=True)
        if not wb.sheetnames:
            print("ERROR: Workbook contains no sheets.", file=sys.stderr)
            return 1

        if sheet is None:
            ws = wb[wb.sheetnames[0]]
        elif sheet in wb.sheetnames:
            ws = wb[sheet]
        elif sheet.isdigit() and 0 <= int(sheet) < len(wb.sheetnames):
            ws = wb[wb.sheetnames[int(sheet)]]
        else:
            print(
                f"ERROR: Sheet '{sheet}' not found. Available sheets: {wb.sheetnames}",
                file=sys.stderr,
            )
            return 1

        if cell_range:
            try:
                min_col, min_row, max_col, max_row = range_boundaries(cell_range)
            except Exception as exc:
                print(f"ERROR: Invalid range '{cell_range}': {exc}", file=sys.stderr)
                return 1
            if not all(isinstance(v, int) for v in (min_col, min_row, max_col, max_row)):
                print(f"ERROR: Range '{cell_range}' must specify bounded coordinates (e.g. A1:F50).", file=sys.stderr)
                return 1
            resolved_range = cell_range.upper()
        else:
            max_r = ws.max_row or 1
            max_c = ws.max_column or 1
            min_col, min_row, max_col, max_row = 1, 1, max_c, max_r
            resolved_range = f"A1:{get_column_letter(max_c)}{max_r}"

        total_span = max_row - min_row + 1
        effective_max_row = min(max_row, min_row + max_rows - 1) if max_rows > 0 else min_row - 1
        if total_span > max_rows:
            print(
                f"NOTE: Output truncated to {max_rows} of {total_span} rows in {ws.title}!{resolved_range}.",
                file=sys.stderr,
            )

        rows: list[list[Any]] = []
        if effective_max_row >= min_row:
            for row_vals in ws.iter_rows(
                min_row=min_row,
                max_row=effective_max_row,
                min_col=min_col,
                max_col=max_col,
                values_only=True,
            ):
                rows.append(list(row_vals))

        if fmt == "markdown":
            print(_format_markdown(rows))
        elif fmt == "csv":
            print(_format_csv(rows))
        else:
            print(_format_json(rows, ws.title, resolved_range, mode))
    finally:
        if wb is not None:
            wb.close()
    return 0


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Read a sheet or cell range from an Excel or CSV file."
    )
    parser.add_argument("file", type=Path, help="Path to the workbook or CSV file.")
    parser.add_argument(
        "--sheet",
        default=None,
        help="Sheet name or 0-based sheet index (default: first sheet).",
    )
    parser.add_argument(
        "--range",
        dest="cell_range",
        default=None,
        help="Cell range to read, e.g. A1:F50 (default: used sheet bounds).",
    )
    parser.add_argument(
        "--format",
        choices=("markdown", "csv", "json"),
        default="markdown",
        help="Output format (default: markdown).",
    )
    parser.add_argument(
        "--mode",
        choices=("values", "formulas"),
        default="values",
        help="Read evaluated cached values or raw formulas (default: values).",
    )
    parser.add_argument(
        "--max-rows",
        type=int,
        default=50,
        help="Maximum rows to output (default: 50).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    _configure_stdio()
    args = parse_args(argv)
    path: Path = args.file

    if not path.exists() or not path.is_file():
        print(f"ERROR: File not found: {path}", file=sys.stderr)
        return 1
    if args.max_rows < 1:
        print("ERROR: --max-rows must be >= 1.", file=sys.stderr)
        return 1

    ext = path.suffix.lower()
    try:
        if ext in {".csv", ".xls"}:
            return _read_tabular_pandas(path, args.sheet, args.max_rows, args.format, args.mode)
        if ext in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
            return _read_openpyxl(path, args.sheet, args.cell_range, args.format, args.mode, args.max_rows)
        print(f"ERROR: Unsupported extension '{ext}'.", file=sys.stderr)
        return 1
    except PermissionError:
        print(
            f"ERROR: Permission denied reading '{path}'. Close the file if it is open in Excel and retry.",
            file=sys.stderr,
        )
        return 1
    except Exception as exc:
        print(f"ERROR: Failed to read '{path}': {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
