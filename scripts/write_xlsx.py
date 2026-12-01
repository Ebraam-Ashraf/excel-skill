"""Create a styled Excel (.xlsx) workbook from a JSON spec or a CSV file.

Applies standard styling: bold filled header row, freeze panes, autofilter or
styled Excel Table, auto-fitted column widths, and real Excel date/number types.

Examples (Windows):
  .venv\\Scripts\\python.exe scripts\\write_xlsx.py --spec spec.json --out report.xlsx
  .venv\\Scripts\\python.exe scripts\\write_xlsx.py --csv data.csv --out data.xlsx --sheet-name Sales
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
import pandas as pd

ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
ISO_DATETIME_RE = re.compile(r"^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(:\d{2})?$")

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
HEADER_BORDER = Border(bottom=Side(style="thin", color="D9D9D9"))
HEADER_ALIGN = Alignment(horizontal="left", vertical="center")


def _configure_stdio() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def _parse_date_value(val: Any) -> dt.date | dt.datetime | Any:
    if isinstance(val, (dt.date, dt.datetime)):
        return val
    if isinstance(val, str):
        s = val.strip()
        if ISO_DATE_RE.match(s):
            return dt.date.fromisoformat(s)
        if ISO_DATETIME_RE.match(s):
            return dt.datetime.fromisoformat(s.replace(" ", "T"))
    return val


def _resolve_col_indices(items: list[Any], headers: list[str]) -> set[int]:
    header_map = {str(h): idx + 1 for idx, h in enumerate(headers)}
    result: set[int] = set()
    for item in items:
        if isinstance(item, int):
            result.add(item)
        elif isinstance(item, str):
            if item in header_map:
                result.add(header_map[item])
            elif item.isalpha():
                result.add(column_index_from_string(item.upper()))
            elif item.isdigit():
                result.add(int(item))
    return result


def _resolve_col_formats(fmt_spec: dict[str, str], headers: list[str]) -> dict[int, str]:
    header_map = {str(h): idx + 1 for idx, h in enumerate(headers)}
    result: dict[int, str] = {}
    for k, fmt in fmt_spec.items():
        if k in header_map:
            result[header_map[k]] = fmt
        elif k.isalpha():
            result[column_index_from_string(k.upper())] = fmt
        elif k.isdigit():
            result[int(k)] = fmt
    return result


def _display_width(val: Any) -> int:
    if val is None:
        return 0
    if isinstance(val, str) and val.startswith("="):
        return 14
    if isinstance(val, (dt.date, dt.datetime)):
        return 12
    return len(str(val))


def _apply_auto_widths(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    for col_idx in range(1, (ws.max_column or 0) + 1):
        max_len = 0
        for row_idx in range(1, (ws.max_row or 0) + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            w = _display_width(val)
            if w > max_len:
                max_len = w
        width = max(10, min(45, max_len + 4))
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def _write_sheet(ws: openpyxl.worksheet.worksheet.Worksheet, spec: dict[str, Any]) -> dict[str, Any]:
    headers: list[str] = [str(h) for h in spec.get("headers", [])]
    rows: list[list[Any]] = spec.get("rows", [])
    date_cols = _resolve_col_indices(spec.get("date_columns") or spec.get("date_cols") or [], headers)
    col_formats = _resolve_col_formats(spec.get("column_formats", {}), headers)
    cell_formats: dict[str, str] = spec.get("cell_formats", {})

    banner = spec.get("banner")
    if isinstance(banner, dict) and banner.get("text"):
        b_cell = str(banner.get("cell", "A1"))
        ws[b_cell] = banner["text"]
        ws[b_cell].font = Font(name="Calibri", size=13, bold=True, color="1F4E78")
        ws[b_cell].alignment = Alignment(horizontal="left", vertical="center")
        if banner.get("merge"):
            ws.merge_cells(str(banner["merge"]))

    header_row = int(spec.get("header_row") or (1 if headers else 0))
    start_row = int(spec.get("start_row") or (header_row + 1 if headers else 1))
    if headers and header_row >= 1:
        for c_idx, h in enumerate(headers, start=1):
            cell = ws.cell(row=header_row, column=c_idx, value=h)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.border = HEADER_BORDER
            cell.alignment = HEADER_ALIGN
        ws.row_dimensions[header_row].height = 22

    formula_count = 0
    for r_offset, row_vals in enumerate(rows):
        r_idx = start_row + r_offset
        for c_idx, raw in enumerate(row_vals, start=1):
            explicit_fmt: str | None = None
            val = raw
            if isinstance(raw, dict) and "value" in raw:
                val = raw["value"]
                explicit_fmt = raw.get("number_format")
                if raw.get("type") == "date":
                    val = _parse_date_value(val)
                    explicit_fmt = explicit_fmt or "yyyy-mm-dd"
            elif c_idx in date_cols:
                val = _parse_date_value(val)
                if isinstance(val, (dt.date, dt.datetime)):
                    explicit_fmt = col_formats.get(c_idx, "yyyy-mm-dd")

            if isinstance(val, str) and val.startswith("="):
                formula_count += 1

            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            if explicit_fmt:
                cell.number_format = explicit_fmt
            elif c_idx in col_formats:
                cell.number_format = col_formats[c_idx]

    for coord, spec_val in dict(spec.get("cells") or {}).items():
        val = spec_val
        explicit_fmt = None
        if isinstance(spec_val, dict) and "value" in spec_val:
            val = spec_val["value"]
            explicit_fmt = spec_val.get("number_format")
            if spec_val.get("type") == "date":
                val = _parse_date_value(val)
                explicit_fmt = explicit_fmt or "yyyy-mm-dd"
        if isinstance(val, str) and val.startswith("="):
            formula_count += 1
        ws[coord] = val
        if explicit_fmt:
            ws[coord].number_format = explicit_fmt

    for coord, fmt in cell_formats.items():
        ws[coord].number_format = fmt

    for coord in spec.get("bold_cells", []):
        cur = ws[coord].font or Font()
        ws[coord].font = Font(
            name=cur.name,
            size=cur.size,
            bold=True,
            italic=cur.italic,
            color=cur.color,
        )

    for rng in (spec.get("merged_cells") or spec.get("merged_ranges") or []):
        ws.merge_cells(rng)

    max_col = max(ws.max_column or 1, len(headers), max((len(r) for r in rows), default=0), 1)
    max_row = max(ws.max_row or 1, start_row - 1 + len(rows))

    default_freeze = f"A{header_row + 1}" if headers and header_row >= 1 else None
    freeze = spec.get("freeze_panes", default_freeze)
    if freeze:
        ws.freeze_panes = freeze

    table_spec = spec.get("table")
    table_name = spec.get("table_name")
    if isinstance(table_spec, dict) and table_spec.get("ref"):
        t_name = str(table_spec.get("name") or f"Table_{ws.title}").replace(" ", "_")
        tab = Table(displayName=t_name, ref=str(table_spec["ref"]))
        tab.tableStyleInfo = TableStyleInfo(
            name=str(table_spec.get("style") or "TableStyleMedium9"),
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(tab)
    elif table_name and headers and max_row >= header_row + 1:
        table_ref = f"A{header_row}:{get_column_letter(max_col)}{max_row}"
        tab = Table(displayName=table_name, ref=table_ref)
        tab.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium9",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(tab)
    elif spec.get("autofilter", bool(headers)) and headers and header_row >= 1:
        filter_end = max(header_row, start_row + len(rows) - 1)
        ws.auto_filter.ref = f"A{header_row}:{get_column_letter(max_col)}{filter_end}"

    _apply_auto_widths(ws)
    return {
        "sheet": ws.title,
        "rows": max_row,
        "cols": max_col,
        "formulas": formula_count,
    }


def _spec_from_csv(csv_path: Path, sheet_name: str) -> dict[str, Any]:
    df = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            df = pd.read_csv(csv_path, encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    if df is None:
        raise ValueError(f"Could not decode CSV file: {csv_path}")

    headers = [str(c) for c in df.columns]
    date_cols: list[int] = []
    for idx, col in enumerate(df.columns, start=1):
        series = df[col].dropna().astype(str).head(10)
        if not series.empty and all(ISO_DATE_RE.match(v.strip()) or ISO_DATETIME_RE.match(v.strip()) for v in series):
            date_cols.append(idx)

    rows: list[list[Any]] = []
    for rec in df.itertuples(index=False, name=None):
        rows.append([None if pd.isna(v) else v for v in rec])

    return {
        "sheets": [
            {
                "name": sheet_name,
                "headers": headers,
                "rows": rows,
                "date_cols": date_cols,
                "autofilter": True,
                "freeze_panes": "A2",
            }
        ]
    }


def main(argv: list[str] | None = None) -> int:
    _configure_stdio()
    parser = argparse.ArgumentParser(
        description="Create a styled .xlsx workbook from a JSON spec or CSV file.",
        epilog="Example: .venv\\Scripts\\python.exe scripts\\write_xlsx.py --spec spec.json --out out.xlsx",
    )
    src = parser.add_mutually_exclusive_group(required=True)
    src.add_argument("--spec", type=Path, help="Path to JSON workbook specification")
    src.add_argument("--csv", type=Path, help="Path to CSV input file")
    parser.add_argument("--out", type=Path, required=True, help="Output .xlsx path")
    parser.add_argument("--sheet-name", default="Data", help="Sheet name when using --csv (default: Data)")
    parser.add_argument("--overwrite", action="store_true", help="Allow overwriting an existing --out file")
    args = parser.parse_args(argv)

    if args.out.exists() and not args.overwrite:
        print(f"Error: Output file already exists: {args.out}. Pass --overwrite to replace it.", file=sys.stderr)
        return 1

    try:
        if args.spec:
            if not args.spec.exists():
                print(f"Error: Spec file not found: {args.spec}", file=sys.stderr)
                return 1
            spec = json.loads(args.spec.read_text(encoding="utf-8"))
        else:
            if not args.csv.exists():
                print(f"Error: CSV file not found: {args.csv}", file=sys.stderr)
                return 1
            spec = _spec_from_csv(args.csv, args.sheet_name)

        sheets_spec = spec.get("sheets", [])
        if not sheets_spec:
            print("Error: Spec must define a non-empty 'sheets' list.", file=sys.stderr)
            return 1

        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        summaries: list[dict[str, Any]] = []
        total_formulas = 0
        for s_spec in sheets_spec:
            name = str(s_spec.get("name", f"Sheet{len(wb.sheetnames) + 1}"))
            ws = wb.create_sheet(title=name)
            summary = _write_sheet(ws, s_spec)
            summaries.append(summary)
            total_formulas += summary["formulas"]

        args.out.parent.mkdir(parents=True, exist_ok=True)
        wb.save(args.out)
    except PermissionError:
        print(
            f"PermissionError: Cannot write '{args.out}'. If it is open in Microsoft Excel, please close it and retry.",
            file=sys.stderr,
        )
        return 2
    except Exception as exc:
        print(f"Error creating workbook: {exc}", file=sys.stderr)
        return 1

    print(f"Wrote: {args.out}")
    for s in summaries:
        print(f"  [Sheet] {s['sheet']}: {s['rows']} rows x {s['cols']} cols, formulas={s['formulas']}")
    if total_formulas > 0:
        print("Next: Run recalc_check.py to populate cached formula values and verify zero errors.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
