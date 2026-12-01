"""Apply structured JSON operations to an existing Excel workbook without overwriting the original.

Defaults to saving <name>_edited.xlsx next to the source file and refuses to
overwrite the input path. Preserves VBA macros (keep_vba=True) for .xlsm files.

Examples (Windows):
  .venv\\Scripts\\python.exe scripts\\edit_xlsx.py report.xlsx --ops ops.json
  .venv\\Scripts\\python.exe scripts\\edit_xlsx.py macro.xlsm --ops ops.json --out macro_edited.xlsm
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries

ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
ISO_DATETIME_RE = re.compile(r"^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(:\d{2})?$")


def _configure_stdio() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def _check_risky_objects(path: Path) -> list[str]:
    found: list[str] = []
    try:
        with zipfile.ZipFile(path, "r") as zf:
            names = [n.lower() for n in zf.namelist()]
            for label, prefix in (
                ("charts", "xl/charts/"),
                ("drawings/shapes/images", "xl/drawings/"),
                ("pivots", "xl/pivottables/"),
                ("slicers", "xl/slicers/"),
                ("form_controls", "xl/ctrlprops/"),
            ):
                if any(n.startswith(prefix) and n.endswith(".xml") for n in names):
                    found.append(label)
    except zipfile.BadZipFile:
        pass
    return found


def _coerce_value(val: Any, explicit_type: str = "auto") -> Any:
    if val is None:
        return None
    if explicit_type == "text":
        return str(val)
    if explicit_type == "date":
        if isinstance(val, (dt.date, dt.datetime)):
            return val
        s = str(val).strip()
        if ISO_DATE_RE.match(s):
            return dt.date.fromisoformat(s)
        if ISO_DATETIME_RE.match(s):
            return dt.datetime.fromisoformat(s.replace(" ", "T"))
        raise ValueError(f"Invalid ISO date string: {val}")
    if explicit_type == "number":
        if isinstance(val, (int, float)):
            return val
        s = str(val).strip()
        return int(s) if re.fullmatch(r"-?\d+", s) else float(s)
    # auto
    if isinstance(val, str):
        s = val.strip()
        if ISO_DATE_RE.match(s):
            return dt.date.fromisoformat(s)
    return val


def _col_to_index(col: int | str) -> int:
    if isinstance(col, int):
        return col
    if col.isdigit():
        return int(col)
    return column_index_from_string(col.upper())


def _apply_format_to_cell(cell: openpyxl.cell.cell.Cell, op: dict[str, Any]) -> None:
    if "number_format" in op and op["number_format"]:
        cell.number_format = op["number_format"]
    if any(k in op for k in ("bold", "italic", "font_color", "font_size")):
        old = cell.font or Font()
        cell.font = Font(
            name=old.name,
            size=op.get("font_size", old.size),
            bold=op.get("bold", old.bold),
            italic=op.get("italic", old.italic),
            color=op.get("font_color", old.color),
        )
    if "fill" in op and op["fill"]:
        color = str(op["fill"]).lstrip("#")
        cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
    if "align" in op and op["align"]:
        old_a = cell.alignment or Alignment()
        cell.alignment = Alignment(horizontal=op["align"], vertical=old_a.vertical)


def _apply_ops(wb: openpyxl.Workbook, ops: list[dict[str, Any]]) -> dict[str, Any]:
    stats = {
        "cells_updated": 0,
        "rows_appended": 0,
        "cols_inserted": 0,
        "rows_inserted": 0,
        "formats_applied": 0,
        "formulas_written": 0,
        "sheets_added": [],
        "sheets_renamed": [],
        "sheets_deleted": [],
    }

    for idx, op in enumerate(ops, start=1):
        kind = op.get("op")
        if not kind:
            raise ValueError(f"Operation #{idx} is missing required 'op' key.")

        if kind == "add_sheet":
            name = op["name"]
            if name in wb.sheetnames:
                raise ValueError(f"Sheet '{name}' already exists.")
            ws = wb.create_sheet(title=name, index=op.get("index"))
            if "headers" in op and op["headers"]:
                for c_idx, h in enumerate(op["headers"], start=1):
                    c = ws.cell(row=1, column=c_idx, value=h)
                    c.font = Font(bold=True)
                    stats["cells_updated"] += 1
            stats["sheets_added"].append(name)

        elif kind == "rename_sheet":
            old_name = op["old"]
            new_name = op["new"]
            if old_name not in wb.sheetnames:
                raise ValueError(f"Sheet '{old_name}' not found.")
            wb[old_name].title = new_name
            stats["sheets_renamed"].append(f"{old_name}->{new_name}")

        elif kind == "delete_sheet":
            target = op.get("sheet") or op.get("name")
            if not target:
                raise ValueError("delete_sheet requires 'sheet' or 'name'.")
            if target not in wb.sheetnames:
                raise ValueError(f"Sheet '{target}' not found.")
            if len(wb.sheetnames) <= 1:
                raise ValueError("Cannot delete the only remaining sheet in a workbook.")
            wb.remove(wb[target])
            stats["sheets_deleted"].append(target)

        elif kind == "set_cell":
            ws = wb[op["sheet"]]
            val = _coerce_value(op.get("value"), op.get("type", "auto"))
            cell = ws[op["cell"]]
            cell.value = val
            if isinstance(val, str) and val.startswith("="):
                stats["formulas_written"] += 1
            if op.get("number_format"):
                cell.number_format = op["number_format"]
            elif isinstance(val, (dt.date, dt.datetime)) and cell.number_format == "General":
                cell.number_format = "yyyy-mm-dd"
            stats["cells_updated"] += 1

        elif kind == "set_range":
            ws = wb[op["sheet"]]
            anchor = op.get("start") or op.get("range")
            if not anchor:
                raise ValueError("set_range requires 'start' (e.g. 'B2').")
            min_c, min_r, _, _ = range_boundaries(anchor)
            values = op["values"]
            num_fmt = op.get("number_format")
            for r_off, row_vals in enumerate(values):
                for c_off, raw in enumerate(row_vals):
                    val = _coerce_value(raw, op.get("type", "auto"))
                    cell = ws.cell(row=min_r + r_off, column=min_c + c_off, value=val)
                    if isinstance(val, str) and val.startswith("="):
                        stats["formulas_written"] += 1
                    if num_fmt:
                        cell.number_format = num_fmt
                    elif isinstance(val, (dt.date, dt.datetime)) and cell.number_format == "General":
                        cell.number_format = "yyyy-mm-dd"
                    stats["cells_updated"] += 1

        elif kind == "append_rows":
            ws = wb[op["sheet"]]
            col_formats = {_col_to_index(k): v for k, v in op.get("column_formats", {}).items()}
            date_cols = {_col_to_index(c) for c in op.get("date_columns", [])}
            for row_vals in op["rows"]:
                r_idx = (ws.max_row or 0) + 1
                if r_idx == 1 and all(c.value is None for c in ws[1]):
                    r_idx = 1
                for c_idx, raw in enumerate(row_vals, start=1):
                    val = _coerce_value(raw, "date" if c_idx in date_cols else "auto")
                    cell = ws.cell(row=r_idx, column=c_idx, value=val)
                    if isinstance(val, str) and val.startswith("="):
                        stats["formulas_written"] += 1
                    if c_idx in col_formats:
                        cell.number_format = col_formats[c_idx]
                    elif isinstance(val, (dt.date, dt.datetime)):
                        cell.number_format = "yyyy-mm-dd"
                    stats["cells_updated"] += 1
                stats["rows_appended"] += 1

        elif kind == "set_format":
            ws = wb[op["sheet"]]
            target_range = op.get("range") or op.get("cell")
            if not target_range:
                raise ValueError("set_format requires 'range' or 'cell'.")
            min_c, min_r, max_c, max_r = range_boundaries(target_range)
            max_c = max_c or min_c
            max_r = max_r or min_r
            for r in range(min_r, max_r + 1):
                for c in range(min_c, max_c + 1):
                    _apply_format_to_cell(ws.cell(row=r, column=c), op)
                    stats["formats_applied"] += 1

        elif kind == "insert_cols":
            ws = wb[op["sheet"]]
            col_idx = _col_to_index(op["idx"])
            amount = int(op.get("amount", 1))
            ws.insert_cols(idx=col_idx, amount=amount)
            stats["cols_inserted"] += amount
            if op.get("header") is not None:
                h_row = int(op.get("header_row", 1))
                cell = ws.cell(row=h_row, column=col_idx, value=op["header"])
                cell.font = Font(bold=True)
                stats["cells_updated"] += 1

        elif kind == "insert_rows":
            ws = wb[op["sheet"]]
            row_idx = int(op["idx"])
            amount = int(op.get("amount", 1))
            ws.insert_rows(idx=row_idx, amount=amount)
            stats["rows_inserted"] += amount

        elif kind == "auto_width":
            ws = wb[op["sheet"]]
            for c_idx in range(1, (ws.max_column or 0) + 1):
                max_len = max(
                    (
                        14 if isinstance(v, str) and v.startswith("=") else len(str(v or ""))
                        for v in (ws.cell(row=r, column=c_idx).value for r in range(1, (ws.max_row or 0) + 1))
                    ),
                    default=8,
                )
                ws.column_dimensions[get_column_letter(c_idx)].width = max(10, min(45, max_len + 4))

        else:
            raise ValueError(f"Unsupported operation '{kind}' at index #{idx}.")

    return stats


def main(argv: list[str] | None = None) -> int:
    _configure_stdio()
    parser = argparse.ArgumentParser(
        description="Edit an Excel workbook safely without overwriting the original.",
        epilog="Example: .venv\\Scripts\\python.exe scripts\\edit_xlsx.py report.xlsx --ops ops.json",
    )
    parser.add_argument("file", type=Path, help="Source .xlsx/.xlsm file")
    parser.add_argument("--ops", type=Path, required=True, help="JSON file with edit operations")
    parser.add_argument("--out", type=Path, default=None, help="Output path (default: <name>_edited.<ext>)")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite --out if it already exists")
    args = parser.parse_args(argv)

    src = args.file
    if not src.exists():
        print(f"Error: Source file not found: {src}", file=sys.stderr)
        return 1
    if not args.ops.exists():
        print(f"Error: Ops file not found: {args.ops}", file=sys.stderr)
        return 1

    out = args.out or src.with_name(f"{src.stem}_edited{src.suffix}")
    if str(out.resolve()).lower() == str(src.resolve()).lower():
        print("Error: Refusing to overwrite the original input file. Choose a different --out path.", file=sys.stderr)
        return 1
    if out.exists() and not args.overwrite:
        print(f"Error: Output file already exists: {out}. Pass --overwrite to replace it.", file=sys.stderr)
        return 1

    try:
        raw_ops = json.loads(args.ops.read_text(encoding="utf-8"))
        ops = raw_ops["ops"] if isinstance(raw_ops, dict) and "ops" in raw_ops else raw_ops
        if not isinstance(ops, list):
            print("Error: Ops JSON must be a list of operations or {'ops': [...]}.", file=sys.stderr)
            return 1

        risky = _check_risky_objects(src)
        if risky:
            print(
                f"Warning: Source workbook contains {', '.join(risky)}. "
                "openpyxl may drop charts/shapes/slicers/pivots on save — inspect output carefully.",
                file=sys.stderr,
            )

        keep_vba = src.suffix.lower() in {".xlsm", ".xltm"}
        wb = openpyxl.load_workbook(src, data_only=False, keep_vba=keep_vba)
        try:
            stats = _apply_ops(wb, ops)
            out.parent.mkdir(parents=True, exist_ok=True)
            wb.save(out)
        finally:
            wb.close()
    except PermissionError:
        print(
            f"PermissionError: Cannot access '{src}' or '{out}'. If open in Microsoft Excel, close it and retry.",
            file=sys.stderr,
        )
        return 2
    except Exception as exc:
        print(f"Error editing '{src}': {exc}", file=sys.stderr)
        return 1

    print(f"Edited: {src} -> {out}")
    print(
        f"Summary: cells_updated={stats['cells_updated']}, rows_appended={stats['rows_appended']}, "
        f"cols_inserted={stats['cols_inserted']}, formats_applied={stats['formats_applied']}, "
        f"formulas_written={stats['formulas_written']}"
    )
    if stats["sheets_added"]:
        print(f"  Sheets added: {stats['sheets_added']}")
    if stats["sheets_renamed"]:
        print(f"  Sheets renamed: {stats['sheets_renamed']}")
    if stats["sheets_deleted"]:
        print(f"  Sheets deleted: {stats['sheets_deleted']}")
    if stats["formulas_written"] > 0:
        print("Next: Run recalc_check.py on the edited workbook to update cached formula values.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
