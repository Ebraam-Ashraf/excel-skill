"""Inspect an Excel (.xlsx/.xlsm/.xls) or CSV file and print a compact summary.

Examples (Windows PowerShell):
  .venv\\Scripts\\python.exe .agents\\skills\\excel-readwrite\\scripts\\inspect_xlsx.py "C:\\data\\report.xlsx"
  .venv\\Scripts\\python.exe .agents\\skills\\excel-readwrite\\scripts\\inspect_xlsx.py "C:\\data\\report.xlsx" --sample-rows 5 --max-cols 10
  .venv\\Scripts\\python.exe .agents\\skills\\excel-readwrite\\scripts\\inspect_xlsx.py "C:\\data\\export.csv"
"""

from __future__ import annotations

import argparse
import datetime as dt
import sys
import zipfile
from pathlib import Path
from typing import Any


def _configure_stdio() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def _fmt_cell(val: Any, max_len: int = 28) -> str:
    if val is None:
        return ""
    if isinstance(val, dt.datetime):
        text = val.strftime("%Y-%m-%d %H:%M") if (val.hour or val.minute) else val.strftime("%Y-%m-%d")
    elif isinstance(val, dt.date):
        text = val.strftime("%Y-%m-%d")
    elif isinstance(val, float):
        text = f"{val:g}"
    else:
        text = str(val).replace("\r", " ").replace("\n", " ").strip()
    if len(text) > max_len:
        return text[: max_len - 1] + "…"
    return text


def _guess_header_row(rows: list[list[Any]]) -> int | None:
    """Return 1-based index of the most likely header row within sample rows."""
    best_idx: int | None = None
    best_score = -1.0
    for idx, row in enumerate(rows, start=1):
        non_empty = [v for v in row if v is not None and str(v).strip() != ""]
        if len(non_empty) < 2:
            continue
        str_count = sum(1 for v in non_empty if isinstance(v, str) and not v.startswith("="))
        score = str_count * 2.0 + len(non_empty) * 0.5
        if score > best_score:
            best_score = score
            best_idx = idx
    if best_idx is not None:
        return best_idx
    for idx, row in enumerate(rows, start=1):
        if any(v is not None and str(v).strip() != "" for v in row):
            return idx
    return None


def _inspect_zip_objects(path: Path) -> dict[str, int]:
    counts = {
        "macros": 0,
        "charts": 0,
        "images": 0,
        "pivots": 0,
        "slicers": 0,
        "drawings": 0,
        "controls": 0,
    }
    try:
        with zipfile.ZipFile(path, "r") as zf:
            for name in zf.namelist():
                low = name.lower()
                if low == "xl/vbaproject.bin":
                    counts["macros"] += 1
                elif low.startswith("xl/charts/") and low.endswith(".xml"):
                    counts["charts"] += 1
                elif low.startswith("xl/media/"):
                    counts["images"] += 1
                elif low.startswith("xl/pivottables/") and low.endswith(".xml"):
                    counts["pivots"] += 1
                elif low.startswith("xl/slicers/") and low.endswith(".xml"):
                    counts["slicers"] += 1
                elif low.startswith("xl/drawings/") and low.endswith(".xml") and "_rels" not in low:
                    counts["drawings"] += 1
                elif (low.startswith("xl/ctrlprops/") or low.startswith("xl/activex/")) and low.endswith(".xml"):
                    counts["controls"] += 1
    except zipfile.BadZipFile:
        pass
    return counts


def _inspect_tabular_pandas(path: Path, sample_rows: int, max_cols: int) -> int:
    try:
        import pandas as pd
    except ImportError as exc:
        print(f"ERROR: pandas is required to inspect {path.suffix} files ({exc}).", file=sys.stderr)
        return 1

    ext = path.suffix.lower()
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
            print(f"ERROR: Could not decode CSV {path}: {last_err}", file=sys.stderr)
            return 1
        sheets = {"CSV": df}
    else:
        try:
            sheets = pd.read_excel(path, sheet_name=None)
        except Exception as exc:
            print(f"ERROR: Failed to read {path}: {exc}", file=sys.stderr)
            return 1

    size_kb = path.stat().st_size / 1024.0
    print(f"File: {path} ({size_kb:.1f} KB) | Type: {ext} (pandas fallback) | Sheets: {len(sheets)}")
    for name, df in sheets.items():
        cols = list(df.columns)
        shown_cols = cols[:max_cols]
        extra = f" (+{len(cols) - len(shown_cols)} more)" if len(cols) > max_cols else ""
        print(f"\n[Sheet] {name} | Shape: {df.shape[0]} rows x {df.shape[1]} cols")
        print(f"  Columns: {[str(c) for c in shown_cols]}{extra}")
        head = df.head(sample_rows)
        for idx, (_, row) in enumerate(head.iterrows(), start=1):
            vals = [_fmt_cell(None if pd.isna(v) else v) for v in list(row.values)[:max_cols]]
            print(f"  Row {idx}: {vals}")
    return 0


def _inspect_openpyxl(path: Path, sample_rows: int, max_cols: int) -> int:
    try:
        import openpyxl
    except ImportError as exc:
        print(f"ERROR: openpyxl is required ({exc}).", file=sys.stderr)
        return 1

    zip_counts = _inspect_zip_objects(path)
    wb = None
    try:
        wb = openpyxl.load_workbook(path, data_only=False, keep_vba=False)
        size_kb = path.stat().st_size / 1024.0
        defined_names = list(wb.defined_names.keys())

        print(f"File: {path} ({size_kb:.1f} KB) | Sheets: {len(wb.sheetnames)}")
        if defined_names:
            preview = ", ".join(defined_names[:12])
            suffix = f" (+{len(defined_names) - 12} more)" if len(defined_names) > 12 else ""
            print(f"Defined names ({len(defined_names)}): {preview}{suffix}")
        else:
            print("Defined names: 0")

        obj_summary = ", ".join(f"{k}={v}" for k, v in zip_counts.items())
        print(f"Embedded objects (ZIP): {obj_summary}")
        risky = [k for k in ("charts", "images", "pivots", "slicers", "drawings", "controls") if zip_counts[k] > 0]
        if risky:
            print(
                f"WARNING (Rule 5): Workbook contains {', '.join(risky)}. "
                "openpyxl save may drop shapes/slicers/controls or some charts/images/pivots; use Excel COM if preserving them."
            )

        scan_rows = max(sample_rows, 15)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            max_r = ws.max_row or 0
            max_c = ws.max_column or 0
            dim = ws.calculate_dimension() if max_r and max_c else "Empty"

            # Count formulas using internal cell map when available (avoids scanning empty formatted rows).
            cells_map = getattr(ws, "_cells", None)
            if isinstance(cells_map, dict):
                formula_count = sum(
                    1 for cell in cells_map.values() if isinstance(cell.value, str) and cell.value.startswith("=")
                )
            else:
                formula_count = 0

            sample_grid: list[list[Any]] = []
            if max_r > 0 and max_c > 0:
                c_limit = min(max_c, max_cols)
                r_limit = min(max_r, scan_rows)
                for row_vals in ws.iter_rows(min_row=1, max_row=r_limit, max_col=c_limit, values_only=True):
                    sample_grid.append(list(row_vals))

            header_guess = _guess_header_row(sample_grid)
            merged = [str(rng) for rng in ws.merged_cells.ranges]
            tables = [(t.name, t.ref) for t in ws.tables.values()]
            dv_count = len(ws.data_validations.dataValidation) if ws.data_validations else 0
            cf_count = len(ws.conditional_formatting)
            s_charts = len(getattr(ws, "_charts", []))
            s_images = len(getattr(ws, "_images", []))
            s_pivots = len(getattr(ws, "_pivots", []))

            print(
                f"\n[Sheet] '{ws.title}' | state={ws.sheet_state} | dim={dim} ({max_r}x{max_c}) | "
                f"header_guess=row {header_guess if header_guess else 'none'} | formulas={formula_count}"
            )
            merged_preview = ", ".join(merged[:8]) + (f" (+{len(merged) - 8} more)" if len(merged) > 8 else "")
            print(
                f"  merged={len(merged)}"
                + (f" [{merged_preview}]" if merged else "")
                + f" | tables={len(tables)}"
                + (f" {tables}" if tables else "")
                + f" | validations={dv_count} | cond_formats={cf_count}"
            )
            if s_charts or s_images or s_pivots:
                print(f"  sheet_objects: charts={s_charts}, images={s_images}, pivots={s_pivots}")

            shown = sample_grid[:sample_rows]
            col_note = f" (first {max_cols} of {max_c} cols)" if max_c > max_cols else ""
            print(f"  First {len(shown)} row(s){col_note}:")
            for r_idx, row_vals in enumerate(shown, start=1):
                formatted = [_fmt_cell(v) for v in row_vals]
                print(f"    R{r_idx}: {formatted}")
    finally:
        if wb is not None:
            wb.close()
    return 0


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Inspect an Excel (.xlsx/.xlsm/.xls) or CSV workbook compactly."
    )
    parser.add_argument("file", type=Path, help="Path to the workbook or CSV file.")
    parser.add_argument(
        "--sample-rows",
        type=int,
        default=5,
        help="Number of top rows to display per sheet (default: 5).",
    )
    parser.add_argument(
        "--max-cols",
        type=int,
        default=12,
        help="Maximum columns to display per sample row (default: 12).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    _configure_stdio()
    args = parse_args(argv)
    path: Path = args.file

    if not path.exists():
        print(f"ERROR: File not found: {path}", file=sys.stderr)
        return 1
    if not path.is_file():
        print(f"ERROR: Not a file: {path}", file=sys.stderr)
        return 1
    if args.sample_rows < 0 or args.max_cols < 1:
        print("ERROR: --sample-rows must be >= 0 and --max-cols must be >= 1.", file=sys.stderr)
        return 1

    ext = path.suffix.lower()
    try:
        if ext in {".csv", ".xls"}:
            return _inspect_tabular_pandas(path, args.sample_rows, args.max_cols)
        if ext in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
            return _inspect_openpyxl(path, args.sample_rows, args.max_cols)
        print(f"ERROR: Unsupported file extension '{ext}'. Expected .xlsx, .xlsm, .xls, or .csv.", file=sys.stderr)
        return 1
    except PermissionError:
        print(
            f"ERROR: Permission denied reading '{path}'. Close the file if it is open in Excel and retry.",
            file=sys.stderr,
        )
        return 1
    except Exception as exc:
        print(f"ERROR: Failed to inspect '{path}': {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
