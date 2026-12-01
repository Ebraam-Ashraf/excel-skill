"""Recalculate an Excel workbook and check every sheet for formula error values.

Recalculation order:
  1. Microsoft Excel COM (pywin32)
  2. LibreOffice headless (soffice)
  3. Warn if neither is installed, then still scan cached values

Examples (Windows):
  .venv\\Scripts\\python.exe scripts\\recalc_check.py "C:\\data\\report_edited.xlsx"
  .venv\\Scripts\\python.exe scripts\\recalc_check.py "C:\\data\\report_edited.xlsx" --json
"""

from __future__ import annotations

import argparse
import gc
import json
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Any

import openpyxl

EXCEL_ERRORS = frozenset({"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"})


def _configure_stdio() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")


def _find_soffice() -> Path | None:
    which = shutil.which("soffice")
    if which:
        return Path(which)
    for candidate in (
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
    ):
        if candidate.exists():
            return candidate
    return None


def _recalc_excel_com(path: Path) -> tuple[bool, str]:
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError:
        return False, "pywin32 not installed"

    abs_path = str(path.resolve())
    last_err = ""
    for attempt in range(2):
        excel = None
        wb = None
        pythoncom.CoInitialize()
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.AskToUpdateLinks = False
            wb = excel.Workbooks.Open(abs_path, UpdateLinks=0, ReadOnly=False)
            excel.CalculateFullRebuild()
            wb.Save()
            wb.Close(SaveChanges=False)
            wb = None
            return True, "excel_com"
        except PermissionError:
            raise
        except Exception as exc:
            msg = str(exc)
            low = msg.lower()
            if "cannot access" in low or "being used by another process" in low or "0x800a03ec" in low:
                raise PermissionError(msg) from exc
            if "license" in low or "expired" in low or "-2146827284" in low:
                last_err = "Excel COM license expired; install LibreOffice or activate Office for reliable recalculation"
            else:
                last_err = f"Excel COM failed: {msg}"
        finally:
            if wb is not None:
                try:
                    wb.Close(SaveChanges=False)
                except Exception:
                    pass
                wb = None
            if excel is not None:
                try:
                    excel.Quit()
                except Exception:
                    pass
                excel = None
            gc.collect()
            pythoncom.CoUninitialize()
        if attempt == 0:
            time.sleep(0.6)
    return False, last_err


def _recalc_libreoffice(path: Path, timeout: int) -> tuple[bool, str]:
    soffice = _find_soffice()
    if not soffice:
        return False, "LibreOffice soffice not found"

    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        cmd = [
            str(soffice),
            "--headless",
            "--norestore",
            "--convert-to",
            path.suffix.lstrip("."),
            "--outdir",
            str(tmp),
            str(path.resolve()),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        converted = tmp / path.name
        if proc.returncode != 0 or not converted.exists():
            return False, f"LibreOffice exited {proc.returncode}: {proc.stderr.strip()}"
        shutil.copy2(converted, path)
    return True, "libreoffice"


def _scan_errors(path: Path) -> dict[str, Any]:
    wb_val = openpyxl.load_workbook(path, read_only=True, data_only=True)
    wb_fml = openpyxl.load_workbook(path, read_only=True, data_only=False)
    errors: list[dict[str, str]] = []
    total_formulas = 0
    uncached_formulas = 0

    try:
        for sheet_name in wb_val.sheetnames:
            ws_v = wb_val[sheet_name]
            ws_f = wb_fml[sheet_name]
            max_r = max(ws_v.max_row or 0, ws_f.max_row or 0)
            max_c = max(ws_v.max_column or 0, ws_f.max_column or 0)
            if max_r == 0 or max_c == 0:
                continue

            iter_v = ws_v.iter_rows(min_row=1, max_row=max_r, max_col=max_c, values_only=True)
            iter_f = ws_f.iter_rows(min_row=1, max_row=max_r, max_col=max_c, values_only=True)
            for r_idx, (row_v, row_f) in enumerate(zip(iter_v, iter_f), start=1):
                for c_idx, (val, fml) in enumerate(zip(row_v, row_f), start=1):
                    is_formula = isinstance(fml, str) and fml.startswith("=")
                    if is_formula:
                        total_formulas += 1
                        if val is None:
                            uncached_formulas += 1
                    if isinstance(val, str):
                        stripped = val.strip()
                        if stripped in EXCEL_ERRORS:
                            col_letter = openpyxl.utils.get_column_letter(c_idx)
                            errors.append(
                                {
                                    "cell": f"{sheet_name}!{col_letter}{r_idx}",
                                    "error": stripped,
                                    "formula": str(fml) if is_formula else "",
                                }
                            )
    finally:
        wb_val.close()
        wb_fml.close()

    return {
        "total_formulas": total_formulas,
        "uncached_formulas": uncached_formulas,
        "error_count": len(errors),
        "errors": errors,
    }


def main(argv: list[str] | None = None) -> int:
    _configure_stdio()
    parser = argparse.ArgumentParser(
        description="Recalculate an Excel workbook (Excel COM -> LibreOffice) and report formula errors.",
        epilog="Example: .venv\\Scripts\\python.exe scripts\\recalc_check.py report_edited.xlsx",
    )
    parser.add_argument("file", type=Path, help="Path to .xlsx/.xlsm workbook")
    parser.add_argument(
        "--engine",
        choices=["auto", "excel", "libreoffice", "none"],
        default="auto",
        help="Recalculation engine (default: auto)",
    )
    parser.add_argument("--timeout", type=int, default=60, help="LibreOffice timeout in seconds (default: 60)")
    parser.add_argument("--json", action="store_true", help="Output structured JSON")
    args = parser.parse_args(argv)

    path = args.file
    if not path.exists():
        print(f"Error: File not found: {path}", file=sys.stderr)
        return 1

    recalc_engine = "none"
    warnings: list[str] = []

    try:
        if args.engine in ("auto", "excel"):
            ok, msg = _recalc_excel_com(path)
            if ok:
                recalc_engine = msg
            elif args.engine == "excel":
                print(f"Error: {msg}", file=sys.stderr)
                return 1
            else:
                warnings.append(f"Excel COM unavailable ({msg}); trying LibreOffice.")

        if recalc_engine == "none" and args.engine in ("auto", "libreoffice"):
            ok, msg = _recalc_libreoffice(path, args.timeout)
            if ok:
                recalc_engine = msg
            elif args.engine == "libreoffice":
                print(f"Error: {msg}", file=sys.stderr)
                return 1
            else:
                warnings.append(
                    "WARNING: Neither Microsoft Excel COM nor LibreOffice headless was available; "
                    "checking existing cached values only."
                )

        scan = _scan_errors(path)
    except PermissionError:
        print(
            f"PermissionError: Cannot recalculate '{path}'. If it is open in Microsoft Excel, close it and retry.",
            file=sys.stderr,
        )
        return 2
    except Exception as exc:
        print(f"Error recalculating/checking '{path}': {exc}", file=sys.stderr)
        return 1

    report = {
        "file": str(path),
        "recalc_engine": recalc_engine,
        "warnings": warnings,
        **scan,
    }

    if args.json:
        print(json.dumps(report, indent=2, ensure_ascii=False))
    else:
        print(f"Recalc Check: {path} (engine={recalc_engine})")
        for w in warnings:
            print(f"  {w}")
        print(
            f"  Formulas: {scan['total_formulas']} | Uncached: {scan['uncached_formulas']} | "
            f"Errors: {scan['error_count']}"
        )
        for err in scan["errors"]:
            fml_note = f" (formula: {err['formula']})" if err["formula"] else ""
            print(f"  ERROR {err['cell']}: {err['error']}{fml_note}")

    return 1 if scan["error_count"] > 0 else 0


if __name__ == "__main__":
    raise SystemExit(main())
