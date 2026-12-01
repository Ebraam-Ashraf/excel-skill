"""End-to-end smoke test suite for the excel-readwrite skill scripts.

Examples (Windows PowerShell):
  .venv\\Scripts\\python.exe .agents\\skills\\excel-readwrite\\tests\\smoke_test.py
"""

from __future__ import annotations

import datetime as dt
import json
import subprocess
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Callable


def _configure_stdio() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")


SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = SKILL_ROOT / "scripts"
PY = sys.executable


@dataclass
class TestResult:
    name: str
    passed: bool
    detail: str


def _run_script(script_name: str, args: list[str]) -> subprocess.CompletedProcess[str]:
    script_path = SCRIPTS_DIR / script_name
    return subprocess.run(
        [PY, str(script_path), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
    )


def main() -> int:
    _configure_stdio()
    results: list[TestResult] = []

    with tempfile.TemporaryDirectory(prefix="excel_skill_smoke_") as tmpdir:
        tmp = Path(tmpdir)
        spec_path = tmp / "spec.json"
        sample_xlsx = tmp / "sample.xlsx"
        csv_path = tmp / "input.csv"
        csv_xlsx = tmp / "from_csv.xlsx"
        ops_path = tmp / "ops.json"
        edited_xlsx = tmp / "sample_edited.xlsx"
        bad_xlsx = tmp / "bad_formula.xlsx"

        spec = {
            "sheets": [
                {
                    "name": "Sales",
                    "headers": ["Date", "Item", "Qty", "Unit Price", "Total"],
                    "rows": [
                        ["2026-01-10", "Steel Beam", 4, 250.5, "=C2*D2"],
                        ["2026-01-11", "Cement Bag", 20, 12.0, "=C3*D3"],
                        ["2026-01-12", "Rebar", 10, 45.0, "=C4*D4"],
                    ],
                    "date_columns": ["Date"],
                    "column_formats": {
                        "Qty": "#,##0",
                        "Unit Price": "#,##0.00",
                        "Total": "#,##0.00",
                    },
                    "cells": {
                        "D5": "Grand Total",
                        "E5": "=SUM(E2:E4)",
                    },
                    "cell_formats": {"E5": "#,##0.00"},
                    "bold_cells": ["D5", "E5"],
                    "table": {"name": "OrdersTable", "ref": "A1:E4"},
                },
                {
                    "name": "Summary",
                    "banner": {"cell": "A1", "text": "Monthly Sales Summary", "merge": "A1:C1"},
                    "headers": ["Metric", "Value", "Note"],
                    "header_row": 2,
                    "rows": [
                        ["Total Revenue", "=Sales!E5", "Linked to Sales"],
                        ["Target Attainment", "=B3/2000", "Target 2,000"],
                    ],
                    "cell_formats": {
                        "B3": "#,##0.00",
                        "B4": "0.0%",
                    },
                },
            ]
        }
        spec_path.write_text(json.dumps(spec, indent=2), encoding="utf-8")
        csv_path.write_text("Date,Region,Amount\n2026-02-01,Cairo,1500\n2026-02-02,Alex,2250\n", encoding="utf-8")

        def run_case(name: str, fn: Callable[[], str]) -> None:
            try:
                detail = fn()
                results.append(TestResult(name=name, passed=True, detail=detail))
            except Exception as exc:
                results.append(TestResult(name=name, passed=False, detail=str(exc)))

        # 1. write_xlsx --spec
        def t_write_spec() -> str:
            proc = _run_script("write_xlsx.py", ["--spec", str(spec_path), "--out", str(sample_xlsx)])
            assert proc.returncode == 0, proc.stderr or proc.stdout
            assert sample_xlsx.exists(), "sample.xlsx was not created"
            import openpyxl

            wb = openpyxl.load_workbook(sample_xlsx, data_only=False)
            try:
                assert wb.sheetnames == ["Sales", "Summary"], wb.sheetnames
                ws = wb["Sales"]
                assert isinstance(ws["A2"].value, (dt.date, dt.datetime)), type(ws["A2"].value)
                assert ws["E2"].value == "=C2*D2", ws["E2"].value
                assert ws["E5"].value == "=SUM(E2:E4)", ws["E5"].value
                assert "OrdersTable" in ws.tables, list(ws.tables.keys())
                assert len(wb["Summary"].merged_cells.ranges) == 1
            finally:
                wb.close()
            return "Created Sales + Summary with dates, formulas, table, merged banner"

        run_case("1. write_xlsx (--spec)", t_write_spec)

        # 2. write_xlsx --csv
        def t_write_csv() -> str:
            proc = _run_script("write_xlsx.py", ["--csv", str(csv_path), "--out", str(csv_xlsx), "--sheet-name", "Regions"])
            assert proc.returncode == 0, proc.stderr or proc.stdout
            assert csv_xlsx.exists(), "from_csv.xlsx missing"
            return "Converted CSV to styled .xlsx (Regions)"

        run_case("2. write_xlsx (--csv)", t_write_csv)

        # 3. inspect_xlsx
        def t_inspect() -> str:
            proc = _run_script("inspect_xlsx.py", [str(sample_xlsx)])
            assert proc.returncode == 0, proc.stderr or proc.stdout
            out = proc.stdout
            for needle in ("Sales", "Summary", "OrdersTable", "formulas=4", "formulas=2", "merged=1"):
                assert needle in out, f"Missing {needle!r} in inspect output:\n{out}"
            return "Detected sheets, formulas, merged cells, and OrdersTable"

        run_case("3. inspect_xlsx", t_inspect)

        # 4. read_xlsx (formulas across markdown/csv/json)
        def t_read_formulas() -> str:
            p_md = _run_script(
                "read_xlsx.py",
                [str(sample_xlsx), "--sheet", "Sales", "--range", "A1:E5", "--format", "markdown", "--mode", "formulas"],
            )
            assert p_md.returncode == 0, p_md.stderr
            assert "=C2*D2" in p_md.stdout and "=SUM(E2:E4)" in p_md.stdout, p_md.stdout

            p_json = _run_script(
                "read_xlsx.py",
                [str(sample_xlsx), "--sheet", "Summary", "--range", "A2:C4", "--format", "json", "--mode", "formulas"],
            )
            assert p_json.returncode == 0, p_json.stderr
            payload = json.loads(p_json.stdout)
            assert payload["rows"][1][1] == "=Sales!E5", payload
            return "Verified formulas output in markdown and json"

        run_case("4. read_xlsx (formulas)", t_read_formulas)

        recalc_state = {"initial_engine": "none"}

        # 5. recalc_check on sample.xlsx
        def t_recalc_initial() -> str:
            proc = _run_script("recalc_check.py", [str(sample_xlsx), "--json"])
            assert proc.returncode == 0, f"exit={proc.returncode}\n{proc.stdout}\n{proc.stderr}"
            report = json.loads(proc.stdout)
            engine = report["recalc_engine"]
            recalc_state["initial_engine"] = engine
            assert report["total_formulas"] == 6, report
            assert report["error_count"] == 0, report
            if engine in ("excel_com", "libreoffice"):
                import openpyxl

                wb_v = openpyxl.load_workbook(sample_xlsx, data_only=True)
                try:
                    total = wb_v["Sales"]["E5"].value
                    assert total == 1692.0, f"Expected 1692.0, got {total!r}"
                    pct = wb_v["Summary"]["B4"].value
                    assert pct is not None and abs(float(pct) - 0.846) < 1e-6, f"Expected 0.846, got {pct!r}"
                finally:
                    wb_v.close()
                return f"Recalculated clean (engine={engine}, formulas=6, errors=0)"
            assert report["warnings"], f"Expected warning when engine=none: {report}"
            return f"Verified formulas=6, errors=0 (engine=none: warning emitted; Excel license expired / no LibreOffice)"

        run_case("5. recalc_check (initial)", t_recalc_initial)

        # 6. read_xlsx (values after recalc)
        def t_read_values() -> str:
            proc = _run_script(
                "read_xlsx.py",
                [str(sample_xlsx), "--sheet", "Sales", "--range", "D5:E5", "--format", "csv", "--mode", "values"],
            )
            assert proc.returncode == 0, proc.stderr
            assert "Grand Total" in proc.stdout, proc.stdout
            if recalc_state["initial_engine"] != "none":
                assert "1692" in proc.stdout, proc.stdout
                return f"Read cached total: {proc.stdout.strip()}"
            return f"Read row cleanly: {proc.stdout.strip()} (E5 uncached because engine=none)"

        run_case("6. read_xlsx (values)", t_read_values)

        # 7. edit_xlsx (all core operations + default _edited output)
        def t_edit() -> str:
            ops = [
                {"op": "set_cell", "sheet": "Sales", "cell": "C2", "value": 6},
                {"op": "set_cell", "sheet": "Sales", "cell": "A6", "value": "2026-01-15", "type": "date"},
                {"op": "set_range", "sheet": "Sales", "start": "B6", "values": [["Sand", 5, 30.0, "=C6*D6"]]},
                {"op": "set_cell", "sheet": "Sales", "cell": "E5", "value": "=SUM(E2:E4)+E6"},
                {"op": "set_format", "sheet": "Sales", "range": "D6:E6", "number_format": "#,##0.00", "bold": True},
                {"op": "add_sheet", "name": "Temp"},
                {"op": "rename_sheet", "old": "Temp", "new": "Staging"},
                {"op": "append_rows", "sheet": "Staging", "rows": [["2026-02-01", "Extra", 100]], "date_columns": [1]},
                {"op": "insert_cols", "sheet": "Staging", "idx": 2, "amount": 1, "header": "Category", "header_row": 1},
                {"op": "add_sheet", "name": "DropMe"},
                {"op": "delete_sheet", "name": "DropMe"},
            ]
            ops_path.write_text(json.dumps(ops, indent=2), encoding="utf-8")
            proc = _run_script("edit_xlsx.py", [str(sample_xlsx), "--ops", str(ops_path)])
            assert proc.returncode == 0, proc.stderr or proc.stdout
            assert edited_xlsx.exists(), "sample_edited.xlsx was not created"

            import openpyxl

            wb_orig = openpyxl.load_workbook(sample_xlsx, data_only=False)
            try:
                assert wb_orig["Sales"]["C2"].value == 4, "Original workbook was modified!"
            finally:
                wb_orig.close()
            return "Applied 11 ops to sample_edited.xlsx; original untouched"

        run_case("7. edit_xlsx (all ops)", t_edit)

        # 8. recalc_check on edited + verify formulas survived!
        def t_recalc_edited() -> str:
            proc = _run_script("recalc_check.py", [str(edited_xlsx), "--json"])
            assert proc.returncode == 0, f"exit={proc.returncode}\n{proc.stdout}\n{proc.stderr}"
            report = json.loads(proc.stdout)
            engine = report["recalc_engine"]
            assert report["error_count"] == 0, report
            import openpyxl

            wb_f = openpyxl.load_workbook(edited_xlsx, data_only=False)
            wb_v = openpyxl.load_workbook(edited_xlsx, data_only=True)
            try:
                assert wb_f["Sales"]["E2"].value == "=C2*D2"
                assert wb_f["Sales"]["E5"].value == "=SUM(E2:E4)+E6"
                assert wb_f["Summary"]["B3"].value == "=Sales!E5"
                assert isinstance(wb_f["Sales"]["A6"].value, (dt.date, dt.datetime))
                assert "Staging" in wb_f.sheetnames and "DropMe" not in wb_f.sheetnames
                if engine in ("excel_com", "libreoffice"):
                    assert wb_v["Sales"]["E2"].value == 1503.0, wb_v["Sales"]["E2"].value
                    assert wb_v["Sales"]["E5"].value == 2343.0, wb_v["Sales"]["E5"].value
                    assert wb_v["Summary"]["B3"].value == 2343.0, wb_v["Summary"]["B3"].value
                    return f"Formulas survived edit; Sales!E5=2343.0 and Summary!B3=2343.0 verified (engine={engine})"
            finally:
                wb_f.close()
                wb_v.close()
            assert report["warnings"], f"Expected warning when engine=none: {report}"
            return "All formulas & dates survived edit (engine=none: cached values require licensed Excel or LibreOffice)"

        run_case("8. recalc_check + formula survival", t_recalc_edited)

        # 9. recalc_check catches formula errors and exits non-zero
        def t_recalc_error() -> str:
            import openpyxl

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Errors"
            ws["A1"] = 10
            ws["B1"] = 0
            ws["C1"] = "=A1/B1"
            ws["D1"] = "#REF!"
            wb.save(bad_xlsx)
            wb.close()

            proc = _run_script("recalc_check.py", [str(bad_xlsx)])
            assert proc.returncode != 0, (
                f"Expected non-zero exit for error cells, got {proc.returncode}. "
                f"stdout={proc.stdout!r} stderr={proc.stderr!r}"
            )
            assert "Errors!D1" in proc.stdout and "#REF!" in proc.stdout, proc.stdout
            if "engine=excel_com" in proc.stdout or "engine=libreoffice" in proc.stdout:
                assert "Errors!C1" in proc.stdout and "#DIV/0!" in proc.stdout, proc.stdout
                return "Caught Errors!C1 (#DIV/0!) and Errors!D1 (#REF!) with non-zero exit code"
            return "Caught Errors!D1 (#REF!) with non-zero exit code (engine=none)"

        run_case("9. recalc_check (error detection)", t_recalc_error)

    print("\n| # | Test Case | Status | Details |")
    print("| :--- | :--- | :--- | :--- |")
    for idx, res in enumerate(results, start=1):
        status = "PASS" if res.passed else "FAIL"
        clean_detail = res.detail.replace("\n", " ").replace("|", "\\|")
        print(f"| {idx} | {res.name} | {status} | {clean_detail} |")

    passed_count = sum(1 for r in results if r.passed)
    print(f"\nSummary: {passed_count}/{len(results)} passed.")
    return 0 if passed_count == len(results) else 1


if __name__ == "__main__":
    raise SystemExit(main())
