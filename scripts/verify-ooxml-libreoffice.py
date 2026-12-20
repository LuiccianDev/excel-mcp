#!/usr/bin/env python3
"""Verify generated .xlsx workbooks in headless LibreOffice Calc.

Generates representative workbooks through excel_mcp core APIs, converts them
with ``soffice --headless --convert-to xlsx`` to trigger real spreadsheet-engine
loading and formula recalculation, and asserts expected recalculated values with
zero Excel/Calc formula errors.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
import math
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
from typing import Any

import openpyxl


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from excel_mcp.core.builder import build_single_pass_workbook
from excel_mcp.core.calculations import apply_formula_secure
from excel_mcp.core.chart import create_chart_in_sheet
from excel_mcp.core.page_setup import configure_page_setup
from excel_mcp.core.structure import create_excel_table

CALC_ERROR_TOKENS: tuple[str, ...] = (
    "#NAME?",
    "#REF!",
    "#VALUE!",
    "#DIV/0!",
    "#N/A",
    "#NUM!",
    "#NULL!",
    "Err:",
)


@dataclass(frozen=True)
class FixtureExpectation:
    """Generated workbook path and expected recalculated cell values."""

    name: str
    path: Path
    expected_values: dict[tuple[str, str], Any]


def build_fixtures(work_dir: Path) -> list[FixtureExpectation]:
    """Generate representative workbooks exercising excel_mcp write APIs."""
    work_dir.mkdir(parents=True, exist_ok=True)
    fixtures: list[FixtureExpectation] = []

    # 1. Single-pass workbook with auto_totals, data validations, styling, and chart
    builder_path = work_dir / "builder_financials.xlsx"
    build_single_pass_workbook(
        filename=str(builder_path),
        sheets=[
            {
                "name": "Revenue",
                "title": "Quarterly Revenue",
                "headers": ["Quarter", "Revenue", "Units", "Margin"],
                "rows": [
                    ["Q1", 1000, 10, 0.20],
                    ["Q2", 1500, 15, 0.25],
                    ["Q3", 2000, 20, 0.30],
                    ["Q4", 2500, 25, 0.35],
                ],
                "auto_totals": {
                    "Revenue": "SUM",
                    "Units": "SUM",
                    "Margin": "AVERAGE",
                },
                "currency_columns": ["Revenue"],
                "numeric_columns": ["Units"],
                "freeze_panes": "A4",
                "auto_filter": True,
                "data_validations": [
                    {
                        "range": "A4:A7",
                        "type": "list",
                        "formula1": '"Q1,Q2,Q3,Q4"',
                    }
                ],
                "chart": {
                    "type": "bar",
                    "title": "Quarterly Revenue",
                    "data_column": 2,
                    "label_column": 1,
                },
            }
        ],
    )
    # Row 1: title banner, Row 2: blank, Row 3: headers, Rows 4-7: data, Row 8: totals
    fixtures.append(
        FixtureExpectation(
            name="builder_financials",
            path=builder_path,
            expected_values={
                ("Revenue", "B8"): 7000,
                ("Revenue", "C8"): 70,
                ("Revenue", "D8"): 0.275,
            },
        )
    )

    # 2. Cross-sheet formulas workbook
    formulas_path = work_dir / "formulas_cross_sheet.xlsx"
    build_single_pass_workbook(
        filename=str(formulas_path),
        sheets=[
            {
                "name": "Sales",
                "headers": ["Region", "Amount"],
                "rows": [
                    ["North", 120],
                    ["South", 180],
                    ["East", 250],
                    ["West", 150],
                ],
            },
            {
                "name": "Summary",
                "headers": ["Metric", "Value"],
                "rows": [
                    ["Total", 0],
                    ["Average", 0],
                    ["Status", ""],
                    ["Maximum", 0],
                ],
            },
        ],
    )
    formula_specs = [
        ("B2", "=SUM(Sales!B2:B5)"),
        ("B3", "=AVERAGE(Sales!B2:B5)"),
        ("B4", '=IF(B2>=500,"Target Met","Below Target")'),
        ("B5", "=MAX(Sales!B2:B5)"),
    ]
    for cell_ref, formula in formula_specs:
        res = apply_formula_secure(formulas_path, "Summary", cell_ref, formula)
        if res.get("status") != "success":
            raise RuntimeError(
                f"Failed applying formula {formula} to {cell_ref}: {res}"
            )

    fixtures.append(
        FixtureExpectation(
            name="formulas_cross_sheet",
            path=formulas_path,
            expected_values={
                ("Summary", "B2"): 700,
                ("Summary", "B3"): 175,
                ("Summary", "B4"): "Target Met",
                ("Summary", "B5"): 250,
            },
        )
    )

    # 3. Charts (pie, area, scatter), native table, and page setup workbook
    visuals_path = work_dir / "charts_tables_print.xlsx"
    build_single_pass_workbook(
        filename=str(visuals_path),
        sheets=[
            {
                "name": "Metrics",
                "headers": ["Month", "Sales", "Cost"],
                "rows": [
                    ["Jan", 100, 60],
                    ["Feb", 150, 80],
                    ["Mar", 200, 90],
                ],
            }
        ],
    )
    create_excel_table(
        str(visuals_path),
        range_string="A1:C4",
        table_name="MetricsTable",
        sheet_name="Metrics",
    )
    for chart_type, anchor in (("pie", "E2"), ("area", "E18"), ("scatter", "M2")):
        chart_res = create_chart_in_sheet(
            filename=str(visuals_path),
            sheet_name="Metrics",
            data_range="A1:B4",
            chart_type=chart_type,
            target_cell=anchor,
            title=f"{chart_type.title()} Chart",
            style={"show_data_labels": True, "show_legend": True},
        )
        if chart_res.get("status") != "success":
            raise RuntimeError(f"Failed creating {chart_type} chart: {chart_res}")

    configure_page_setup(
        filename=str(visuals_path),
        orientation="landscape",
        paper_size="A4",
        fit_to_width=1,
        fit_to_height=1,
        print_area="A1:C4",
        print_title_rows="1:1",
        header="Monthly Metrics",
        footer="Internal",
        center_horizontally=True,
        sheet_name="Metrics",
    )
    apply_formula_secure(visuals_path, "Metrics", "D2", "=B2-C2")
    apply_formula_secure(visuals_path, "Metrics", "D3", "=B3-C3")
    apply_formula_secure(visuals_path, "Metrics", "D4", "=B4-C4")

    fixtures.append(
        FixtureExpectation(
            name="charts_tables_print",
            path=visuals_path,
            expected_values={
                ("Metrics", "D2"): 40,
                ("Metrics", "D3"): 70,
                ("Metrics", "D4"): 110,
            },
        )
    )

    return fixtures


def find_formula_errors(workbook_path: Path) -> list[str]:
    """Scan all cells in a recalculated workbook for Excel/Calc error tokens."""
    errors: list[str] = []
    wb = openpyxl.load_workbook(workbook_path, data_only=True)
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    val = cell.value
                    if isinstance(val, str) and any(
                        val == token or val.startswith(token)
                        for token in CALC_ERROR_TOKENS
                    ):
                        errors.append(f"{ws.title}!{cell.coordinate}={val!r}")
    finally:
        wb.close()
    return errors


def verify_recalculated_workbook(
    recalculated_path: Path, expected_values: dict[tuple[str, str], Any]
) -> list[str]:
    """Verify zero formula errors and exact expected recalculated cell values."""
    failures: list[str] = []
    formula_errors = find_formula_errors(recalculated_path)
    if formula_errors:
        failures.append(
            f"{recalculated_path.name}: formula errors detected: {', '.join(formula_errors)}"
        )

    wb = openpyxl.load_workbook(recalculated_path, data_only=True)
    try:
        for (sheet_name, cell_ref), expected in expected_values.items():
            if sheet_name not in wb.sheetnames:
                failures.append(
                    f"{recalculated_path.name}: missing expected sheet '{sheet_name}'"
                )
                continue
            actual = wb[sheet_name][cell_ref].value
            if isinstance(expected, float):
                if not isinstance(actual, int | float) or not math.isclose(
                    float(actual), expected, rel_tol=1e-6, abs_tol=1e-9
                ):
                    failures.append(
                        f"{recalculated_path.name}: {sheet_name}!{cell_ref} expected {expected!r}, got {actual!r}"
                    )
            elif actual != expected:
                failures.append(
                    f"{recalculated_path.name}: {sheet_name}!{cell_ref} expected {expected!r}, got {actual!r}"
                )
    finally:
        wb.close()
    return failures


def convert_with_libreoffice(
    soffice_bin: str,
    input_path: Path,
    output_dir: Path,
    profile_dir: Path,
) -> Path:
    """Convert an .xlsx workbook via headless LibreOffice Calc to recalculate formulas."""
    output_dir.mkdir(parents=True, exist_ok=True)
    profile_dir.mkdir(parents=True, exist_ok=True)
    cmd = [
        soffice_bin,
        "--headless",
        "--norestore",
        "--nodefault",
        "--nolockcheck",
        "--nofirststartwizard",
        f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
        "--convert-to",
        "xlsx",
        "--outdir",
        str(output_dir),
        str(input_path),
    ]
    completed = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        timeout=120,
        check=False,
    )
    if completed.returncode != 0:
        raise RuntimeError(
            f"LibreOffice conversion failed for {input_path.name} (exit {completed.returncode}): "
            f"stdout={completed.stdout.strip()!r} stderr={completed.stderr.strip()!r}"
        )
    converted = output_dir / input_path.name
    if not converted.exists():
        raise RuntimeError(
            f"LibreOffice did not produce expected output file: {converted}"
        )
    return converted


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--soffice",
        default=shutil.which("soffice") or shutil.which("libreoffice") or "soffice",
        help="Path to the soffice/libreoffice executable.",
    )
    args = parser.parse_args(argv)

    if shutil.which(args.soffice) is None:
        print(
            f"ERROR: LibreOffice executable '{args.soffice}' not found on PATH.",
            file=sys.stderr,
        )
        return 1

    all_failures: list[str] = []
    with tempfile.TemporaryDirectory(prefix="ooxml_lo_verify_") as tmp_dir:
        tmp_root = Path(tmp_dir)
        in_dir = tmp_root / "input"
        out_dir = tmp_root / "output"
        profile_dir = tmp_root / "profile"

        fixtures = build_fixtures(in_dir)
        for fixture in fixtures:
            converted = convert_with_libreoffice(
                args.soffice,
                fixture.path,
                out_dir,
                profile_dir,
            )
            failures = verify_recalculated_workbook(converted, fixture.expected_values)
            if failures:
                all_failures.extend(failures)
            else:
                print(
                    f"OK: {fixture.name} recalculated cleanly "
                    f"({len(fixture.expected_values)} formula checks passed)."
                )

    if all_failures:
        for failure in all_failures:
            print(f"ERROR: {failure}", file=sys.stderr)
        return 1

    print("All OOXML LibreOffice Calc verification fixtures passed.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
