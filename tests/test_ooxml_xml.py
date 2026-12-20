"""OOXML XML invariant tests for formulas, builder output, styles, and LibreOffice verifier."""

from __future__ import annotations

import importlib.util
from pathlib import Path
import sys
from typing import Any

import openpyxl

from excel_mcp.core.builder import build_single_pass_workbook
from excel_mcp.core.calculations import apply_formula_secure
from ooxml_helpers import OOXML_NS, OoxmlPackage


ROOT = Path(__file__).resolve().parents[1]


def _load_libreoffice_verifier() -> Any:
    script_path = ROOT / "scripts" / "verify-ooxml-libreoffice.py"
    spec = importlib.util.spec_from_file_location(
        "verify_ooxml_libreoffice", script_path
    )
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


def test_formula_cells_serialize_clean_ooxml_formula_nodes(tmp_path: Path) -> None:
    path = tmp_path / "formulas.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Budget"
    ws.append(["Item", "Amount"])
    ws.append(["Hosting", 120])
    ws.append(["Storage", 80])
    wb.save(path)
    wb.close()

    res = apply_formula_secure(path, "Budget", "B4", "=SUM(B2:B3)")
    assert res["status"] == "success"

    pkg = OoxmlPackage(path)
    pkg.assert_well_formed()
    ws_xml = pkg.worksheet_xml("Budget")
    formula_el = ws_xml.find(
        "main:sheetData/main:row[@r='4']/main:c[@r='B4']/main:f", OOXML_NS
    )
    assert formula_el is not None
    assert formula_el.text == "SUM(B2:B3)"


def test_build_single_pass_workbook_ooxml_xml_invariants(tmp_path: Path) -> None:
    path = tmp_path / "report.xlsx"
    build_single_pass_workbook(
        filename=str(path),
        sheets=[
            {
                "name": "Financials",
                "title": "FY2026 Summary",
                "headers": ["Quarter", "Revenue", "Units"],
                "rows": [
                    ["Q1", 1000, 10],
                    ["Q2", 1500, 15],
                ],
                "auto_totals": {"Revenue": "SUM", "Units": "AVERAGE"},
                "currency_columns": ["Revenue"],
                "freeze_panes": "A4",
                "auto_filter": True,
                "data_validations": [
                    {
                        "range": "A4:A5",
                        "type": "list",
                        "formula1": '"Q1,Q2,Q3,Q4"',
                    }
                ],
                "chart": {
                    "type": "bar",
                    "title": "Revenue",
                    "data_column": 2,
                    "label_column": 1,
                },
            }
        ],
    )

    pkg = OoxmlPackage(path)
    pkg.assert_well_formed()
    assert pkg.has_part("xl/styles.xml")
    assert pkg.styles_xml().find("main:cellXfs", OOXML_NS) is not None

    ws_xml = pkg.worksheet_xml("Financials")
    sum_formula = ws_xml.find(
        "main:sheetData/main:row[@r='6']/main:c[@r='B6']/main:f", OOXML_NS
    )
    avg_formula = ws_xml.find(
        "main:sheetData/main:row[@r='6']/main:c[@r='C6']/main:f", OOXML_NS
    )
    assert sum_formula is not None and sum_formula.text == "SUM(B4:B5)"
    assert avg_formula is not None and avg_formula.text == "AVERAGE(C4:C5)"

    dv = ws_xml.find("main:dataValidations/main:dataValidation", OOXML_NS)
    assert dv is not None
    assert dv.attrib.get("type") == "list"
    assert dv.attrib.get("sqref") == "A4:A5"

    assert len(pkg.chart_parts()) == 1
    chart_xml = pkg.chart_xml(0)
    assert chart_xml.find(".//c:plotArea/c:barChart", OOXML_NS) is not None


def test_libreoffice_verifier_fixtures_and_error_detection(tmp_path: Path) -> None:
    verifier = _load_libreoffice_verifier()
    fixtures = verifier.build_fixtures(tmp_path / "fixtures")
    assert len(fixtures) == 3

    for fixture in fixtures:
        pkg = OoxmlPackage(fixture.path)
        pkg.assert_well_formed()

    # Verify error detector catches #NAME?, #REF!, and #VALUE!
    err_wb_path = tmp_path / "errors.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Check"
    ws["A1"] = "#NAME?"
    ws["A2"] = "#REF!"
    ws["A3"] = "#VALUE!"
    wb.save(err_wb_path)
    wb.close()

    detected = verifier.find_formula_errors(err_wb_path)
    assert len(detected) == 3
    assert any("#NAME?" in item for item in detected)
    assert any("#REF!" in item for item in detected)
    assert any("#VALUE!" in item for item in detected)

    # Verify expected value checker passes on matching cached values
    ok_wb_path = tmp_path / "recalculated.xlsx"
    wb_ok = openpyxl.Workbook()
    ws_ok = wb_ok.active
    assert ws_ok is not None
    ws_ok.title = "Summary"
    ws_ok["B2"] = 700
    ws_ok["B3"] = 0.275
    ws_ok["B4"] = "Target Met"
    wb_ok.save(ok_wb_path)
    wb_ok.close()

    failures = verifier.verify_recalculated_workbook(
        ok_wb_path,
        {
            ("Summary", "B2"): 700,
            ("Summary", "B3"): 0.275,
            ("Summary", "B4"): "Target Met",
        },
    )
    assert failures == []
