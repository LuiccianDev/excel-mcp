"""Persistence tests for excel_mcp.core.formatting."""

from __future__ import annotations

import zipfile

import openpyxl
from openpyxl.styles import Font
import pytest

from excel_mcp.core.formatting import format_range


@pytest.fixture
def workbook_path(tmp_path):
    path = tmp_path / "format.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "Name"
    ws["B1"] = 10
    wb.save(path)
    return path


def test_font_fill_and_number_format_persist(workbook_path):
    result = format_range(
        filename=str(workbook_path),
        sheet_name="Sheet1",
        start_cell="B1",
        bold=True,
        font_size=14,
        font_color="FF0000",
        bg_color="FFF2CC",
        number_format="#,##0.00",
        alignment="center",
        wrap_text=True,
    )
    assert result["status"] == "success"

    cell = openpyxl.load_workbook(workbook_path)["Sheet1"]["B1"]
    assert cell.font.bold is True
    assert cell.font.size == 14
    assert str(cell.font.color.rgb)[-6:] == "FF0000"
    assert str(cell.fill.fgColor.rgb)[-6:] == "FFF2CC"
    assert cell.number_format == "#,##0.00"
    assert cell.alignment.horizontal == "center"
    assert cell.alignment.wrap_text is True


def test_border_persists(workbook_path):
    result = format_range(
        filename=str(workbook_path),
        sheet_name="Sheet1",
        start_cell="A1",
        end_cell="B1",
        border_style="thin",
        border_color="808080",
    )
    assert result["status"] == "success"

    cell = openpyxl.load_workbook(workbook_path)["Sheet1"]["A1"]
    assert cell.border.left.style == "thin"
    assert cell.border.top.color.rgb == "FF808080"


def test_merge_persists(workbook_path):
    result = format_range(
        filename=str(workbook_path),
        sheet_name="Sheet1",
        start_cell="A1",
        end_cell="B1",
        merge_cells=True,
    )
    assert result["status"] == "success"

    ws = openpyxl.load_workbook(workbook_path)["Sheet1"]
    assert "A1:B1" in [str(rng) for rng in ws.merged_cells.ranges]


def test_conditional_format_persists(workbook_path):
    result = format_range(
        filename=str(workbook_path),
        sheet_name="Sheet1",
        start_cell="B1",
        end_cell="B1",
        conditional_format={
            "type": "cell_is",
            "params": {
                "operator": "greaterThan",
                "formula": ["5"],
                "fill": {"fgColor": "FFC7CE"},
            },
        },
    )
    assert result["status"] == "success"

    ws = openpyxl.load_workbook(workbook_path)["Sheet1"]
    rules = [rule for rng in ws.conditional_formatting for rule in rng.rules]
    assert len(rules) == 1


def test_invalid_start_cell_is_rejected(workbook_path):
    result = format_range(
        filename=str(workbook_path),
        sheet_name="Sheet1",
        start_cell="not-a-cell",
    )
    assert result["status"] == "error"
    assert "Invalid start cell" in result["message"]


def test_missing_sheet_is_rejected(workbook_path):
    result = format_range(
        filename=str(workbook_path),
        sheet_name="Missing",
        start_cell="A1",
    )
    assert result["status"] == "error"
    assert "not found" in result["message"]


def test_invalid_conditional_format_type_is_rejected(workbook_path):
    result = format_range(
        filename=str(workbook_path),
        sheet_name="Sheet1",
        start_cell="A1",
        conditional_format={"type": "unknown", "params": {}},
    )
    assert result["status"] == "error"
    assert "Invalid conditional format type" in result["message"]


def test_bg_color_only_preserves_existing_font(workbook_path):
    wb = openpyxl.load_workbook(workbook_path)
    ws = wb["Sheet1"]
    ws["A1"].font = Font(name="Segoe UI", size=10.5, bold=True, color="FF112233")
    wb.save(workbook_path)
    wb.close()

    result = format_range(
        filename=str(workbook_path),
        sheet_name="Sheet1",
        start_cell="A1",
        bg_color="FFF2CC",
    )
    assert result["status"] == "success"

    wb_after = openpyxl.load_workbook(workbook_path)
    cell = wb_after["Sheet1"]["A1"]
    assert cell.font.name == "Segoe UI"
    assert cell.font.size == 10.5
    assert cell.font.bold is True
    assert cell.font.color.rgb == "FF112233"
    assert str(cell.fill.fgColor.rgb)[-6:] == "FFF2CC"
    wb_after.close()


def test_partial_font_update_preserves_untouched_font_attributes(workbook_path):
    wb = openpyxl.load_workbook(workbook_path)
    ws = wb["Sheet1"]
    ws["A1"].font = Font(name="Segoe UI", size=10.5, italic=True, color="FF112233")
    wb.save(workbook_path)
    wb.close()

    result = format_range(
        filename=str(workbook_path),
        sheet_name="Sheet1",
        start_cell="A1",
        bold=True,
    )
    assert result["status"] == "success"

    wb_after = openpyxl.load_workbook(workbook_path)
    cell = wb_after["Sheet1"]["A1"]
    assert cell.font.name == "Segoe UI"
    assert cell.font.size == 10.5
    assert cell.font.bold is True
    assert cell.font.italic is True
    assert cell.font.color.rgb == "FF112233"
    wb_after.close()


def test_conditional_format_normalizes_formulas_and_dict_font_and_border(workbook_path):
    res_formula = format_range(
        filename=str(workbook_path),
        sheet_name="Sheet1",
        start_cell="B1",
        conditional_format={
            "type": "formula",
            "params": {
                "formula": "=B1>5",
                "fill": {"fgColor": "FFC7CE"},
                "font": {"bold": True, "color": "#9C0006", "underline": True},
                "border": {"style": "thin", "color": "9C0006"},
            },
        },
    )
    assert res_formula["status"] == "success"

    res_cell_is = format_range(
        filename=str(workbook_path),
        sheet_name="Sheet1",
        start_cell="B1",
        conditional_format={
            "type": "cell_is",
            "params": {
                "operator": "greaterThan",
                "formula": "=5",
                "font": {"italic": True, "color": "006100"},
                "border": {
                    "top": "thin",
                    "bottom": {"style": "double", "color": "#006100"},
                },
            },
        },
    )
    assert res_cell_is["status"] == "success"

    wb_after = openpyxl.load_workbook(workbook_path)
    ws_after = wb_after["Sheet1"]
    rules = [rule for rng in ws_after.conditional_formatting for rule in rng.rules]
    assert len(rules) == 2

    formula_rule = next(r for r in rules if r.type == "expression")
    assert formula_rule.formula == ["B1>5"]
    assert formula_rule.dxf is not None
    assert formula_rule.dxf.font.bold is True
    assert formula_rule.dxf.font.color.rgb == "FF9C0006"
    assert formula_rule.dxf.font.underline == "single"
    assert formula_rule.dxf.border.left.style == "thin"
    assert formula_rule.dxf.border.left.color.rgb == "FF9C0006"

    cell_is_rule = next(r for r in rules if r.type == "cellIs")
    assert cell_is_rule.formula == ["5"]
    assert cell_is_rule.dxf is not None
    assert cell_is_rule.dxf.font.italic is True
    assert cell_is_rule.dxf.font.color.rgb == "FF006100"
    assert cell_is_rule.dxf.border.top.style == "thin"
    assert cell_is_rule.dxf.border.bottom.style == "double"
    assert cell_is_rule.dxf.border.bottom.color.rgb == "FF006100"
    wb_after.close()

    with zipfile.ZipFile(workbook_path, "r") as zf:
        sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
    assert "<formula>B1&gt;5</formula>" in sheet_xml
    assert "<formula>5</formula>" in sheet_xml
    assert "<formula>=" not in sheet_xml
