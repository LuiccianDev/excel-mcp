"""Comprehensive unit and OOXML tests for the unified formula and metadata reference rewriter."""

from __future__ import annotations

from pathlib import Path
import zipfile

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table

from excel_mcp.core.ranges import (
    copy_range,
    copy_range_operation,
    delete_range_operation,
    rename_sheet,
)
from excel_mcp.core.references import (
    format_sheet_name,
    rewrite_defined_name_sheet_rename,
    rewrite_formula_sheet_rename,
    shift_formula_for_dimension,
    translate_formula,
)
from excel_mcp.core.structure import (
    delete_worksheet_dimension,
    insert_worksheet_dimension,
    sort_worksheet_range,
)


def _read_zip_xml(xlsx_path: Path, member: str) -> str:
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        return zf.read(member).decode("utf-8")


# ---------------------------------------------------------------------------
# Unit tests for pure reference helpers
# ---------------------------------------------------------------------------


def test_format_sheet_name_quoting_rules() -> None:
    assert format_sheet_name("Data") == "Data"
    assert format_sheet_name("Sales_2026") == "Sales_2026"
    assert format_sheet_name("Sales 2026") == "'Sales 2026'"
    assert format_sheet_name("Bob's Data") == "'Bob''s Data'"
    assert format_sheet_name("2026Sales") == "'2026Sales'"
    assert format_sheet_name("Q1") == "'Q1'"
    assert format_sheet_name("A1") == "'A1'"
    assert format_sheet_name("R1C1") == "'R1C1'"
    assert format_sheet_name("TRUE") == "'TRUE'"
    assert format_sheet_name("Sales-2026") == "'Sales-2026'"


def test_rewrite_formula_sheet_rename_preserves_string_literals_and_external_refs() -> (
    None
):
    formula = '=IF(A1="Data!B2", SUM(Data!B2:B3) + [Book.xlsx]Data!C1, "Data")'
    rewritten = rewrite_formula_sheet_rename(formula, "Data", "Sales 2026")
    assert (
        rewritten
        == '=IF(A1="Data!B2", SUM(\'Sales 2026\'!B2:B3) + [Book.xlsx]Data!C1, "Data")'
    )

    # Unquoting when new name does not require quotes
    unquoted = rewrite_formula_sheet_rename(
        "=SUM('Sales 2026'!B2:B3)", "Sales 2026", "Revenue"
    )
    assert unquoted == "=SUM(Revenue!B2:B3)"

    # 3D sheet range reference
    ref_3d = rewrite_formula_sheet_rename(
        "=SUM(Data:Summary!A1:A5)", "Data", "Sales 2026"
    )
    assert ref_3d == "=SUM('Sales 2026:Summary'!A1:A5)"

    # Case-insensitive sheet matching
    ci = rewrite_formula_sheet_rename("=data!B2+DATA!B3", "Data", "Sales 2026")
    assert ci == "='Sales 2026'!B2+'Sales 2026'!B3"


def test_rewrite_defined_name_sheet_rename_multi_area() -> None:
    assert (
        rewrite_defined_name_sheet_rename(
            "Data!$B$2:$B$3,Data!$D$2:$D$3", "Data", "Sales 2026"
        )
        == "'Sales 2026'!$B$2:$B$3,'Sales 2026'!$D$2:$D$3"
    )


def test_translate_formula_anchors_literals_and_oob_ref() -> None:
    assert (
        translate_formula(
            '=B2*$C$1+$D2+E$1+"B2"', origin="F2", row_delta=3, col_delta=1
        )
        == '=C5*$C$1+$D5+F$1+"B2"'
    )
    # Out-of-bounds translation becomes #REF!
    assert (
        translate_formula("=A1+B2", origin="C3", row_delta=-2, col_delta=0)
        == "=#REF!+#REF!"
    )
    assert (
        translate_formula("=A3+B1", origin="C3", row_delta=-2, col_delta=0)
        == "=A1+#REF!"
    )
    # Sheet-qualified named range preserves sheet prefix
    assert (
        translate_formula("=Data!TaxRate*B2", origin="C2", row_delta=1, col_delta=0)
        == "=Data!TaxRate*B3"
    )


def test_shift_formula_for_dimension_insert_delete_and_ref_error() -> None:
    # Insert 2 rows at row 1
    assert (
        shift_formula_for_dimension(
            "=SUM(A2:A4)+$A$2+Other!A2", "Data", "Data", "row", 1, 2, "insert"
        )
        == "=SUM(A4:A6)+$A$4+Other!A2"
    )
    # Insert inside range expands range
    assert (
        shift_formula_for_dimension(
            "=SUM(A1:A4)", "Data", "Data", "row", 3, 2, "insert"
        )
        == "=SUM(A1:A6)"
    )
    # Delete fully covered reference -> #REF!
    assert (
        shift_formula_for_dimension(
            "=SUM(A2:A3)+A5", "Data", "Data", "row", 2, 2, "delete"
        )
        == "=SUM(#REF!)+A3"
    )
    # Partial delete shrinks range
    assert (
        shift_formula_for_dimension(
            "=SUM(A2:A5)", "Data", "Data", "row", 2, 2, "delete"
        )
        == "=SUM(A2:A3)"
    )
    # Whole-row and whole-column ranges
    assert (
        shift_formula_for_dimension(
            "=SUM(2:4)+SUM(B:D)", "Data", "Data", "row", 1, 2, "insert"
        )
        == "=SUM(4:6)+SUM(B:D)"
    )
    assert (
        shift_formula_for_dimension(
            "=SUM(2:4)+SUM(B:D)", "Data", "Data", "column", 1, 2, "insert"
        )
        == "=SUM(2:4)+SUM(D:F)"
    )


# ---------------------------------------------------------------------------
# End-to-end structural workflow tests with OOXML verification
# ---------------------------------------------------------------------------


def test_rename_sheet_rewrites_formulas_defined_names_and_ooxml(
    tmp_path: Path,
) -> None:
    path = tmp_path / "rename_test.xlsx"
    wb = openpyxl.Workbook()
    data_ws = wb.active
    assert data_ws is not None
    data_ws.title = "Data"
    data_ws["A1"] = "Item"
    data_ws["B1"] = "Amount"
    data_ws["A2"] = "Widget"
    data_ws["B2"] = 100
    data_ws["A3"] = "Gadget"
    data_ws["B3"] = 250

    summary_ws = wb.create_sheet("Summary")
    summary_ws["A1"] = "=SUM(Data!B2:B3)"
    summary_ws["A2"] = '=IF(Data!B2>50, "Data!B2", Data!B3)'
    summary_ws["A3"] = ArrayFormula(ref="A3", text="=SUM(Data!B2:B3*1)")

    wb.defined_names.add(DefinedName("SalesValues", attr_text="Data!$B$2:$B$3"))
    wb.save(path)
    wb.close()

    res = rename_sheet(str(path), "Data", "Sales 2026")
    assert res["status"] == "success"

    wb_after = openpyxl.load_workbook(path)
    assert "Sales 2026" in wb_after.sheetnames
    summary_after = wb_after["Summary"]
    assert summary_after["A1"].value == "=SUM('Sales 2026'!B2:B3)"
    assert (
        summary_after["A2"].value
        == "=IF('Sales 2026'!B2>50, \"Data!B2\", 'Sales 2026'!B3)"
    )
    assert isinstance(summary_after["A3"].value, ArrayFormula)
    assert summary_after["A3"].value.text == "=SUM('Sales 2026'!B2:B3*1)"
    assert wb_after.defined_names["SalesValues"].attr_text == "'Sales 2026'!$B$2:$B$3"
    wb_after.close()

    # Verify saved OOXML directly
    sheet2_xml = _read_zip_xml(path, "xl/worksheets/sheet2.xml")
    assert "SUM('Sales 2026'!B2:B3)" in sheet2_xml
    assert "SUM(Data!B2:B3)" not in sheet2_xml

    workbook_xml = _read_zip_xml(path, "xl/workbook.xml")
    assert "'Sales 2026'!$B$2:$B$3</definedName>" in workbook_xml
    assert "Data!$B$2:$B$3</definedName>" not in workbook_xml


def test_insert_rows_shifts_formulas_tables_merges_defined_names_and_ooxml(
    tmp_path: Path,
) -> None:
    path = tmp_path / "insert_rows_test.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    ws["A1"] = "Amount"
    ws["B1"] = "Notes"
    ws["A2"] = 10
    ws["A3"] = 20
    ws["A4"] = 30
    ws["A5"] = "=SUM(A2:A4)"
    ws.merge_cells("A1:B1")
    ws.add_table(Table(displayName="SalesTable", ref="A1:A4"))

    summary = wb.create_sheet("Summary")
    summary["A1"] = "=SUM(Data!A2:A4)"
    summary["A2"] = "=SUM(A2:A4)"  # local to Summary, must not shift

    wb.defined_names.add(DefinedName("DataAmounts", attr_text="Data!$A$2:$A$4"))
    wb.save(path)
    wb.close()

    res = insert_worksheet_dimension(
        str(path), dimension="row", idx=1, amount=2, sheet_name="Data"
    )
    assert res["action"] == "insert"

    wb_after = openpyxl.load_workbook(path)
    ws_after = wb_after["Data"]
    assert ws_after["A7"].value == "=SUM(A4:A6)"
    assert ws_after.tables["SalesTable"].ref == "A3:A6"
    assert [str(r) for r in ws_after.merged_cells.ranges] == ["A3:B3"]
    assert wb_after["Summary"]["A1"].value == "=SUM(Data!A4:A6)"
    assert wb_after["Summary"]["A2"].value == "=SUM(A2:A4)"
    assert wb_after.defined_names["DataAmounts"].attr_text == "Data!$A$4:$A$6"
    wb_after.close()

    # Verify saved OOXML directly
    sheet1_xml = _read_zip_xml(path, "xl/worksheets/sheet1.xml")
    assert "SUM(A4:A6)" in sheet1_xml
    assert 'ref="A3:B3"' in sheet1_xml
    assert 'ref="A1:B1"' not in sheet1_xml

    table1_xml = _read_zip_xml(path, "xl/tables/table1.xml")
    assert 'ref="A3:A6"' in table1_xml

    workbook_xml = _read_zip_xml(path, "xl/workbook.xml")
    assert "Data!$A$4:$A$6" in workbook_xml


def test_delete_rows_and_cols_replaces_deleted_refs_with_ref_error(
    tmp_path: Path,
) -> None:
    path = tmp_path / "delete_dims_test.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    ws.append(["H1", "H2", "H3"])
    ws.append([10, 20, 30])
    ws.append([40, 50, 60])
    ws["D1"] = "=B2"
    ws["D2"] = "=SUM(A2:C2)"
    ws["D3"] = "=SUM(A2:C3)"
    ws.merge_cells("A1:B1")
    ws.add_table(Table(displayName="GridTable", ref="A1:C3"))
    wb.defined_names.add(DefinedName("Row2Ref", attr_text="Data!$A$2:$C$2"))
    wb.save(path)
    wb.close()

    # Delete row 2 completely
    delete_worksheet_dimension(
        str(path), dimension="row", idx=2, amount=1, sheet_name="Data"
    )
    wb_mid = openpyxl.load_workbook(path)
    ws_mid = wb_mid["Data"]
    assert ws_mid["D1"].value == "=#REF!"
    assert ws_mid["D2"].value == "=SUM(A2:C2)"
    assert ws_mid.tables["GridTable"].ref == "A1:C2"
    assert wb_mid.defined_names["Row2Ref"].attr_text == "#REF!"
    wb_mid.close()

    # Insert 1 column at column B (index 2), then delete column B
    insert_worksheet_dimension(
        str(path), dimension="column", idx=2, amount=1, sheet_name="Data"
    )
    wb_ins_col = openpyxl.load_workbook(path)
    ws_ins_col = wb_ins_col["Data"]
    assert ws_ins_col["E2"].value == "=SUM(A2:D2)"
    assert ws_ins_col.tables["GridTable"].ref == "A1:D2"
    assert [str(r) for r in ws_ins_col.merged_cells.ranges] == ["A1:C1"]
    wb_ins_col.close()

    # Delete columns A..D (entire table and merge deleted)
    delete_worksheet_dimension(
        str(path), dimension="column", idx=1, amount=4, sheet_name="Data"
    )
    wb_del_col = openpyxl.load_workbook(path)
    ws_del_col = wb_del_col["Data"]
    assert ws_del_col["A2"].value == "=SUM(#REF!)"
    assert len(ws_del_col.tables) == 0
    assert len(ws_del_col.merged_cells.ranges) == 0
    wb_del_col.close()


def test_sort_worksheet_range_translates_relative_formulas_and_preserves_anchors(
    tmp_path: Path,
) -> None:
    path = tmp_path / "sort_formulas_test.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Orders"
    ws.append(["Product", "Qty", "Price", "Subtotal", "WithTax"])
    ws.append(["Gamma", 3, 10, "=B2*C2", "=D2*$G$1"])
    ws.append(["Alpha", 1, 50, "=B3*C3", "=D3*$G$1"])
    ws.append(["Beta", 2, 20, "=B4*C4", "=D4*$G$1"])
    ws["G1"] = 1.1
    wb.save(path)
    wb.close()

    res = sort_worksheet_range(
        str(path),
        range_string="A1:E4",
        key_column="Product",
        ascending=True,
        has_header=True,
        sheet_name="Orders",
    )
    assert res["sorted_rows"] == 3

    wb_after = openpyxl.load_workbook(path)
    ws_after = wb_after["Orders"]
    assert ws_after["A2"].value == "Alpha"
    assert ws_after["D2"].value == "=B2*C2"
    assert ws_after["E2"].value == "=D2*$G$1"

    assert ws_after["A3"].value == "Beta"
    assert ws_after["D3"].value == "=B3*C3"
    assert ws_after["E3"].value == "=D3*$G$1"

    assert ws_after["A4"].value == "Gamma"
    assert ws_after["D4"].value == "=B4*C4"
    assert ws_after["E4"].value == "=D4*$G$1"
    wb_after.close()

    # Verify saved OOXML has translated formulas
    sheet_xml = _read_zip_xml(path, "xl/worksheets/sheet1.xml")
    assert "B2*C2" in sheet_xml
    assert "B3*C3" in sheet_xml
    assert "B4*C4" in sheet_xml


def test_copy_range_translates_formulas_preserves_anchors_styles_and_self_copy(
    tmp_path: Path,
) -> None:
    path = tmp_path / "copy_formulas_test.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 10
    ws["B1"] = 20
    ws["C1"] = "=A1+B1+$A$1+$A1+B$1"
    ws["C1"].font = Font(bold=True, color="FF0000")
    ws["C1"].fill = PatternFill(fill_type="solid", start_color="FFFF00")
    ws["A2"] = 30
    ws["B2"] = 40
    ws["C2"] = '=IF(A2>0, A2+B2, "A2")'
    wb.save(path)
    wb.close()

    # Copy C1:C2 to D3:D4 (row_delta=+2, col_delta=+1)
    res = copy_range_operation(str(path), "Sheet1", "C1", "C2", "D3")
    assert res["status"] == "success"

    wb_after = openpyxl.load_workbook(path)
    ws_after = wb_after["Sheet1"]
    assert ws_after["D3"].value == "=B3+C3+$A$1+$A3+C$1"
    assert ws_after["D3"].font.bold is True
    assert ws_after["D4"].value == '=IF(B4>0, B4+C4, "A2")'

    # Overlapping self-copy: A1:C2 -> B2:D3
    copy_range(ws_after, ws_after, "A1:C2", "B2")
    assert ws_after["B2"].value == 10
    assert ws_after["C2"].value == 20
    assert ws_after["D2"].value == "=B2+C2+$A$1+$A2+C$1"
    assert ws_after["D3"].value == '=IF(B3>0, B3+C3, "A2")'
    wb_after.close()


def test_delete_range_shift_up_and_left_translates_formulas(tmp_path: Path) -> None:
    path = tmp_path / "shift_subrange_test.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Calc"
    ws["A1"] = 10
    ws["B1"] = 100
    ws["A2"] = 20
    ws["B2"] = "=A2*$D$1"
    ws["A3"] = 30
    ws["B3"] = "=A3+A$1"
    ws["C1"] = "=B1*2"
    ws["D1"] = 5
    wb.save(path)
    wb.close()

    # Delete B1 and shift up -> B2 moves to B1, B3 moves to B2
    res_up = delete_range_operation(str(path), "Calc", "B1", "B1", shift_direction="up")
    assert res_up["status"] == "success"

    wb_up = openpyxl.load_workbook(path)
    ws_up = wb_up["Calc"]
    assert ws_up["B1"].value == "=A1*$D$1"
    assert ws_up["B2"].value == "=A2+A$1"
    assert ws_up["B3"].value is None
    wb_up.close()

    # Delete B1 and shift left -> C1 ("=B1*2") moves to B1 -> "=A1*2"
    res_left = delete_range_operation(
        str(path), "Calc", "B1", "B1", shift_direction="left"
    )
    assert res_left["status"] == "success"

    wb_left = openpyxl.load_workbook(path)
    ws_left = wb_left["Calc"]
    assert ws_left["B1"].value == "=A1*2"
    assert ws_left["C1"].value == 5
    assert ws_left["D1"].value is None
    wb_left.close()
