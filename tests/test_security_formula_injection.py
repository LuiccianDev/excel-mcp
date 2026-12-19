"""Security regression tests for formula injection and active worksheet guards."""

from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from excel_mcp.core.calculations import (
    FormulaSecurityError,
    validate_cell_value_secure,
)
from excel_mcp.core.data import batch_write_matrix, write_data
from excel_mcp.core.pivot import create_pivot_table
from excel_mcp.core.ranges import copy_range_operation, delete_range_operation
from excel_mcp.core.structure import sort_worksheet_range


def test_validate_cell_value_secure_allows_normal_values() -> None:
    assert validate_cell_value_secure(42)[0] is True
    assert validate_cell_value_secure("Normal text")[0] is True
    assert validate_cell_value_secure("+1-800-555-0199")[0] is True
    assert validate_cell_value_secure("-50.25")[0] is True
    assert validate_cell_value_secure("=SUM(A1:A10)")[0] is True


def test_write_data_blocks_dangerous_formula(tmp_path: Path) -> None:
    target = tmp_path / "write_data_evil.xlsx"
    with pytest.raises(FormulaSecurityError):
        write_data(
            target, "Sheet1", [['=CALL("Kernel32","WinExec","JJ","calc.exe",1)']]
        )


def test_batch_write_blocks_leading_whitespace_formula(tmp_path: Path) -> None:
    target = tmp_path / "batch_whitespace_evil.xlsx"
    wb = Workbook()
    wb.save(target)
    with pytest.raises(FormulaSecurityError):
        batch_write_matrix(
            str(target),
            None,
            "A1",
            [['  =CALL("Kernel32","WinExec","JJ","calc.exe",1)']],
        )


def test_batch_write_blocks_dde_plus_prefix_injection(tmp_path: Path) -> None:
    target = tmp_path / "batch_dde_evil.xlsx"
    wb = Workbook()
    wb.save(target)
    with pytest.raises(FormulaSecurityError):
        batch_write_matrix(
            str(target),
            None,
            "A1",
            [["+cmd|'/C calc'!A0"]],
        )


def test_create_pivot_table_blocks_dangerous_formula_in_row_key(
    tmp_path: Path,
) -> None:
    target = tmp_path / "pivot_evil_row.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    ws.append(["Region", "Sales"])
    ws.append(['=CALL("Kernel32","WinExec","JJ","calc.exe",1)', 100])
    wb.save(target)
    wb.close()

    with pytest.raises(FormulaSecurityError):
        create_pivot_table(
            str(target),
            "Data",
            "A1:B2",
            rows=["Region"],
            values=["Sales"],
        )

    reloaded = load_workbook(target)
    try:
        assert "Data_pivot" not in reloaded.sheetnames
    finally:
        reloaded.close()


def test_create_pivot_table_blocks_dangerous_formula_in_column_key(
    tmp_path: Path,
) -> None:
    target = tmp_path / "pivot_evil_col.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    ws.append(["Region", "Channel", "Product", "Sales"])
    ws.append(["North", "Online", "+cmd|'/C calc'!A0", 100])
    wb.save(target)
    wb.close()

    with pytest.raises(FormulaSecurityError):
        create_pivot_table(
            str(target),
            "Data",
            "A1:D2",
            rows=["Region"],
            columns=["Channel", "Product"],
            values=["Sales"],
        )

    reloaded = load_workbook(target)
    try:
        assert "Data_pivot" not in reloaded.sheetnames
    finally:
        reloaded.close()


def test_create_pivot_table_neutralizes_equals_prefixed_header(
    tmp_path: Path,
) -> None:
    target = tmp_path / "pivot_eq_header.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    ws.append(["Region", "Product", "Sales"])
    ws.append(["North", "=Q1", 100])
    ws.append(["North", "+Q2", 200])
    ws.append(["North", "-Q3", 300])
    ws.append(["North", "@Q4", 400])
    wb.save(target)
    wb.close()

    result = create_pivot_table(
        str(target),
        "Data",
        "A1:C5",
        rows=["Region"],
        columns=["Product"],
        values=["Sales"],
    )
    assert result["status"] == "success"

    reloaded = load_workbook(target)
    try:
        pivot_ws = reloaded["Data_pivot"]
        headers = [pivot_ws.cell(row=1, column=c) for c in range(2, 6)]
        for cell in headers:
            assert cell.data_type == "s"
            assert isinstance(cell.value, str)
            assert cell.value.startswith("'")
            assert not cell.value.startswith("=")
    finally:
        reloaded.close()


def test_copy_range_operation_blocks_dangerous_formula_without_partial_save(
    tmp_path: Path,
) -> None:
    target = tmp_path / "copy_evil.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = "Safe"
    ws["A2"] = '=CALL("Kernel32","WinExec","JJ","calc.exe",1)'
    ws["B1"] = "Original"
    ws["B2"] = "Original2"
    wb.save(target)
    wb.close()

    with pytest.raises(FormulaSecurityError):
        copy_range_operation(str(target), "Sheet1", "A1", "A2", "B1")

    reloaded = load_workbook(target)
    try:
        sheet = reloaded["Sheet1"]
        assert sheet["B1"].value == "Original"
        assert sheet["B2"].value == "Original2"
    finally:
        reloaded.close()


def test_copy_range_operation_preserves_safe_formula_and_normal_data(
    tmp_path: Path,
) -> None:
    target = tmp_path / "copy_safe.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = 10
    ws["A2"] = "=SUM(A1:A1)"
    ws["A3"] = True
    ws["A4"] = None
    wb.save(target)
    wb.close()

    result = copy_range_operation(str(target), "Sheet1", "A1", "A4", "B1")
    assert result["status"] == "success"

    reloaded = load_workbook(target)
    try:
        sheet = reloaded["Sheet1"]
        assert sheet["B1"].value == 10
        assert sheet["B2"].value == "=SUM(A1:A1)"
        assert sheet["B3"].value is True
        assert sheet["B4"].value is None
    finally:
        reloaded.close()


@pytest.mark.parametrize("shift_direction", ["up", "left"])
def test_delete_range_operation_blocks_dangerous_formula_without_partial_save(
    tmp_path: Path, shift_direction: str
) -> None:
    target = tmp_path / f"delete_evil_{shift_direction}.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    if shift_direction == "up":
        ws["A1"] = "Keep"
        ws["A2"] = "Safe"
        ws["A3"] = '=CALL("Kernel32","WinExec","JJ","calc.exe",1)'
        start_cell, end_cell = "A1", "A1"
    else:
        ws["A1"] = "Keep"
        ws["B1"] = "Safe"
        ws["C1"] = '=CALL("Kernel32","WinExec","JJ","calc.exe",1)'
        start_cell, end_cell = "A1", "A1"
    wb.save(target)
    wb.close()

    with pytest.raises(FormulaSecurityError):
        delete_range_operation(
            str(target),
            "Sheet1",
            start_cell,
            end_cell,
            shift_direction=shift_direction,
        )

    reloaded = load_workbook(target)
    try:
        sheet = reloaded["Sheet1"]
        assert sheet["A1"].value == "Keep"
    finally:
        reloaded.close()


def test_delete_range_operation_preserves_safe_formula_on_shift(
    tmp_path: Path,
) -> None:
    target = tmp_path / "delete_safe.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws["A1"] = "Drop"
    ws["A2"] = "=SUM(B1:B2)"
    ws["A3"] = 42
    wb.save(target)
    wb.close()

    result = delete_range_operation(
        str(target), "Sheet1", "A1", "A1", shift_direction="up"
    )
    assert result["status"] == "success"

    reloaded = load_workbook(target)
    try:
        sheet = reloaded["Sheet1"]
        assert sheet["A1"].value == "=SUM(B1:B2)"
        assert sheet["A2"].value == 42
        assert sheet["A3"].value is None
    finally:
        reloaded.close()


def test_sort_worksheet_range_blocks_dangerous_formula_without_partial_save(
    tmp_path: Path,
) -> None:
    target = tmp_path / "sort_evil.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws.append(["Name", "Formula"])
    ws.append(["Zed", "=SUM(A1:A2)"])
    ws.append(["Ada", '=CALL("Kernel32","WinExec","JJ","calc.exe",1)'])
    wb.save(target)
    wb.close()

    with pytest.raises(FormulaSecurityError):
        sort_worksheet_range(
            str(target), "A1:B3", key_column="Name", ascending=True, sheet_name="Sheet1"
        )

    reloaded = load_workbook(target)
    try:
        sheet = reloaded["Sheet1"]
        assert sheet["A2"].value == "Zed"
        assert sheet["A3"].value == "Ada"
    finally:
        reloaded.close()


def test_sort_worksheet_range_preserves_safe_formula_and_normal_data(
    tmp_path: Path,
) -> None:
    target = tmp_path / "sort_safe.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    ws.append(["Name", "Value", "Flag"])
    ws.append(["Zed", "=SUM(B2:B3)", True])
    ws.append(["Ada", 10, None])
    wb.save(target)
    wb.close()

    result = sort_worksheet_range(
        str(target), "A1:C3", key_column="Name", ascending=True, sheet_name="Sheet1"
    )
    assert result["sorted_rows"] == 2

    reloaded = load_workbook(target)
    try:
        sheet = reloaded["Sheet1"]
        assert sheet["A2"].value == "Ada"
        assert sheet["B2"].value == 10
        assert sheet["C2"].value is None
        assert sheet["A3"].value == "Zed"
        assert sheet["B3"].value == "=SUM(B2:B3)"
        assert sheet["C3"].value is True
    finally:
        reloaded.close()
