"""Persistence tests for excel_mcp.core.ranges operations."""

from __future__ import annotations

from copy import copy

import openpyxl
import pytest

from excel_mcp.core.ranges import (
    copy_range,
    copy_range_operation,
    copy_sheet,
    delete_range,
    delete_range_operation,
    delete_sheet,
    merge_range,
    rename_sheet,
    unmerge_range,
)
from excel_mcp.exceptions.exception_core import (
    RangeError,
    SheetExistsError,
    SheetNotFoundError,
    ValidationError,
)
from excel_mcp.utils.cell_utils import format_range_string


@pytest.fixture
def workbook_path(tmp_path):
    path = tmp_path / "sheets.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = "Header"
    ws["A2"] = 10
    ws["B2"] = 20
    wb.create_sheet("Other")
    wb.save(path)
    return path


def test_format_range_string():
    assert format_range_string(1, 1, 5, 3) == "A1:C5"


def test_copy_range_copies_values_and_styles(workbook_path):
    workbook = openpyxl.load_workbook(workbook_path)
    source = workbook["Data"]
    target = workbook["Other"]
    source["A1"].font = openpyxl.styles.Font(bold=True, color="FF0000")
    source["A1"].fill = openpyxl.styles.PatternFill("solid", fgColor="00FF00")
    source["A1"].number_format = "0.00"
    source["A1"].alignment = openpyxl.styles.Alignment(horizontal="center")
    copy_range(source, target, "A1:B2", "C3")

    assert target["C3"].value == "Header"
    assert target["D4"].value == 20
    assert target["C3"].font.bold is True
    assert target["C3"].number_format == "0.00"


def test_delete_range_clears_values_and_styles(workbook_path):
    workbook = openpyxl.load_workbook(workbook_path)
    sheet = workbook["Data"]
    sheet["A1"].font = openpyxl.styles.Font(bold=True)
    delete_range(sheet, "A1:B2")

    assert sheet["A1"].value is None
    assert sheet["B2"].value is None
    assert sheet["A1"].font.bold is False


def test_copy_sheet_persists(workbook_path):
    result = copy_sheet(str(workbook_path), "Data", "DataCopy")
    assert result["status"] == "success"
    assert "DataCopy" in openpyxl.load_workbook(workbook_path).sheetnames


def test_copy_sheet_rejects_existing_target(workbook_path):
    with pytest.raises(SheetExistsError):
        copy_sheet(str(workbook_path), "Data", "Other")


def test_rename_sheet_persists(workbook_path):
    result = rename_sheet(str(workbook_path), "Other", "Renamed")
    assert result["status"] == "success"
    assert "Renamed" in openpyxl.load_workbook(workbook_path).sheetnames


def test_delete_sheet_persists(workbook_path):
    result = delete_sheet(str(workbook_path), "Other")
    assert result["status"] == "success"
    assert openpyxl.load_workbook(workbook_path).sheetnames == ["Data"]


def test_delete_last_sheet_is_rejected(workbook_path):
    delete_sheet(str(workbook_path), "Other")
    with pytest.raises(ValidationError):
        delete_sheet(str(workbook_path), "Data")


def test_merge_and_unmerge_persist(workbook_path):
    merged = merge_range(str(workbook_path), "Data", "A1", "B1")
    assert merged["status"] == "success"
    ws = openpyxl.load_workbook(workbook_path)["Data"]
    assert "A1:B1" in [str(rng) for rng in ws.merged_cells.ranges]

    unmerged = unmerge_range(str(workbook_path), "Data", "A1", "B1")
    assert unmerged["status"] == "success"
    ws = openpyxl.load_workbook(workbook_path)["Data"]
    assert [str(rng) for rng in ws.merged_cells.ranges] == []


def test_unmerge_unmerged_range_is_rejected(workbook_path):
    with pytest.raises(RangeError):
        unmerge_range(str(workbook_path), "Data", "A1", "B1")


def test_copy_range_operation_persists(workbook_path):
    result = copy_range_operation(
        filename=str(workbook_path),
        sheet_name="Data",
        source_start="A1",
        source_end="B2",
        target_start="D1",
    )
    assert result["status"] == "success"
    ws = openpyxl.load_workbook(workbook_path)["Data"]
    assert ws["D1"].value == "Header"
    assert ws["D2"].value == 10
    assert ws["E2"].value == 20


def test_delete_range_operation_shifts_up(workbook_path):
    result = delete_range_operation(
        filename=str(workbook_path),
        sheet_name="Data",
        start_cell="A1",
        end_cell="A1",
        shift_direction="up",
    )
    assert result["status"] == "success"
    ws = openpyxl.load_workbook(workbook_path)["Data"]
    assert ws["A1"].value == 10


def test_delete_range_operation_rejects_bad_direction(workbook_path):
    with pytest.raises(ValidationError):
        delete_range_operation(
            filename=str(workbook_path),
            sheet_name="Data",
            start_cell="A1",
            shift_direction="diagonal",
        )


def test_missing_sheet_is_reported(workbook_path):
    with pytest.raises(SheetNotFoundError):
        merge_range(str(workbook_path), "Missing", "A1", "B1")


def test_copy_range_non_overlapping_and_overlapping_style_fidelity():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    ws["A1"] = "Styled"
    ws["A1"].font = openpyxl.styles.Font(bold=True, color="FF0000")
    ws["A1"].fill = openpyxl.styles.GradientFill(stop=("FF0000", "00FF00"))
    ws["A1"].border = openpyxl.styles.Border(
        left=openpyxl.styles.Side(style="thin", color="000000")
    )
    ws["A1"].alignment = openpyxl.styles.Alignment(horizontal="right")
    ws["A1"].number_format = "#,##0.00"
    ws["B1"] = "Plain"

    # Pre-style target cells to ensure unstyled/absent sources clear target styles.
    ws["D1"] = "OldStyled"
    ws["D1"].font = openpyxl.styles.Font(italic=True)
    ws["E1"] = "OldStyled2"
    ws["E1"].font = openpyxl.styles.Font(bold=True)
    ws["E1"].fill = openpyxl.styles.PatternFill("solid", fgColor="FFFF00")
    ws["D2"] = "OldStyled3"
    ws["D2"].font = openpyxl.styles.Font(bold=True)

    # Non-overlapping copy on same sheet: A1:B2 -> D1:E2 (A2 and B2 are absent/empty)
    copy_range(ws, ws, "A1:B2", "D1")
    assert ws["D1"].value == "Styled"
    assert ws["D1"].font.bold is True
    assert isinstance(copy(ws["D1"].fill), openpyxl.styles.GradientFill)
    assert ws["D1"].fill.type == "linear"
    assert ws["D1"].border.left.style == "thin"
    assert ws["D1"].alignment.horizontal == "right"
    assert ws["D1"].number_format == "#,##0.00"

    assert ws["E1"].value == "Plain"
    assert ws["E1"].font.bold is False
    assert ws["E1"].fill.fill_type is None

    assert ws["D2"].value is None
    assert ws["D2"].font.bold is False
    # Absent source B2 with absent target E2 should not materialize E2.
    assert (2, 5) not in ws._cells

    # Overlapping self-copy: D1:E2 -> E1:F2
    copy_range(ws, ws, "D1:E2", "E1")
    assert ws["E1"].value == "Styled"
    assert ws["E1"].font.bold is True
    assert isinstance(copy(ws["E1"].fill), openpyxl.styles.GradientFill)
    assert ws["E1"].fill.type == "linear"
    assert ws["F1"].value == "Plain"
    assert ws["F1"].font.bold is False
    assert (2, 6) not in ws._cells


def test_sparse_delete_range_does_not_grow_cells_dict():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sparse"
    ws["A1"] = "Keep"
    ws["B2"] = "Remove1"
    ws["B2"].font = openpyxl.styles.Font(bold=True)
    ws["J50"] = "Remove2"
    ws["J50"].fill = openpyxl.styles.PatternFill("solid", fgColor="00FF00")
    ws["Z100"] = "Outside"

    initial_keys = set(ws._cells.keys())
    assert len(initial_keys) == 4

    delete_range(ws, "B2:T100")

    assert set(ws._cells.keys()) == initial_keys
    assert ws["A1"].value == "Keep"
    assert ws["Z100"].value == "Outside"
    assert ws["B2"].value is None
    assert ws["B2"].font.bold is False
    assert ws["J50"].value is None
    assert ws["J50"].fill.fill_type is None


def test_sparse_delete_range_operation_preserves_sparsity_and_styles(tmp_path):
    path = tmp_path / "sparse_shift.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sparse"
    ws["A1"] = "Top"
    ws["A1"].font = openpyxl.styles.Font(bold=True)
    ws["A5"] = "MovedUp"
    ws["A5"].font = openpyxl.styles.Font(italic=True)
    ws["E1"] = "RightVal"
    ws["E1"].font = openpyxl.styles.Font(bold=True)
    wb.save(path)
    wb.close()

    res_up = delete_range_operation(
        str(path), "Sparse", "A1", "A1", shift_direction="up"
    )
    assert res_up["status"] == "success"
    wb_after = openpyxl.load_workbook(path)
    ws_after = wb_after["Sparse"]
    assert ws_after["A1"].value is None
    assert ws_after["A1"].font.bold is False
    assert ws_after["A4"].value == "MovedUp"
    assert ws_after["A4"].font.italic is True
    assert ws_after["A5"].value is None
    assert (2, 1) not in ws_after._cells
    assert (3, 1) not in ws_after._cells
    wb_after.close()
