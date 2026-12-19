"""Direct branch coverage for shared workbook validation helpers."""

from __future__ import annotations

import openpyxl
import pytest

from excel_mcp.core.calculations import (
    FormulaSecurityError,
    apply_formula,
    validate_formula_in_cell_operation,
)
from excel_mcp.core.data import (
    validate_range_bounds,
    validate_range_in_sheet_operation,
)
from excel_mcp.exceptions.exception_core import FormulaError, ValidationError
from excel_mcp.utils.validation_utils import (
    _has_balanced_parentheses,
    validate_cell_value_secure,
    validate_formula,
    validate_formula_secure,
)


def workbook_path(tmp_path):
    path = tmp_path / "validation-utils.xlsx"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Data"
    sheet["A1"] = "Header"
    sheet["B2"] = 42
    workbook.save(path)
    return path


def test_validate_formula_rejects_missing_prefix_and_parentheses() -> None:
    assert validate_formula("SUM(A1)")[0] is False
    assert validate_formula("=SUM(A1")[0] is False
    assert validate_formula("=SUM(A1))")[0] is False


def test_validate_formula_rejects_unsafe_functions() -> None:
    valid, message = validate_formula("=INDIRECT(A1)")
    assert valid is False
    assert "Unsafe function" in message


def test_validate_formula_accepts_balanced_formula() -> None:
    assert validate_formula("=SUM(A1:A2)") == (True, "Formula is valid")


def test_validate_formula_operation_reports_invalid_inputs(tmp_path) -> None:
    path = workbook_path(tmp_path)
    assert (
        validate_formula_in_cell_operation(str(path), "Data", "0A", "=SUM(A1)")[
            "status"
        ]
        == "error"
    )
    assert (
        validate_formula_in_cell_operation(str(path), "Missing", "A1", "=SUM(A1)")[
            "status"
        ]
        == "error"
    )
    assert (
        validate_formula_in_cell_operation(str(path), "Data", "A1", "SUM(A1)")["status"]
        == "error"
    )


def test_validate_formula_operation_accepts_valid_formula(tmp_path) -> None:
    result = validate_formula_in_cell_operation(
        str(workbook_path(tmp_path)), "Data", "A1", "=SUM(A1:B2)"
    )
    assert result["status"] == "success"
    assert result["valid"] is True


def test_validate_range_operation_reports_bounds_and_success(tmp_path) -> None:
    path = workbook_path(tmp_path)
    valid = validate_range_in_sheet_operation(str(path), "Data", "A1", "B2")
    assert valid["status"] == "success"
    assert valid["extends_beyond_data"] is False
    assert (
        validate_range_in_sheet_operation(str(path), "Data", "Z1")["status"] == "error"
    )
    assert (
        validate_range_in_sheet_operation(str(path), "Missing", "A1")["status"]
        == "error"
    )


def test_validate_range_bounds_checks_each_dimension(tmp_path) -> None:
    sheet = openpyxl.Workbook().active
    sheet["A1"] = "x"
    assert validate_range_bounds(sheet, 1, 1, 1, 1)[0] is True
    assert validate_range_bounds(sheet, 0, 1)[0] is False
    assert validate_range_bounds(sheet, 1, 0)[0] is False
    assert validate_range_bounds(sheet, 2, 1)[0] is False
    assert validate_range_bounds(sheet, 1, 2)[0] is False
    assert validate_range_bounds(sheet, 1, 1, 0, 1)[0] is False
    assert validate_range_bounds(sheet, 1, 1, 1, 0)[0] is False


def test_3d_sheet_ranges_and_escaped_quotes_accepted(tmp_path) -> None:
    path = workbook_path(tmp_path)
    valid_formulas = (
        "=SUM(Sheet1:Sheet3!A1:A10)",
        "=SUM('Sheet 1:Sheet 3'!A1:A10)",
        "=SUM('Sheet 1':'Sheet 3'!A1:A10)",
        "=SUM('Q1 2026:Q4 2026'!B2:B20)",
        "=SUM('Sheet 1':Sheet3!A1:A10)",
        "=SUM(Sheet1:'Sheet 3'!A1:A10)",
        '=IF(A1>0, "Call(us)", "OK")',
        '=IF(A1>0, "open(ticket)", "OK")',
        '=IF(A1>0, "say ""Call(us)""", "OK")',
        '=IF(A1>0, "say ""ZZZZ99999999""", "OK")',
    )
    for idx, formula in enumerate(valid_formulas, start=1):
        val_res = validate_formula_in_cell_operation(str(path), "Data", "C1", formula)
        assert val_res["status"] == "success", (
            f"Validation rejected {formula!r}: {val_res}"
        )
        apply_res = apply_formula(str(path), "Data", f"C{idx}", formula)
        assert apply_res["status"] == "success"
        assert apply_res["formula"] == formula


def test_degenerate_and_unclosed_formulas_raise_syntax_validation_error(
    tmp_path,
) -> None:
    path = workbook_path(tmp_path)
    for bad_formula in (
        "=",
        " =    ",
        '="unclosed string',
        '=SUM(A1:A10) + "unclosed(',
    ):
        ok_sec, _ = validate_formula_secure(bad_formula)
        assert ok_sec is False
        op_res = validate_formula_in_cell_operation(
            str(path), "Data", "C1", bad_formula
        )
        assert op_res["status"] == "error"
        assert "Invalid formula syntax" in op_res["message"]
        with pytest.raises(ValidationError, match="Invalid formula syntax"):
            apply_formula(str(path), "Data", "C1", bad_formula)


def test_out_of_bounds_formula_references_rejected(tmp_path) -> None:
    path = workbook_path(tmp_path)
    range_res = validate_formula_in_cell_operation(
        str(path), "Data", "C1", "=SUM(A1:ZZZZ99999999)"
    )
    assert range_res["status"] == "error"
    assert "Invalid cell range reference in formula" in range_res["message"]
    with pytest.raises(ValidationError, match="Invalid cell range reference"):
        apply_formula(str(path), "Data", "C1", "=SUM(Sheet1:Sheet3!A1:ZZZZ99999999)")

    cell_res = validate_formula_in_cell_operation(
        str(path), "Data", "C1", "=ZZZZ99999999+1"
    )
    assert cell_res["status"] == "error"
    assert "Invalid cell reference in formula" in cell_res["message"]
    with pytest.raises(ValidationError, match="Invalid cell reference in formula"):
        apply_formula(str(path), "Data", "C1", "=ZZZZ99999999+1")


def test_apply_formula_wraps_worksheet_write_exception(tmp_path) -> None:
    path = tmp_path / "merged_write.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    ws.merge_cells("A1:B2")
    wb.save(path)
    wb.close()

    with pytest.raises(FormulaError, match="Failed to apply formula to cell"):
        apply_formula(str(path), "Data", "B2", "=1+1")


def test_security_errors_still_raise_formula_security_error(tmp_path) -> None:
    path = workbook_path(tmp_path)
    for evil in (
        '=CALL("lib","fn")',
        '=CALL ("lib","fn")',
        '=HYPERLINK("http://evil.com")',
        "='\\\\evil\\share\\[a.xlsx]Sheet1'!A1",
        "+cmd|'/C calc'!A0",
    ):
        with pytest.raises(FormulaSecurityError):
            apply_formula(str(path), "Data", "C1", evil)


def test_reversed_parentheses_and_prefixed_cell_value_branches() -> None:
    ok_rev, msg_rev = _has_balanced_parentheses("=SUM)(A1:A10")
    assert ok_rev is False
    assert "Unmatched closing parenthesis" in msg_rev

    ok_sec, msg_sec = validate_formula_secure("=)(")
    assert ok_sec is False
    assert "Unmatched closing parenthesis" in msg_sec

    ok_unclosed, msg_unclosed = _has_balanced_parentheses('="unclosed')
    assert ok_unclosed is False
    assert "Unclosed string literal" in msg_unclosed

    # Prefixed external add-in function check (_is_blocked_function_name line 202)
    assert validate_cell_value_secure("+1+2+_xll.custom_addin(1)")[0] is False
    assert validate_cell_value_secure("+1+2+_xludf.evil_func(A1)")[0] is False

    # Bare prefix characters (_extract_prefixed_formula_candidate line 213)
    for bare_prefix in ("+", "-", "@", " +-@ "):
        assert validate_cell_value_secure(bare_prefix)[0] is True

    # Empty and whitespace-only strings (validate_cell_value_secure line 239)
    assert validate_cell_value_secure("") == (True, "Empty string is safe")
    assert validate_cell_value_secure("   ") == (True, "Empty string is safe")
