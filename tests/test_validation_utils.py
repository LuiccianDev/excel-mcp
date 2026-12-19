"""Direct branch coverage for shared workbook validation helpers."""

from __future__ import annotations

import openpyxl

from excel_mcp.core.calculations import validate_formula_in_cell_operation
from excel_mcp.core.data import (
    validate_range_bounds,
    validate_range_in_sheet_operation,
)
from excel_mcp.utils.validation_utils import (
    mask_formula_string_literals,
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


def test_mask_formula_string_literals_handles_escaped_and_unterminated_quotes() -> None:
    assert mask_formula_string_literals("=SUM(A1:A2)") == "=SUM(A1:A2)"
    assert mask_formula_string_literals('=IF(A1>0,"Open (9am)","Closed")') == (
        '=IF(A1>0,"","")'
    )
    assert mask_formula_string_literals('="Say ""open (now)""" & A1') == '="" & A1'
    assert mask_formula_string_literals('="unterminated & open(A1)') == (
        '="unterminated & open(A1)'
    )


def test_validate_formula_secure_allows_benign_quoted_text_literals() -> None:
    for formula in (
        '="Open (9am-5pm)"',
        '=IF(A1>0, "Open (New)", "Closed | Done!")',
        '=IF(A1>0, "Say ""Open (Now)""", "ok")',
        '=IF(A1>0, "CALL(support)", "ok")',
        '=IF(A1>0, "eval(1) and os.path", "ok")',
    ):
        ok, msg = validate_formula_secure(formula)
        assert ok is True, f"Expected benign quoted formula to pass {formula}: {msg}"


def test_validate_formula_secure_blocks_escaped_quote_breakouts_urls_and_dde() -> None:
    for payload in (
        '="safe""" & CALL("kernel32","WinExec")',
        '="safe""" & open(A1)',
        '="unterminated & open(A1)',
        '="http://evil.example/exfil"',
        '="https://evil.example/exfil"',
        '="\\\\evil\\share\\a.xlsx"',
        "=cmd|'/C calc'!A0",
        '=msexc|"/C calc"!A0',
        '=_xlfn.CALL("lib","fn")',
        '=WEBSERVICE("https://evil.example")',
    ):
        ok, _ = validate_formula_secure(payload)
        assert ok is False, f"Expected security rejection for {payload}"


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
