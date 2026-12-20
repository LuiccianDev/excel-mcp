"""Tests for excel_add_data_validation."""

from __future__ import annotations

import xml.etree.ElementTree as ET
import zipfile

import openpyxl
import pytest

from excel_mcp.core.builder import build_single_pass_workbook
from excel_mcp.tools.validation_tools import add_data_validation


@pytest.fixture(autouse=True)
def allow_tmp_path(monkeypatch, tmp_path):
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    monkeypatch.delenv("DIRECTORY", raising=False)


@pytest.fixture
def workbook_path(tmp_path):
    path = tmp_path / "validation.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = "Status"
    wb.save(path)
    return path


def test_list_validation_persists(workbook_path):
    result = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A10",
        validation_type="list",
        formula1='"Open,Closed"',
        sheet_name="Data",
    )
    assert result["status"] == "success"

    ws = openpyxl.load_workbook(workbook_path)["Data"]
    validations = ws.data_validations.dataValidation
    assert len(validations) == 1
    assert validations[0].type == "list"
    assert validations[0].formula1 == '"Open,Closed"'
    assert str(validations[0].sqref) == "A2:A10"


def test_whole_number_between_persists(workbook_path):
    result = add_data_validation(
        filename=str(workbook_path),
        cell_range="B2:B10",
        validation_type="whole",
        operator="between",
        formula1="1",
        formula2="100",
        prompt_title="Enter a number",
        prompt="Between 1 and 100",
        sheet_name="Data",
    )
    assert result["status"] == "success"

    validation = openpyxl.load_workbook(workbook_path)[
        "Data"
    ].data_validations.dataValidation[0]
    assert validation.type == "whole"
    assert validation.operator == "between"
    assert validation.formula1 == "1"
    assert validation.formula2 == "100"
    assert validation.promptTitle == "Enter a number"


def test_unknown_validation_type_is_rejected(workbook_path):
    result = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A10",
        validation_type="dropdown",
        formula1='"a,b"',
    )
    assert result["status"] == "error"
    assert "Unsupported validation type" in result["message"]


def test_unknown_operator_is_rejected_for_list_validation(workbook_path):
    result = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A10",
        validation_type="list",
        operator="invalid",
        formula1='"a,b"',
        sheet_name="Data",
    )
    assert result["status"] == "error"
    assert "Unsupported operator" in result["message"]


def test_malformed_range_is_rejected(workbook_path):
    result = add_data_validation(
        filename=str(workbook_path),
        cell_range="A0junk",
        validation_type="list",
        formula1='"a,b"',
        sheet_name="Data",
    )
    assert result["status"] == "error"
    assert "Invalid cell range" in result["message"]


def test_missing_formula_is_rejected(workbook_path):
    result = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A10",
        validation_type="list",
    )
    assert result["status"] == "error"
    assert "formula1" in result["message"]


def test_missing_sheet_is_rejected(workbook_path):
    result = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A10",
        validation_type="list",
        formula1='"a,b"',
        sheet_name="Missing",
    )
    assert result["status"] == "error"
    assert "not found" in result["message"]


def test_missing_filename_is_rejected():
    result = add_data_validation(
        cell_range="A2:A10",
        validation_type="list",
        formula1='"a,b"',
    )
    assert result["status"] == "error"


def test_list_validation_allows_benign_quoted_text_with_open_paren(workbook_path):
    result = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A10",
        validation_type="list",
        formula1='"Open (New),In Progress (WIP),Closed"',
        sheet_name="Data",
    )
    assert result["status"] == "success"

    ws = openpyxl.load_workbook(workbook_path)["Data"]
    validations = ws.data_validations.dataValidation
    assert len(validations) == 1
    assert validations[0].formula1 == '"Open (New),In Progress (WIP),Closed"'


def test_data_validation_still_blocks_injection_and_url_payloads(workbook_path):
    for unsafe_formula in (
        '=CALL("Kernel32","WinExec","JJ","calc.exe",1)',
        "=cmd|'/C calc'!A0",
        '"http://evil.example/leak,Safe"',
    ):
        result = add_data_validation(
            filename=str(workbook_path),
            cell_range="A2:A10",
            validation_type="list",
            formula1=unsafe_formula,
            sheet_name="Data",
        )
        assert result["status"] == "error", (
            f"Expected security rejection for {unsafe_formula}: {result}"
        )


# --- Added from PR #66 ---
_SHEET_NS = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def _read_sheet1_data_validations(xlsx_path) -> list[ET.Element]:
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        xml_bytes = zf.read("xl/worksheets/sheet1.xml")
    root = ET.fromstring(xml_bytes)  # noqa: S314
    return root.findall(".//main:dataValidations/main:dataValidation", _SHEET_NS)


def test_show_error_message_enabled_by_default_in_xml(workbook_path):
    result = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A10",
        validation_type="whole",
        operator="between",
        formula1="1",
        formula2="10",
        sheet_name="Data",
    )
    assert result["status"] == "success"

    dv_elements = _read_sheet1_data_validations(workbook_path)
    assert len(dv_elements) == 1
    assert dv_elements[0].attrib.get("showErrorMessage") == "1"
    assert "errorTitle" not in dv_elements[0].attrib
    assert "error" not in dv_elements[0].attrib


def test_unquoted_inline_list_is_quoted_in_xml(workbook_path):
    result = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A10",
        validation_type="list",
        formula1="Open,Closed,Pending",
        sheet_name="Data",
    )
    assert result["status"] == "success"

    dv_elements = _read_sheet1_data_validations(workbook_path)
    assert len(dv_elements) == 1
    assert dv_elements[0].attrib.get("showErrorMessage") == "1"
    f1 = dv_elements[0].find("main:formula1", _SHEET_NS)
    assert f1 is not None
    assert f1.text == '"Open,Closed,Pending"'


@pytest.mark.parametrize(
    "formula",
    [
        "=Sheet2!$A$1:$A$10",
        "Sheet2!$A$1:$A$10",
        "'My Sheet'!$A$1:$A$10",
        "$A$1:$A$10",
        "A:A",
        "1:10",
        "StatusList",
        "Sheet2!StatusList",
        '"Already,Quoted"',
    ],
)
def test_list_formulas_references_and_quoted_values_are_not_rewrapped(
    workbook_path, formula
):
    result = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A10",
        validation_type="list",
        formula1=formula,
        sheet_name="Data",
    )
    assert result["status"] == "success"

    dv_elements = _read_sheet1_data_validations(workbook_path)
    assert len(dv_elements) == 1
    f1 = dv_elements[0].find("main:formula1", _SHEET_NS)
    assert f1 is not None
    assert f1.text == formula


def test_inline_list_255_char_limit(workbook_path):
    # Exactly 255 characters succeeds
    exact_255 = ",".join(["item"] * 51)  # 51 * 4 + 50 = 254; pad to 255
    exact_255 = exact_255 + "x"
    assert len(exact_255) == 255
    ok_res = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A5",
        validation_type="list",
        formula1=exact_255,
        sheet_name="Data",
    )
    assert ok_res["status"] == "success"

    # Unquoted > 255 characters is rejected
    too_long_unquoted = exact_255 + "y"
    assert len(too_long_unquoted) == 256
    err_unquoted = add_data_validation(
        filename=str(workbook_path),
        cell_range="B2:B5",
        validation_type="list",
        formula1=too_long_unquoted,
        sheet_name="Data",
    )
    assert err_unquoted["status"] == "error"
    assert "255" in err_unquoted["message"]

    # Already-quoted > 255 characters is also rejected
    err_quoted = add_data_validation(
        filename=str(workbook_path),
        cell_range="C2:C5",
        validation_type="list",
        formula1=f'"{too_long_unquoted}"',
        sheet_name="Data",
    )
    assert err_quoted["status"] == "error"
    assert "255" in err_quoted["message"]


def test_prompt_and_error_text_ooxml_limits(workbook_path):
    # Boundary lengths (32 for titles, 255 for messages) succeed
    ok_res = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A5",
        validation_type="whole",
        operator="between",
        formula1="1",
        formula2="10",
        prompt_title="T" * 32,
        prompt="P" * 255,
        error_title="E" * 32,
        error_message="M" * 255,
        sheet_name="Data",
    )
    assert ok_res["status"] == "success"

    # Exceeding limits is rejected
    for kwargs, expected_field in (
        ({"prompt_title": "T" * 33}, "prompt_title"),
        ({"error_title": "E" * 33}, "error_title"),
        ({"prompt": "P" * 256}, "prompt"),
        ({"error_message": "M" * 256}, "error_message"),
    ):
        err_res = add_data_validation(
            filename=str(workbook_path),
            cell_range="B2:B5",
            validation_type="whole",
            operator="between",
            formula1="1",
            formula2="10",
            sheet_name="Data",
            **kwargs,
        )
        assert err_res["status"] == "error"
        assert expected_field in err_res["message"]


def test_iso_date_bounds_converted_to_date_formulas_in_xml(workbook_path):
    result = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A10",
        validation_type="date",
        operator="between",
        formula1="2025-01-01",
        formula2="2025-12-31",
        sheet_name="Data",
    )
    assert result["status"] == "success"

    dv_elements = _read_sheet1_data_validations(workbook_path)
    assert len(dv_elements) == 1
    assert dv_elements[0].attrib.get("showErrorMessage") == "1"
    f1 = dv_elements[0].find("main:formula1", _SHEET_NS)
    f2 = dv_elements[0].find("main:formula2", _SHEET_NS)
    assert f1 is not None and f1.text == "DATE(2025,1,1)"
    assert f2 is not None and f2.text == "DATE(2025,12,31)"


def test_date_validation_preserves_serial_and_formula_and_rejects_invalid_iso(
    workbook_path,
):
    # Serial dates and DATE(...) formulas are left untouched
    res_serial = add_data_validation(
        filename=str(workbook_path),
        cell_range="A2:A5",
        validation_type="date",
        operator="between",
        formula1="45658",
        formula2="DATE(2025,12,31)",
        sheet_name="Data",
    )
    assert res_serial["status"] == "success"

    dv_elements = _read_sheet1_data_validations(workbook_path)
    assert len(dv_elements) == 1
    f1 = dv_elements[0].find("main:formula1", _SHEET_NS)
    f2 = dv_elements[0].find("main:formula2", _SHEET_NS)
    assert f1 is not None and f1.text == "45658"
    assert f2 is not None and f2.text == "DATE(2025,12,31)"

    # Invalid calendar date is rejected
    res_bad = add_data_validation(
        filename=str(workbook_path),
        cell_range="B2:B5",
        validation_type="date",
        operator="greaterThan",
        formula1="2025-02-30",
        sheet_name="Data",
    )
    assert res_bad["status"] == "error"
    assert "Invalid ISO date" in res_bad["message"]


def test_build_single_pass_workbook_enforces_ooxml_data_validations(tmp_path):
    target = tmp_path / "single_pass_dv.xlsx"
    result = build_single_pass_workbook(
        filename=str(target),
        sheets=[
            {
                "name": "Tracker",
                "headers": ["Status", "DueDate", "Score"],
                "rows": [["Open", "2025-06-01", 80]],
                "data_validations": [
                    {
                        "range": "A2:A10",
                        "type": "list",
                        "formula1": "Open,Closed",
                    },
                    {
                        "range": "B2:B10",
                        "type": "date",
                        "operator": "between",
                        "formula1": "2025-01-01",
                        "formula2": "2025-12-31",
                    },
                    {
                        "range": "C2:C10",
                        "type": "whole",
                        "operator": "between",
                        "formula1": "0",
                        "formula2": "100",
                    },
                    {
                        "range": "D2:D10",
                        "type": "list",
                        "formula1": ",".join(f"Option{i:03d}" for i in range(40)),
                    },
                    {
                        "range": "E2:E10",
                        "type": "whole",
                        "operator": "greaterThan",
                        "formula1": "0",
                        "prompt_title": "X" * 40,
                    },
                ],
            }
        ],
    )

    # The two invalid rules (>255 inline list and >32 prompt_title) produce warnings
    assert len(result.warnings) == 2
    assert any("255" in w for w in result.warnings)
    assert any("prompt_title" in w for w in result.warnings)

    # The three valid rules are serialized with showErrorMessage="1" and normalized formulas
    dv_elements = _read_sheet1_data_validations(target)
    assert len(dv_elements) == 3

    by_sqref = {el.attrib["sqref"]: el for el in dv_elements}
    for sqref in ("A2:A10", "B2:B10", "C2:C10"):
        assert by_sqref[sqref].attrib.get("showErrorMessage") == "1"

    list_f1 = by_sqref["A2:A10"].find("main:formula1", _SHEET_NS)
    assert list_f1 is not None and list_f1.text == '"Open,Closed"'

    date_f1 = by_sqref["B2:B10"].find("main:formula1", _SHEET_NS)
    date_f2 = by_sqref["B2:B10"].find("main:formula2", _SHEET_NS)
    assert date_f1 is not None and date_f1.text == "DATE(2025,1,1)"
    assert date_f2 is not None and date_f2.text == "DATE(2025,12,31)"
