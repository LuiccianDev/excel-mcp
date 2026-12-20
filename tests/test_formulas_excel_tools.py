from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from excel_mcp.config import ConfigurationManager
from excel_mcp.core.calculations import validate_formula_in_cell_operation
from excel_mcp.tools import formulas_excel_tools


TEST_SHEET = "Sheet1"
TEST_CELL = "A1"
TEST_FORMULA = "=SUM(A1:A10)"
TEST_INVALID_FORMULA = "=SUM(A1:A10"


def create_test_workbook(tmp_path: Path, filename: str = "test_workbook.xlsx") -> str:
    """Create a test workbook with a sheet."""
    test_file = str(tmp_path / filename)
    wb = Workbook()
    wb.active.title = TEST_SHEET
    wb.save(test_file)
    return test_file


def test_validate_formula_in_cell_operation_valid(tmp_path: Path) -> None:
    """Test real validation with valid formula."""
    test_file = create_test_workbook(tmp_path)

    result = validate_formula_in_cell_operation(
        filepath=test_file,
        sheet_name=TEST_SHEET,
        cell=TEST_CELL,
        formula=TEST_FORMULA,
    )

    assert result["status"] == "success"
    assert result["valid"] is True
    assert result["cell"] == TEST_CELL
    assert result["formula"] == TEST_FORMULA
    assert "ready to be applied" in result["message"]


def test_validate_formula_in_cell_operation_allows_digits_in_functions_sheets_and_strings(
    tmp_path: Path,
) -> None:
    """Verify formula validator allows digit-suffixed functions, sheet names, and string literals."""
    test_file = create_test_workbook(tmp_path)
    for formula in (
        "=ATAN2(A1,B1)",
        "=DAYS360(A1,B1)",
        "=Phase2!A1",
        "='Sheet 2'!$A$1",
        '="Item0"',
    ):
        result = validate_formula_in_cell_operation(
            filepath=test_file,
            sheet_name=TEST_SHEET,
            cell="C1",
            formula=formula,
        )
        assert result["status"] == "success", (
            f"Rejected valid formula {formula}: {result}"
        )


def test_validate_and_apply_formula_accepts_tables_named_ranges_3d_refs_and_quoted_text(
    tmp_path: Path,
) -> None:
    """Verify structured table refs, named ranges, 3D sheet ranges, and benign quoted text pass."""
    from excel_mcp.core.calculations import apply_formula, apply_formula_secure

    test_file = create_test_workbook(tmp_path)
    from openpyxl import load_workbook
    from openpyxl.workbook.defined_name import DefinedName

    wb = load_workbook(test_file)
    wb.defined_names.add(DefinedName("Sales2024", attr_text=f"{TEST_SHEET}!$A$1:$A$5"))
    wb.defined_names.add(DefinedName("Sales2025", attr_text=f"{TEST_SHEET}!$B$1:$B$5"))
    wb.save(test_file)
    wb.close()
    valid_formulas = (
        "=SUM(Table1[Amount])",
        "=SUM(Table1[[#Data],[Q1]:[Q4]])",
        "=SUM(T1[A0])",
        "=SUM([@Amount])",
        "=SUM(Sales2025)",
        "=SUM(Sales2024:Sales2025)",
        "=SUM(Sheet1:Sheet3!A1)",
        "=SUM(Sheet1:Sheet3!A1:B10)",
        "=SUM('Jan 2025:Mar 2025'!A1)",
        "=SUM('Jan 2025':'Mar 2025'!$A$1:$B$5)",
        '=IF(A1>0, "Open (9am-5pm)", "Closed")',
        '=IF(A1>0, "Item ""A0""", "ok")',
    )

    for idx, formula in enumerate(valid_formulas, start=1):
        cell = f"C{idx}"
        val_result = validate_formula_in_cell_operation(
            filepath=test_file,
            sheet_name=TEST_SHEET,
            cell=cell,
            formula=formula,
        )
        assert val_result["status"] == "success", (
            f"validate_formula_in_cell_operation rejected {formula}: {val_result}"
        )

        secure_result = apply_formula_secure(test_file, TEST_SHEET, cell, formula)
        assert secure_result["status"] == "success", (
            f"apply_formula_secure rejected {formula}: {secure_result}"
        )

        direct_result = apply_formula(test_file, TEST_SHEET, cell, formula)
        assert direct_result["status"] == "success"


def test_validate_formula_in_cell_operation_rejects_out_of_bounds_refs(
    tmp_path: Path,
) -> None:
    """Verify genuine out-of-bounds A1 cell and range references are still rejected."""
    test_file = create_test_workbook(tmp_path)
    for invalid_formula in (
        "=SUM(A0)",
        "=SUM(A1:A1048577)",
        "=SUM(XFD1048577)",
        "=SUM($XFE1)",
        "=SUM(Sheet1:Sheet3!A0)",
        "=SUM('Jan 2025:Mar 2025'!A1048577)",
        "=SUM(Table1[Amount])+A0",
        '=IF(A1>0, "Item ""ok""", A0)',
    ):
        result = validate_formula_in_cell_operation(
            filepath=test_file,
            sheet_name=TEST_SHEET,
            cell="D1",
            formula=invalid_formula,
        )
        assert result["status"] == "error", (
            f"Expected out-of-bounds rejection for {invalid_formula}: {result}"
        )
        assert "Invalid cell" in result["message"]


def test_validate_formula_in_cell_operation_invalid_syntax(tmp_path: Path) -> None:
    """Test real validation with invalid formula syntax."""
    test_file = create_test_workbook(tmp_path)

    result = validate_formula_in_cell_operation(
        filepath=test_file,
        sheet_name=TEST_SHEET,
        cell=TEST_CELL,
        formula=TEST_INVALID_FORMULA,
    )

    assert result["status"] == "error"
    assert "Invalid formula syntax" in result["message"]


def test_validate_formula_in_cell_operation_invalid_cell(tmp_path: Path) -> None:
    """Test real validation with invalid cell reference."""
    test_file = create_test_workbook(tmp_path)

    result = validate_formula_in_cell_operation(
        filepath=test_file,
        sheet_name=TEST_SHEET,
        cell="INVALID",
        formula=TEST_FORMULA,
    )

    assert result["status"] == "error"
    assert "Invalid cell reference" in result["message"]


def test_validate_formula_in_cell_operation_sheet_not_found(tmp_path: Path) -> None:
    """Test real validation with non-existent sheet."""
    test_file = create_test_workbook(tmp_path)

    result = validate_formula_in_cell_operation(
        filepath=test_file,
        sheet_name="NonExistentSheet",
        cell=TEST_CELL,
        formula=TEST_FORMULA,
    )

    assert result["status"] == "error"
    assert "Sheet 'NonExistentSheet' not found" in result["message"]


def test_validate_formula_syntax_valid(tmp_path: Path) -> None:
    """Test successful formula validation via tool wrapper."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = create_test_workbook(tmp_path)

    result = formulas_excel_tools.validate_formula_syntax(
        filename=test_file,
        sheet_name=TEST_SHEET,
        cell=TEST_CELL,
        formula=TEST_FORMULA,
    )

    assert result["status"] == "success"
    assert result["valid"] is True
    assert result["formula"] == TEST_FORMULA
    assert result["cell"] == TEST_CELL


def test_validate_formula_syntax_invalid(tmp_path: Path) -> None:
    """Test validation of invalid formula via tool wrapper."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = create_test_workbook(tmp_path)

    result = formulas_excel_tools.validate_formula_syntax(
        filename=test_file,
        sheet_name=TEST_SHEET,
        cell=TEST_CELL,
        formula=TEST_INVALID_FORMULA,
    )

    assert result["status"] == "error"
    assert "Invalid formula syntax" in result["message"]


def test_apply_formula_success(tmp_path: Path) -> None:
    """Test successful formula application."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = create_test_workbook(tmp_path)

    with patch("excel_mcp.tools.formulas_excel_tools.apply_formula") as mock_apply:
        mock_apply.return_value = {
            "status": "success",
            "cell": TEST_CELL,
            "formula": TEST_FORMULA,
            "message": "Applied formula successfully",
        }

        result = formulas_excel_tools.apply_formula_excel(
            filename=test_file,
            sheet_name=TEST_SHEET,
            cell=TEST_CELL,
            formula=TEST_FORMULA,
        )

        assert result["status"] == "success"
        assert result["cell"] == TEST_CELL
        assert result["formula"] == TEST_FORMULA

        mock_apply.assert_called_once_with(
            str(Path(test_file).resolve()), TEST_SHEET, TEST_CELL, TEST_FORMULA
        )


def test_apply_formula_validation_failure(tmp_path: Path) -> None:
    """Test formula application with invalid formula."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = create_test_workbook(tmp_path)

    result = formulas_excel_tools.apply_formula_excel(
        filename=test_file,
        sheet_name=TEST_SHEET,
        cell=TEST_CELL,
        formula=TEST_INVALID_FORMULA,
    )

    assert result["status"] == "error"
    assert "Invalid formula syntax" in result["message"]


def test_apply_formula_real_integration(tmp_path: Path) -> None:
    """Integration test: apply formula to real workbook."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = create_test_workbook(tmp_path)

    from openpyxl import load_workbook

    wb = load_workbook(test_file)
    ws = wb[TEST_SHEET]
    ws["A1"] = 10
    ws["A2"] = 20
    wb.save(test_file)

    result = formulas_excel_tools.apply_formula_excel(
        filename=test_file,
        sheet_name=TEST_SHEET,
        cell="A3",
        formula="=A1+A2",
    )

    assert result["status"] == "success"
    assert result["cell"] == "A3"
    assert result["formula"] == "=A1+A2"

    wb = load_workbook(test_file, data_only=False)
    ws = wb[TEST_SHEET]
    assert ws["A3"].value == "=A1+A2"
