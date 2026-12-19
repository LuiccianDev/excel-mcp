from pathlib import Path
from unittest.mock import patch

import pytest

from excel_mcp.exceptions.exception_tools import ValidationError
from excel_mcp.tools import format_tools


# Test data
TEST_DIR = Path(__file__).parent.parent / "documents"
TEST_DIR.mkdir(exist_ok=True)
TEST_FILENAME = str(TEST_DIR / "test_workbook.xlsx")
TEST_SHEET = "Sheet1"
TEST_NEW_SHEET = "NewSheet"
TEST_RANGE_START = "A1"
TEST_RANGE_END = "B2"


@pytest.fixture(autouse=True)
def allow_test_directory(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(TEST_DIR))
    monkeypatch.delenv("DIRECTORY", raising=False)


# Test for format_range
def test_format_range_success() -> None:
    """Test successful cell formatting."""
    with patch("excel_mcp.tools.format_tools.format_range") as mock_format:
        mock_format.return_value = {
            "status": "success",
            "message": "Format applied",
            "range": f"{TEST_RANGE_START}:{TEST_RANGE_END}",
        }

        result = format_tools.format_range_excel(
            filename=TEST_FILENAME,
            sheet_name=TEST_SHEET,
            start_cell=TEST_RANGE_START,
            end_cell=TEST_RANGE_END,
            bold=True,
            font_size=12,
        )

        assert result.status == "success"
        assert result.data is not None
        assert result.data.range == f"{TEST_RANGE_START}:{TEST_RANGE_END}"
        mock_format.assert_called_once()


def test_format_range_validation_error() -> None:
    """Test formatting with invalid input."""
    with patch("excel_mcp.tools.format_tools.format_range") as mock_format:
        mock_format.side_effect = ValidationError("Invalid cell reference")

        result = format_tools.format_range_excel(
            filename=TEST_FILENAME,
            sheet_name=TEST_SHEET,
            start_cell="invalid",
            end_cell=TEST_RANGE_END,
        )

        assert result.status == "error"
        assert "Invalid" in (result.message or "")
        mock_format.assert_called_once()


# Test for copy_worksheet
def test_copy_worksheet_success() -> None:
    """Test successful worksheet copy."""
    with patch("excel_mcp.tools.format_tools.copy_sheet") as mock_copy:
        mock_copy.return_value = {"status": "success", "message": "Sheet copied"}

        result = format_tools.copy_worksheet(TEST_FILENAME, TEST_SHEET, TEST_NEW_SHEET)

        assert result.status == "success"
        assert result.data is not None
        assert result.data.target_sheet == TEST_NEW_SHEET
        mock_copy.assert_called_once_with(
            str(Path(TEST_FILENAME).resolve()), TEST_SHEET, TEST_NEW_SHEET
        )


# Test for delete_worksheet
def test_delete_worksheet_success() -> None:
    """Test successful worksheet deletion."""
    with patch("excel_mcp.tools.format_tools.delete_sheet") as mock_delete:
        mock_delete.return_value = {"status": "success", "message": "Sheet deleted"}

        result = format_tools.delete_worksheet(TEST_FILENAME, TEST_SHEET)

        assert result.status == "success"
        assert result.data is not None
        assert result.data.sheet_name == TEST_SHEET


# Test for rename_worksheet
def test_rename_worksheet_success() -> None:
    """Test successful worksheet renaming."""
    with patch("excel_mcp.tools.format_tools.rename_sheet") as mock_rename:
        mock_rename.return_value = {"status": "success", "message": "Sheet renamed"}

        result = format_tools.rename_worksheet(
            TEST_FILENAME, TEST_SHEET, TEST_NEW_SHEET
        )

        assert result.status == "success"
        assert result.data is not None
        assert result.data.source_sheet == TEST_SHEET
        assert result.data.target_sheet == TEST_NEW_SHEET


# Test for get_workbook_metadata
def test_get_workbook_metadata_success() -> None:
    """Test successful retrieval of workbook metadata."""
    test_metadata = {
        "filename": "test_workbook.xlsx",
        "sheets": ["Sheet1", "Sheet2"],
        "size": 1024,
        "modified": 1700000000.0,
        "used_ranges": None,
    }

    with patch("excel_mcp.tools.format_tools.get_workbook_info") as mock_info:
        mock_info.return_value = test_metadata

        result = format_tools.get_workbook_metadata(TEST_FILENAME)

        assert result.status == "success"
        assert result.data is not None
        assert result.data.filename == "test_workbook.xlsx"
        assert result.data.sheets == ["Sheet1", "Sheet2"]
        mock_info.assert_called_once_with(
            str(Path(TEST_FILENAME).resolve()), include_ranges=False
        )


# Test for merge_cells
def test_merge_cells_success() -> None:
    """Test successful cell merging."""
    with patch("excel_mcp.tools.format_tools.merge_range") as mock_merge:
        mock_merge.return_value = {"status": "success", "message": "Range merged"}

        result = format_tools.merge_cells(
            TEST_FILENAME, TEST_SHEET, TEST_RANGE_START, TEST_RANGE_END
        )

        assert result.status == "success"
        assert result.data is not None
        assert result.data.range == f"{TEST_RANGE_START}:{TEST_RANGE_END}"


# Test for unmerge_cells
def test_unmerge_cells_success() -> None:
    """Test successful cell unmerging."""
    with patch("excel_mcp.tools.format_tools.unmerge_range") as mock_unmerge:
        mock_unmerge.return_value = {"status": "success", "message": "Range unmerged"}

        result = format_tools.unmerge_cells(
            TEST_FILENAME, TEST_SHEET, TEST_RANGE_START, TEST_RANGE_END
        )

        assert result.status == "success"
        assert result.data is not None
        assert result.data.range == f"{TEST_RANGE_START}:{TEST_RANGE_END}"


# Test for copy_range
def test_copy_range_success() -> None:
    """Test successful range copying."""
    with patch("excel_mcp.tools.format_tools.copy_range_operation") as mock_copy_range:
        mock_copy_range.return_value = {"status": "success", "message": "Range copied"}

        result = format_tools.copy_range(
            TEST_FILENAME,
            TEST_SHEET,
            source_start=TEST_RANGE_START,
            source_end=TEST_RANGE_END,
            target_start="C1",
        )

        assert result.status == "success"
        assert result.data is not None
        assert result.data.range == "A1:B2"
        assert result.data.target_start == "C1"


# Test for delete_range
def test_delete_range_success() -> None:
    """Test successful range deletion."""
    with patch("excel_mcp.tools.format_tools.delete_range_operation") as mock_delete:
        mock_delete.return_value = {"status": "success", "message": "Range deleted"}

        result = format_tools.delete_range(
            TEST_FILENAME, TEST_SHEET, TEST_RANGE_START, TEST_RANGE_END
        )

        assert result.status == "success"
        assert result.data is not None
        assert result.data.range == f"{TEST_RANGE_START}:{TEST_RANGE_END}"


# Test for validate_excel_range
def test_validate_excel_range_success() -> None:
    """Test successful range validation."""
    with patch("excel_mcp.tools.format_tools.validate_range_impl") as mock_validate:
        mock_validate.return_value = {
            "status": "success",
            "message": "Range is valid",
            "valid": True,
            "range": f"{TEST_RANGE_START}:{TEST_RANGE_END}",
            "data_range": "A1:B2",
            "extends_beyond_data": False,
            "data_dimensions": {"max_row": 2, "max_col": 2, "max_col_letter": "B"},
        }

        result = format_tools.validate_excel_range(
            TEST_FILENAME, TEST_SHEET, TEST_RANGE_START, TEST_RANGE_END
        )

        assert result.status == "success"
        assert result.data is not None
        assert result.data.valid is True
        assert result.data.data_dimensions.max_row == 2
