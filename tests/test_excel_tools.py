from pathlib import Path
from unittest.mock import patch

from excel_mcp.config import ConfigurationManager
from excel_mcp.exceptions.exception_tools import ValidationError, WorkbookError
from excel_mcp.tools import excel_tools


TEST_SHEET = "TestSheet"


def test_create_excel_workbook_success(tmp_path) -> None:
    """Test successful workbook creation."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_filename = str(tmp_path / "test_file.xlsx")

    with patch("excel_mcp.tools.excel_tools.create_workbook") as mock_create:
        mock_create.return_value = {"status": "success", "message": "created workbook"}

        result = excel_tools.create_excel_workbook(test_filename)

        assert "created workbook" in result["message"]
        mock_create.assert_called_once()


def test_create_excel_workbook_workbook_error(tmp_path) -> None:
    """Test workbook creation with WorkbookError."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_filename = str(tmp_path / "test_file.xlsx")

    with patch("excel_mcp.tools.excel_tools.create_workbook") as mock_create:
        mock_create.side_effect = WorkbookError("Permission denied")

        result = excel_tools.create_excel_workbook(test_filename)

    assert result["status"] == "error"


def test_create_excel_workbook_rejects_relative_traversal(
    tmp_path, monkeypatch
) -> None:
    allowed = tmp_path / "allowed"
    allowed.mkdir()
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(allowed))
    monkeypatch.delenv("DIRECTORY", raising=False)

    result = excel_tools.create_excel_workbook("../escape.xlsx")

    assert result["status"] == "error"
    assert not (tmp_path / "escape.xlsx").exists()


def test_create_excel_worksheet_success(tmp_path) -> None:
    """Test successful worksheet creation."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = str(tmp_path / "test_file.xlsx")

    with patch("excel_mcp.tools.excel_tools.create_sheet") as mock_create_sheet:
        mock_create_sheet.return_value = {
            "status": "success",
            "sheet_name": "TestSheet",
        }

        result = excel_tools.create_excel_worksheet(test_file, TEST_SHEET)

        assert "sheet_name" in result
        mock_create_sheet.assert_called_once_with(
            str(Path(test_file).resolve()), TEST_SHEET
        )


def test_create_excel_worksheet_validation_error(tmp_path) -> None:
    """Test worksheet creation with ValidationError."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = str(tmp_path / "test_file.xlsx")

    with patch("excel_mcp.tools.excel_tools.create_sheet") as mock_create_sheet:
        mock_create_sheet.side_effect = ValidationError("Invalid sheet name")

        result = excel_tools.create_excel_worksheet(test_file, "Invalid/Sheet")

        assert result["status"] == "error"
        assert "Invalid sheet name" in result["message"]


def test_list_excel_documents_success() -> None:
    """Test successful listing of Excel documents."""
    test_listing = {
        "count": 2,
        "directories": [
            {
                "directory": "/tmp/docs",
                "files": [
                    {"name": "test1.xlsx", "size": 1024, "modified": 1700000000},
                    {"name": "test2.xlsx", "size": 2048, "modified": 1700000001},
                ],
            }
        ],
    }

    with patch(
        "excel_mcp.tools.excel_tools.list_excel_files_in_directory"
    ) as mock_list:
        mock_list.return_value = test_listing

        result = excel_tools.list_excel_documents()

        assert result["status"] == "success"
        assert result["data"]["count"] == 2
        assert len(result["data"]["directories"][0]["files"]) == 2


def test_list_excel_documents_error() -> None:
    """Test error handling when listing documents."""
    with patch(
        "excel_mcp.tools.excel_tools.list_excel_files_in_directory"
    ) as mock_list:
        mock_list.side_effect = Exception("Access denied")

        result = excel_tools.list_excel_documents()

        assert result["status"] == "error"
