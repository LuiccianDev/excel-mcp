from unittest.mock import patch

from openpyxl import Workbook

from excel_mcp.config import ConfigurationManager
from excel_mcp.core.builder import build_single_pass_workbook
from excel_mcp.exceptions.exception_tools import ValidationError
from excel_mcp.tools import compound_tools, content_tools


TEST_SHEET = "Sheet1"
TEST_DATA = [["Name", "Age"], ["Alice", 30], ["Bob", 25]]


def test_read_data_from_excel_success(tmp_path) -> None:
    """Test successful compact row-indexed read operation from Excel."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = tmp_path / "test_file.xlsx"

    with patch(
        "excel_mcp.tools.content_tools.read_excel_range_structured"
    ) as mock_read:
        mock_read.return_value = {
            "rows": [
                {"row": 1, "values": ["Name", "Age"]},
                {"row": 2, "values": ["Alice", 30]},
            ],
            "range": "A1:B2",
            "start_col": "A",
            "row_count": 2,
            "empty": False,
        }

        result = content_tools.read_data_from_excel(str(test_file), TEST_SHEET)

    assert result["status"] == "success"
    assert result["rows"] == [
        {"row": 1, "values": ["Name", "Age"]},
        {"row": 2, "values": ["Alice", 30]},
    ]
    assert result["range"] == "A1:B2"
    assert result["start_col"] == "A"
    assert result["row_count"] == 2
    assert result["empty"] is False
    mock_read.assert_called_once()


def test_read_data_from_excel_empty_range_returns_success(tmp_path) -> None:
    """Valid in-bounds empty range must return status='success' with empty=True."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = tmp_path / "test_file.xlsx"

    with patch(
        "excel_mcp.tools.content_tools.read_excel_range_structured"
    ) as mock_read:
        mock_read.return_value = {
            "rows": [],
            "range": "E2:O10",
            "start_col": "E",
            "row_count": 0,
            "empty": True,
        }

        result = content_tools.read_data_from_excel(
            str(test_file), TEST_SHEET, start_cell="E2", end_cell="O10"
        )

    assert result["status"] == "success"
    assert result["rows"] == []
    assert result["row_count"] == 0
    assert result["empty"] is True
    assert result["range"] == "E2:O10"
    assert result["start_col"] == "E"
    assert "No populated cells" in result["message"]


def test_read_data_from_excel_error(tmp_path) -> None:
    """Test error handling during read operation."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = tmp_path / "test_file.xlsx"

    with patch(
        "excel_mcp.tools.content_tools.read_excel_range_structured"
    ) as mock_read:
        mock_read.side_effect = Exception("Read error")

        result = content_tools.read_data_from_excel(str(test_file), TEST_SHEET)

    assert result["status"] == "error"
    assert "Read error" in result["message"]


def test_read_data_from_excel_integration_banner_formulas_and_empty_range(
    tmp_path,
) -> None:
    """End-to-end test covering banner indices, formulas, empty ranges, errors, and compound dispatch."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    report_path = tmp_path / "report.xlsx"
    build_single_pass_workbook(
        filename=str(report_path),
        sheets=[
            {
                "name": "Summary",
                "title": "Q1 Revenue Report",
                "headers": ["Region", "Units", "Revenue"],
                "rows": [
                    ["North", 10, 1000],
                    ["South", 20, 2500],
                    ["West", 15, 1800],
                ],
                "auto_totals": True,
            }
        ],
    )

    res = content_tools.read_data_from_excel(
        str(report_path), "Summary", include_formulas=True
    )
    assert res["status"] == "success"
    assert [r["row"] for r in res["rows"]] == [1, 3, 4, 5, 6, 7]
    assert res["rows"][0] == {"row": 1, "values": ["Q1 Revenue Report"]}
    assert res["rows"][-1]["row"] == 7
    assert res["rows"][-1]["values"][0] == "Total"
    assert res["rows"][-1]["values"][1] == "=SUM(B4:B6)"
    assert res["rows"][-1]["values"][2] == "=SUM(C4:C6)"
    assert res["start_col"] == "A"
    assert res["row_count"] == 6
    assert res["empty"] is False

    # Compound excel_data(action="read") forwards include_formulas and include_empty_rows
    compound_res = compound_tools.excel_data(
        action="read",
        filename=str(report_path),
        params={
            "sheet_name": "Summary",
            "include_formulas": True,
            "include_empty_rows": True,
        },
    )
    assert compound_res["status"] == "success"
    assert [r["row"] for r in compound_res["rows"]] == [1, 2, 3, 4, 5, 6, 7]
    assert compound_res["rows"][1] == {"row": 2, "values": []}

    # Empty valid subrange E2:O10 on sparse sheet returns status='success'
    sparse_path = tmp_path / "sparse.xlsx"
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sparse"
    ws["A1"] = "ID"
    ws["P1"] = "Far note"
    for r in range(2, 12):
        ws.cell(row=r, column=1, value=r - 1)
    wb.save(sparse_path)
    wb.close()

    empty_res = content_tools.read_data_from_excel(
        str(sparse_path), "Sparse", start_cell="E2", end_cell="O10"
    )
    assert empty_res["status"] == "success"
    assert empty_res["rows"] == []
    assert empty_res["row_count"] == 0
    assert empty_res["empty"] is True
    assert empty_res["range"] == "E2:O10"
    assert empty_res["start_col"] == "E"

    # Error cases still return status='error'
    missing_file = content_tools.read_data_from_excel(
        str(tmp_path / "missing.xlsx"), "Summary"
    )
    assert missing_file["status"] == "error"

    missing_sheet = content_tools.read_data_from_excel(str(report_path), "NoSuchSheet")
    assert missing_sheet["status"] == "error"

    oob_cell = content_tools.read_data_from_excel(
        str(report_path), "Summary", start_cell="Z100"
    )
    assert oob_cell["status"] == "error"


def test_write_data_to_excel_success(tmp_path) -> None:
    """Test successful write operation to Excel."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = tmp_path / "test_file.xlsx"

    with patch("excel_mcp.tools.content_tools.write_data") as mock_write:
        mock_write.return_value = {
            "status": "success",
            "message": "Data written successfully",
        }

        result = content_tools.write_data_to_excel(
            str(test_file), TEST_SHEET, TEST_DATA
        )

        assert result["status"] == "success"
        assert "successfully" in result["message"]
        args, _ = mock_write.call_args
        assert str(args[0]).endswith("test_file.xlsx")
        assert args[1] == TEST_SHEET
        assert args[2] == TEST_DATA


def test_write_data_to_excel_validation_error(tmp_path) -> None:
    """Test validation error during write operation."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = tmp_path / "test_file.xlsx"

    with patch("excel_mcp.tools.content_tools.write_data") as mock_write:
        mock_write.side_effect = ValidationError("Invalid data")

        result = content_tools.write_data_to_excel(
            str(test_file), TEST_SHEET, TEST_DATA
        )

        assert result["status"] == "error"
        assert result["error_type"] == "ValidationError"
        assert "Invalid data" in result["message"]


def test_write_data_to_excel_general_error(tmp_path) -> None:
    """Test general error during write operation."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = tmp_path / "test_file.xlsx"

    with patch("excel_mcp.tools.content_tools.write_data") as mock_write:
        mock_write.side_effect = Exception("Write error")

        result = content_tools.write_data_to_excel(
            str(test_file), TEST_SHEET, TEST_DATA
        )

        assert result["status"] == "error"
        assert "Write error" in result["message"]
