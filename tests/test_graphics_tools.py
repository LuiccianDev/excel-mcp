from pathlib import Path
from unittest.mock import patch

from excel_mcp.config import ConfigurationManager
from excel_mcp.exceptions.exception_tools import ChartError, PivotError, ValidationError
from excel_mcp.tools import graphics_tools


TEST_SHEET = "Sheet1"
TEST_DATA_RANGE = "A1:C10"
TEST_TARGET_CELL = "E5"


def test_create_chart_success(tmp_path) -> None:
    """Test successful chart creation."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = str(tmp_path / "test_workbook.xlsx")

    with patch("excel_mcp.tools.graphics_tools.create_chart_impl") as mock_create_chart:
        mock_create_chart.return_value = {
            "status": "success",
            "message": "Bar chart created successfully",
            "details": {
                "type": "bar",
                "location": TEST_TARGET_CELL,
                "data_range": TEST_DATA_RANGE,
            },
        }

        result = graphics_tools.create_chart(
            filename=test_file,
            sheet_name=TEST_SHEET,
            data_range=TEST_DATA_RANGE,
            chart_type="bar",
            target_cell=TEST_TARGET_CELL,
            title="Test Chart",
            x_axis="X Axis",
            y_axis="Y Axis",
        )

        assert result.status == "success"
        assert result.data is not None
        assert result.data.type == "bar"
        mock_create_chart.assert_called_once_with(
            filename=str(Path(test_file).resolve()),
            sheet_name=TEST_SHEET,
            data_range=TEST_DATA_RANGE,
            chart_type="bar",
            target_cell=TEST_TARGET_CELL,
            title="Test Chart",
            x_axis="X Axis",
            y_axis="Y Axis",
        )


def test_create_chart_validation_error(tmp_path) -> None:
    """Test chart creation with validation error."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = str(tmp_path / "test_workbook.xlsx")

    with patch("excel_mcp.tools.graphics_tools.create_chart_impl") as mock_create_chart:
        mock_create_chart.side_effect = ValidationError("Invalid chart type")

        result = graphics_tools.create_chart(
            filename=test_file,
            sheet_name=TEST_SHEET,
            data_range=TEST_DATA_RANGE,
            chart_type="invalid_type",
            target_cell=TEST_TARGET_CELL,
        )

        assert result.status == "error"
        assert "Invalid chart type" in (result.message or "")


def test_create_chart_chart_error(tmp_path) -> None:
    """Test chart creation with chart-specific error."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = str(tmp_path / "test_workbook.xlsx")

    with patch("excel_mcp.tools.graphics_tools.create_chart_impl") as mock_create_chart:
        mock_create_chart.side_effect = ChartError("Data range is empty")

        result = graphics_tools.create_chart(
            filename=test_file,
            sheet_name=TEST_SHEET,
            data_range="A1:A1",
            chart_type="bar",
            target_cell=TEST_TARGET_CELL,
        )

        assert result.status == "error"
        assert "Data range is empty" in (result.message or "")


def test_create_pivot_table_success(tmp_path) -> None:
    """Test successful pivot table creation."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = str(tmp_path / "test_workbook.xlsx")

    with patch(
        "excel_mcp.tools.graphics_tools.create_pivot_table_impl"
    ) as mock_create_pivot:
        mock_create_pivot.return_value = {
            "status": "success",
            "message": "Summary table created successfully",
            "details": {
                "source_range": TEST_DATA_RANGE,
                "pivot_sheet": "Sheet1_Pivot",
                "rows": ["Category"],
                "columns": ["Region"],
                "values": ["Sales"],
                "aggregation": "sum",
            },
        }

        result = graphics_tools.create_pivot_table(
            filename=test_file,
            sheet_name=TEST_SHEET,
            data_range=TEST_DATA_RANGE,
            rows=["Category"],
            values=["Sales"],
            columns=["Region"],
            agg_func="sum",
        )

        assert result.status == "success"
        assert result.data is not None
        assert result.data.pivot_sheet == "Sheet1_Pivot"
        mock_create_pivot.assert_called_once_with(
            filename=str(Path(test_file).resolve()),
            sheet_name=TEST_SHEET,
            data_range=TEST_DATA_RANGE,
            rows=["Category"],
            values=["Sales"],
            columns=["Region"],
            agg_func="sum",
        )


def test_create_pivot_table_validation_error(tmp_path) -> None:
    """Test pivot table creation with validation error."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = str(tmp_path / "test_workbook.xlsx")

    with patch(
        "excel_mcp.tools.graphics_tools.create_pivot_table_impl"
    ) as mock_create_pivot:
        mock_create_pivot.side_effect = ValidationError("Invalid data range")

        result = graphics_tools.create_pivot_table(
            filename=test_file,
            sheet_name=TEST_SHEET,
            data_range="invalid_range",
            rows=["Category"],
            values=["Sales"],
        )

        assert result.status == "error"
        assert "Invalid data range" in (result.message or "")


def test_create_pivot_table_pivot_error(tmp_path) -> None:
    """Test pivot table creation with pivot-specific error."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    test_file = str(tmp_path / "test_workbook.xlsx")

    with patch(
        "excel_mcp.tools.graphics_tools.create_pivot_table_impl"
    ) as mock_create_pivot:
        mock_create_pivot.side_effect = PivotError("No numeric data in specified range")

        result = graphics_tools.create_pivot_table(
            filename=test_file,
            sheet_name=TEST_SHEET,
            data_range=TEST_DATA_RANGE,
            rows=["Category"],
            values=["NonNumericColumn"],
        )

        assert result.status == "error"
        assert "No numeric data" in (result.message or "")
