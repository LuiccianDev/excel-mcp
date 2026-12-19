import asyncio
from pathlib import Path
from unittest.mock import patch

import openpyxl
from openpyxl.chart import AreaChart

from excel_mcp.config import ConfigurationManager
from excel_mcp.exceptions.exception_tools import ChartError, PivotError, ValidationError
from excel_mcp.server import create_server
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
            "chart_type": "bar",
            "location": f"{TEST_SHEET}!{TEST_TARGET_CELL}",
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

        assert result["status"] == "success"
        assert result["chart_type"] == "bar"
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

        assert result["status"] == "error"
        assert "Invalid chart type" in result["message"]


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

        assert result["status"] == "error"
        assert "Data range is empty" in result["message"]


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
            "pivot_range": f"{TEST_SHEET}!A1:D10",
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

        assert result["status"] == "success"
        assert "pivot_range" in result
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

        assert result["status"] == "error"
        assert "Invalid data range" in result["message"]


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

        assert result["status"] == "error"
        assert "No numeric data" in result["message"]


def test_create_chart_area_and_unsupported_style_end_to_end(tmp_path) -> None:
    """Test create_chart supports area + legend_position and rejects unknown style keys."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    wb_path = tmp_path / "charts.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = TEST_SHEET
    ws.append(["Month", "Sales"])
    ws.append(["Jan", 10])
    ws.append(["Feb", 20])
    wb.save(wb_path)

    bad_res = graphics_tools.create_chart(
        filename=str(wb_path),
        sheet_name=TEST_SHEET,
        data_range="A1:B3",
        chart_type="area",
        target_cell="D2",
        style={"style_id": 10},
    )
    assert bad_res["status"] == "error"
    assert "style_id" in bad_res["message"]

    ok_res = graphics_tools.create_chart(
        filename=str(wb_path),
        sheet_name=TEST_SHEET,
        data_range="A1:B3",
        chart_type="area",
        target_cell="D2",
        style={"show_legend": True, "legend_position": "b"},
    )
    assert ok_res["status"] == "success"

    loaded = openpyxl.load_workbook(wb_path)
    charts = loaded[TEST_SHEET]._charts
    assert len(charts) == 1
    assert isinstance(charts[0], AreaChart)
    assert charts[0].legend.position == "b"


def test_full_server_schema_exposes_literal_enums_and_synced_chart_contract() -> None:
    """Verify FastMCP emits JSON Schema enum constraints for all five closed-set parameters."""
    mcp = create_server(mode="full")
    tools = {tool.name: tool for tool in asyncio.run(mcp.list_tools())}

    def _extract_enum(prop: dict[str, object]) -> list[object]:
        if "enum" in prop and isinstance(prop["enum"], list):
            return prop["enum"]
        any_of = prop.get("anyOf")
        if isinstance(any_of, list):
            for variant in any_of:
                if isinstance(variant, dict) and isinstance(variant.get("enum"), list):
                    return variant["enum"]
        raise AssertionError(f"Expected enum in schema property: {prop}")

    expected_enums = {
        ("excel_build_workbook", "preset"): [
            "corporate",
            "financial",
            "modern",
            "compact",
        ],
        ("excel_create_chart", "chart_type"): [
            "line",
            "bar",
            "pie",
            "scatter",
            "area",
        ],
        ("excel_create_pivot_table", "agg_func"): [
            "sum",
            "average",
            "count",
            "min",
            "max",
        ],
        ("excel_format_range", "alignment"): ["left", "center", "right"],
        ("excel_delete_range", "shift_direction"): ["up", "left"],
    }

    for (tool_name, param_name), expected_values in expected_enums.items():
        schema_prop = tools[tool_name].parameters["properties"][param_name]
        assert _extract_enum(schema_prop) == expected_values

    chart_props = tools["excel_create_chart"].parameters["properties"]
    chart_type_desc = chart_props["chart_type"].get("description", "")
    style_desc = chart_props["style"].get("description", "")
    assert "area" in chart_type_desc
    assert "legend_position" in style_desc
    assert "show_legend" in style_desc
    assert "show_data_labels" in style_desc
    assert "grid_lines" in style_desc
    assert "style_id" not in style_desc
