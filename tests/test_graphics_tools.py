from pathlib import Path
from unittest.mock import patch
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
import pytest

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


def _create_sample_workbook(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    ws.append(["Month", "Revenue", "Cost"])
    ws.append(["Jan", 100, 60])
    ws.append(["Feb", 150, 80])
    ws.append(["Mar", 120, 70])
    wb.save(path)
    wb.close()


def _extract_chart_formula_refs(xlsx_path: Path) -> list[str]:
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        chart_xml = zf.read("xl/charts/chart1.xml")
    root = ET.fromstring(chart_xml)  # noqa: S314
    return [
        elem.text
        for elem in root.iter()
        if elem.tag.endswith("}f") and elem.text is not None
    ]


def test_create_chart_end_to_end_writes_valid_ooxml_formula_refs(
    tmp_path: Path,
) -> None:
    """Unmocked MCP create_chart call writes valid <f> references in chart1.xml."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    workbook_path = tmp_path / "e2e_chart.xlsx"
    _create_sample_workbook(workbook_path)

    result = graphics_tools.create_chart(
        filename=str(workbook_path),
        sheet_name="Data",
        data_range="A1:C4",
        chart_type="bar",
        target_cell="E2",
        title="Revenue vs Cost",
        x_axis="Month",
        y_axis="USD",
        style={"show_legend": True, "legend_position": "b", "show_data_labels": True},
    )

    assert result["status"] == "success"
    refs = _extract_chart_formula_refs(workbook_path)
    assert refs, "Expected non-empty <f> formula references in xl/charts/chart1.xml"
    assert "'Data'!B1" in refs
    assert "'Data'!$B$2:$B$4" in refs
    assert "'Data'!C1" in refs
    assert "'Data'!$C$2:$C$4" in refs
    assert "'Data'!$A$2:$A$4" in refs


@pytest.mark.parametrize("bad_range", ["A1:A3", "A1:C1", "A1:A1"])
def test_create_chart_end_to_end_rejects_degenerate_ranges(
    tmp_path: Path, bad_range: str
) -> None:
    """Unmocked MCP create_chart rejects 1D/single-cell ranges without writing chart XML."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    workbook_path = tmp_path / f"degenerate_{bad_range.replace(':', '_')}.xlsx"
    _create_sample_workbook(workbook_path)
    before_bytes = workbook_path.read_bytes()

    result = graphics_tools.create_chart(
        filename=str(workbook_path),
        sheet_name="Data",
        data_range=bad_range,
        chart_type="bar",
        target_cell="E2",
    )

    assert result["status"] == "error"
    assert "2 rows and 2 columns" in result["message"]
    assert workbook_path.read_bytes() == before_bytes
    with zipfile.ZipFile(workbook_path, "r") as zf:
        assert "xl/charts/chart1.xml" not in zf.namelist()


def test_create_chart_end_to_end_rejects_invalid_target_and_legend(
    tmp_path: Path,
) -> None:
    """Unmocked MCP create_chart returns structured errors on invalid anchor or legend."""
    manager = ConfigurationManager()
    manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

    workbook_path = tmp_path / "invalid_inputs.xlsx"
    _create_sample_workbook(workbook_path)
    before_bytes = workbook_path.read_bytes()

    bad_target_res = graphics_tools.create_chart(
        filename=str(workbook_path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="bar",
        target_cell="NOT_A_CELL",
    )
    assert bad_target_res["status"] == "error"
    assert "Invalid target cell" in bad_target_res["message"]
    assert workbook_path.read_bytes() == before_bytes

    bad_legend_res = graphics_tools.create_chart(
        filename=str(workbook_path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="bar",
        target_cell="E2",
        style={"legend_position": "invalid_pos"},
    )
    assert bad_legend_res["status"] == "error"
    assert "invalid_pos" in bad_legend_res["message"]
    assert workbook_path.read_bytes() == before_bytes
