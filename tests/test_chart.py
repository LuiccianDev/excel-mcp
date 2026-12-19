"""Persistence tests for excel_mcp.core.chart."""

from __future__ import annotations

from unittest.mock import patch

import openpyxl
import pytest
from openpyxl.chart import AreaChart, BarChart, LineChart, PieChart, ScatterChart

from excel_mcp.core.chart import create_chart_in_sheet


def _workbook_with_data(tmp_path):
    path = tmp_path / "chart.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Month", "Revenue"])
    ws.append(["Jan", 100])
    ws.append(["Feb", 150])
    ws.append(["Mar", 120])
    wb.save(path)
    return path


def test_bar_chart_is_persisted(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="bar",
        target_cell="D2",
        title="Revenue",
    )
    assert result["status"] == "success"

    wb = openpyxl.load_workbook(path)
    charts = wb["Data"]._charts
    assert len(charts) == 1
    assert isinstance(charts[0], BarChart)
    assert charts[0].title is not None


def test_line_chart_with_style_options(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="line",
        target_cell="D2",
        style={"show_legend": True, "legend_position": "b", "grid_lines": True},
    )
    assert result["status"] == "success"

    wb = openpyxl.load_workbook(path)
    chart = wb["Data"]._charts[0]
    assert isinstance(chart, LineChart)
    assert chart.legend.position == "b"


def test_scatter_chart_is_persisted(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="scatter",
        target_cell="D2",
    )
    assert result["status"] == "success"

    wb = openpyxl.load_workbook(path)
    assert isinstance(wb["Data"]._charts[0], ScatterChart)


def test_unsupported_chart_type_is_rejected(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="radar",
        target_cell="D2",
    )
    assert result["status"] == "error"
    assert "Unsupported chart type" in result["message"]


def test_missing_sheet_is_rejected(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Missing",
        data_range="A1:B4",
        chart_type="bar",
        target_cell="D2",
    )
    assert result["status"] == "error"
    assert "not found" in result["message"]


def test_invalid_data_range_is_rejected(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="not-a-range",
        chart_type="bar",
        target_cell="D2",
    )
    assert result["status"] == "error"


def test_pie_chart_with_data_labels_and_hidden_legend(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="pie",
        target_cell="D2",
        title="Revenue Share",
        style={"show_legend": False, "show_data_labels": True},
    )
    assert result["status"] == "success"

    wb = openpyxl.load_workbook(path)
    chart = wb["Data"]._charts[0]
    assert isinstance(chart, PieChart)
    assert chart.legend is None
    assert chart.dataLabels is not None
    assert chart.dataLabels.showVal is True
    wb.close()


def test_area_chart_with_data_labels_is_persisted(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="area",
        target_cell="D2",
        title="Revenue Trend",
        x_axis="Month",
        y_axis="Revenue",
        style={"show_data_labels": True, "legend_position": "t"},
    )
    assert result["status"] == "success"

    wb = openpyxl.load_workbook(path)
    chart = wb["Data"]._charts[0]
    assert isinstance(chart, AreaChart)
    assert chart.legend is not None
    assert chart.legend.position == "t"
    assert chart.dataLabels is not None
    assert chart.dataLabels.showVal is True
    wb.close()


@pytest.mark.parametrize(
    ("source_sheet", "data_range"),
    [
        ("Metrics", "Metrics!A1:B4"),
        ("Sales Data", "'Sales Data'!$A$1:$B$4"),
    ],
)
def test_cross_sheet_ranges_quoted_and_unquoted(tmp_path, source_sheet, data_range):
    path = tmp_path / "cross_sheet.xlsx"
    wb = openpyxl.Workbook()
    summary = wb.active
    assert summary is not None
    summary.title = "Summary"
    src = wb.create_sheet(source_sheet)
    src.append(["Month", "Revenue"])
    src.append(["Jan", 100])
    src.append(["Feb", 150])
    src.append(["Mar", 120])
    wb.save(path)
    wb.close()

    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Summary",
        data_range=data_range,
        chart_type="bar",
        target_cell="B2",
        title="Cross Sheet",
    )
    assert result["status"] == "success"

    wb_after = openpyxl.load_workbook(path)
    assert len(wb_after["Summary"]._charts) == 1
    assert len(wb_after[source_sheet]._charts) == 0
    wb_after.close()


def test_missing_referenced_sheet_in_data_range_is_rejected(tmp_path):
    path = _workbook_with_data(tmp_path)
    before_bytes = path.read_bytes()

    with patch("excel_mcp.core.chart.atomic_save") as mock_save:
        result = create_chart_in_sheet(
            filename=str(path),
            sheet_name="Data",
            data_range="GhostSheet!A1:B4",
            chart_type="bar",
            target_cell="D2",
        )

    assert result["status"] == "error"
    assert "GhostSheet" in result["message"]
    assert "not found" in result["message"]
    mock_save.assert_not_called()
    assert path.read_bytes() == before_bytes


@pytest.mark.parametrize("bad_range", ["A1:A3", "A1:C1", "A1:A1"])
def test_degenerate_ranges_rejected_without_modifying_workbook(tmp_path, bad_range):
    path = _workbook_with_data(tmp_path)
    before_bytes = path.read_bytes()

    with patch("excel_mcp.core.chart.atomic_save") as mock_save:
        result = create_chart_in_sheet(
            filename=str(path),
            sheet_name="Data",
            data_range=bad_range,
            chart_type="bar",
            target_cell="D2",
        )

    assert result["status"] == "error"
    assert "2 rows and 2 columns" in result["message"]
    mock_save.assert_not_called()
    assert path.read_bytes() == before_bytes


def test_single_cell_without_colon_rejected(tmp_path):
    path = _workbook_with_data(tmp_path)
    before_bytes = path.read_bytes()

    with patch("excel_mcp.core.chart.atomic_save") as mock_save:
        result = create_chart_in_sheet(
            filename=str(path),
            sheet_name="Data",
            data_range="A1",
            chart_type="bar",
            target_cell="D2",
        )

    assert result["status"] == "error"
    assert "start and end cells" in result["message"]
    mock_save.assert_not_called()
    assert path.read_bytes() == before_bytes


@pytest.mark.parametrize("bad_target", ["NOT_A_CELL", "", "A0", "XFE1", "A1:B2"])
def test_invalid_target_cell_rejected_before_save(tmp_path, bad_target):
    path = _workbook_with_data(tmp_path)
    before_bytes = path.read_bytes()

    with patch("excel_mcp.core.chart.atomic_save") as mock_save:
        result = create_chart_in_sheet(
            filename=str(path),
            sheet_name="Data",
            data_range="A1:B4",
            chart_type="bar",
            target_cell=bad_target,
        )

    assert result["status"] == "error"
    assert "Invalid target cell" in result["message"]
    mock_save.assert_not_called()
    assert path.read_bytes() == before_bytes


def test_invalid_legend_position_rejected_with_allowed_values(tmp_path):
    path = _workbook_with_data(tmp_path)
    before_bytes = path.read_bytes()

    with patch("excel_mcp.core.chart.atomic_save") as mock_save:
        result = create_chart_in_sheet(
            filename=str(path),
            sheet_name="Data",
            data_range="A1:B4",
            chart_type="bar",
            target_cell="D2",
            style={"legend_position": "invalid_pos"},
        )

    assert result["status"] == "error"
    assert "invalid_pos" in result["message"]
    for pos in ("r", "l", "t", "b", "tr"):
        assert pos in result["message"]
    mock_save.assert_not_called()
    assert path.read_bytes() == before_bytes
