"""Persistence tests for excel_mcp.core.chart."""

from __future__ import annotations

import zipfile

import openpyxl
from openpyxl.chart import AreaChart
from openpyxl.chart import BarChart, LineChart, PieChart, ScatterChart
from openpyxl.xml.functions import fromstring as xml_fromstring
import pytest

from excel_mcp.core.chart import configure_ooxml_chart, create_chart_in_sheet

CHART_NS = {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}


def _read_chart_xml(path, chart_part: str = "xl/charts/chart1.xml"):
    with zipfile.ZipFile(path) as zf:
        return xml_fromstring(zf.read(chart_part))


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


def _workbook_with_numeric_xy(tmp_path):
    path = tmp_path / "scatter.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["X", "SeriesA", "SeriesB"])
    ws.append([1, 10, 20])
    ws.append([2, 15, 25])
    ws.append([3, 12, 30])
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


def test_scatter_chart_emits_scatter_style_visible_markers_and_series_titles(tmp_path):
    path = _workbook_with_numeric_xy(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:C4",
        chart_type="scatter",
        target_cell="E2",
        title="XY Trends",
        x_axis="Input X",
        y_axis="Output Y",
    )
    assert result["status"] == "success"

    root = _read_chart_xml(path)
    scatter_style = root.find(".//c:scatterChart/c:scatterStyle", CHART_NS)
    assert scatter_style is not None
    assert scatter_style.attrib.get("val") == "marker"

    series_nodes = root.findall(".//c:scatterChart/c:ser", CHART_NS)
    assert len(series_nodes) == 2
    for expected_col, ser in zip(("B1", "C1"), series_nodes, strict=True):
        tx_formula = ser.find("./c:tx/c:strRef/c:f", CHART_NS)
        assert tx_formula is not None
        assert tx_formula.text is not None
        assert tx_formula.text.endswith(expected_col)

        marker_symbol = ser.find("./c:marker/c:symbol", CHART_NS)
        assert marker_symbol is not None
        assert marker_symbol.attrib.get("val") not in (None, "", "none")


@pytest.mark.parametrize("chart_type", ["bar", "line", "area", "scatter"])
def test_cartesian_charts_emit_bottom_x_and_left_y_axes(tmp_path, chart_type: str):
    path = (
        _workbook_with_numeric_xy(tmp_path)
        if chart_type == "scatter"
        else _workbook_with_data(tmp_path)
    )
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type=chart_type,
        target_cell="E2",
    )
    assert result["status"] == "success"

    root = _read_chart_xml(path)
    plot_area = root.find(".//c:plotArea", CHART_NS)
    assert plot_area is not None

    axes = [
        child
        for child in plot_area
        if child.tag.endswith(("catAx", "valAx", "dateAx", "serAx"))
    ]
    assert len(axes) == 2

    ax_positions = []
    for axis in axes:
        ax_pos = axis.find("./c:axPos", CHART_NS)
        delete_el = axis.find("./c:delete", CHART_NS)
        tick_lbl = axis.find("./c:tickLblPos", CHART_NS)
        assert ax_pos is not None
        assert delete_el is not None and delete_el.attrib.get("val") == "0"
        assert tick_lbl is not None and tick_lbl.attrib.get("val") == "nextTo"
        ax_positions.append(ax_pos.attrib.get("val"))

    assert ax_positions == ["b", "l"]


def test_pie_chart_omits_cartesian_axes(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="pie",
        target_cell="D2",
        title="Revenue Share",
    )
    assert result["status"] == "success"

    wb = openpyxl.load_workbook(path)
    assert isinstance(wb["Data"]._charts[0], PieChart)
    wb.close()

    root = _read_chart_xml(path)
    assert root.find(".//c:pieChart", CHART_NS) is not None
    assert root.findall(".//c:axPos", CHART_NS) == []


def test_empty_titles_do_not_emit_empty_title_tags(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="bar",
        target_cell="D2",
        title="   ",
        x_axis="",
        y_axis="  ",
    )
    assert result["status"] == "success"

    root = _read_chart_xml(path)
    assert root.findall(".//c:title", CHART_NS) == []


@pytest.mark.parametrize("bad_range", ["A1:A3", "A1:B1", "A1:A1"])
def test_degenerate_ranges_return_error_and_leave_workbook_unchanged(
    tmp_path, bad_range: str
):
    path = _workbook_with_data(tmp_path)
    before_bytes = path.read_bytes()

    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range=bad_range,
        chart_type="bar",
        target_cell="D2",
    )
    assert result["status"] == "error"
    assert "at least 2 row(s) and 2 columns" in result["message"]
    assert path.read_bytes() == before_bytes


def test_style_id_is_applied_and_out_of_range_is_rejected(tmp_path):
    configured = configure_ooxml_chart("bar", style={"style_id": 12})
    assert configured.style == 12

    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="bar",
        target_cell="D2",
        style={"style_id": 12},
    )
    assert result["status"] == "success"

    root = _read_chart_xml(path)
    style_el = root.find("./c:style", CHART_NS)
    assert style_el is not None
    assert style_el.attrib.get("val") == "12"

    before_bytes = path.read_bytes()
    for bad_style_id in (0, 49, -1, True, "12"):
        bad_res = create_chart_in_sheet(
            filename=str(path),
            sheet_name="Data",
            data_range="A1:B4",
            chart_type="bar",
            target_cell="D18",
            style={"style_id": bad_style_id},
        )
        assert bad_res["status"] == "error"
        assert "style_id" in bad_res["message"]
    assert path.read_bytes() == before_bytes


def test_area_chart_with_legend_position_is_persisted(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="area",
        target_cell="D2",
        title="Revenue Trend",
        style={"show_legend": True, "legend_position": "b", "show_data_labels": True},
    )
    assert result["status"] == "success"

    wb = openpyxl.load_workbook(path)
    charts = wb["Data"]._charts
    assert len(charts) == 1
    assert isinstance(charts[0], AreaChart)
    assert charts[0].legend.position == "b"


def test_unsupported_style_keys_are_rejected(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="bar",
        target_cell="D2",
        style={"bogus": True},
    )
    assert result["status"] == "error"
    assert "bogus" in result["message"]
    assert "legend_position" in result["message"]

    wb = openpyxl.load_workbook(path)
    assert len(wb["Data"]._charts) == 0
