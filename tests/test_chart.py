"""Persistence tests for excel_mcp.core.chart."""

from __future__ import annotations

import openpyxl
from openpyxl.chart import AreaChart, BarChart, LineChart, PieChart, ScatterChart

from excel_mcp.core.chart import create_chart_in_sheet
from ooxml_helpers import OOXML_NS, OoxmlPackage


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

    pkg = OoxmlPackage(path)
    pkg.assert_well_formed()
    chart_xml = pkg.chart_xml(0)
    bar_el = chart_xml.find(".//c:plotArea/c:barChart", OOXML_NS)
    assert bar_el is not None
    assert chart_xml.find(".//c:plotArea/c:catAx", OOXML_NS) is not None
    assert chart_xml.find(".//c:plotArea/c:valAx", OOXML_NS) is not None
    formulas = [f.text for f in bar_el.findall(".//c:f", OOXML_NS)]
    assert any("$B$2:$B$4" in (f or "") for f in formulas)
    assert any("$A$2:$A$4" in (f or "") for f in formulas)
    title_runs = [t.text for t in chart_xml.findall(".//c:title//a:t", OOXML_NS)]
    assert "Revenue" in title_runs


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

    pkg = OoxmlPackage(path)
    pkg.assert_well_formed()
    chart_xml = pkg.chart_xml(0)
    assert chart_xml.find(".//c:plotArea/c:lineChart", OOXML_NS) is not None
    legend_pos = chart_xml.find(".//c:legend/c:legendPos", OOXML_NS)
    assert legend_pos is not None
    assert legend_pos.attrib.get("val") == "b"
    assert (
        chart_xml.find(".//c:plotArea/c:catAx/c:majorGridlines", OOXML_NS) is not None
    )
    assert (
        chart_xml.find(".//c:plotArea/c:valAx/c:majorGridlines", OOXML_NS) is not None
    )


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

    pkg = OoxmlPackage(path)
    pkg.assert_well_formed()
    chart_xml = pkg.chart_xml(0)
    scatter_el = chart_xml.find(".//c:plotArea/c:scatterChart", OOXML_NS)
    assert scatter_el is not None
    assert scatter_el.find(".//c:ser/c:xVal//c:f", OOXML_NS) is not None
    assert scatter_el.find(".//c:ser/c:yVal//c:f", OOXML_NS) is not None
    val_axes = chart_xml.findall(".//c:plotArea/c:valAx", OOXML_NS)
    assert len(val_axes) == 2
    scatter_axis_ids = {
        el.attrib.get("val") for el in scatter_el.findall("c:axId", OOXML_NS)
    }
    declared_axis_ids = {
        el.find("c:axId", OOXML_NS).attrib.get("val")
        for el in val_axes
        if el.find("c:axId", OOXML_NS) is not None
    }
    assert len(scatter_axis_ids) == 2
    assert scatter_axis_ids == declared_axis_ids


def test_pie_chart_and_data_labels_xml(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="pie",
        target_cell="D2",
        title="Revenue Share",
        style={"show_data_labels": True, "show_legend": True, "legend_position": "r"},
    )
    assert result["status"] == "success"

    wb = openpyxl.load_workbook(path)
    assert isinstance(wb["Data"]._charts[0], PieChart)

    pkg = OoxmlPackage(path)
    pkg.assert_well_formed()
    chart_xml = pkg.chart_xml(0)
    pie_el = chart_xml.find(".//c:plotArea/c:pieChart", OOXML_NS)
    assert pie_el is not None
    assert chart_xml.find(".//c:plotArea/c:catAx", OOXML_NS) is None
    assert chart_xml.find(".//c:plotArea/c:valAx", OOXML_NS) is None
    assert pie_el.find(".//c:ser/c:cat//c:f", OOXML_NS) is not None
    assert pie_el.find(".//c:ser/c:val//c:f", OOXML_NS) is not None
    show_val = pie_el.find(".//c:dLbls/c:showVal", OOXML_NS)
    assert show_val is not None
    assert show_val.attrib.get("val") == "1"


def test_area_chart_xml_is_persisted(tmp_path):
    path = _workbook_with_data(tmp_path)
    result = create_chart_in_sheet(
        filename=str(path),
        sheet_name="Data",
        data_range="A1:B4",
        chart_type="area",
        target_cell="D2",
        title="Revenue Trend",
        style={"show_data_labels": True},
    )
    assert result["status"] == "success"

    wb = openpyxl.load_workbook(path)
    assert isinstance(wb["Data"]._charts[0], AreaChart)

    pkg = OoxmlPackage(path)
    pkg.assert_well_formed()
    chart_xml = pkg.chart_xml(0)
    area_el = chart_xml.find(".//c:plotArea/c:areaChart", OOXML_NS)
    assert area_el is not None
    assert chart_xml.find(".//c:plotArea/c:catAx", OOXML_NS) is not None
    assert chart_xml.find(".//c:plotArea/c:valAx", OOXML_NS) is not None
    show_val = area_el.find(".//c:dLbls/c:showVal", OOXML_NS)
    assert show_val is not None
    assert show_val.attrib.get("val") == "1"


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
