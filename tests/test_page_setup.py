"""Tests for excel_configure_page_setup."""

from __future__ import annotations

import zipfile
from pathlib import Path

import openpyxl
import pytest
from openpyxl.xml.functions import fromstring

from excel_mcp.tools.page_tools import configure_page_setup

SHEET_NS = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def _read_page_setup_xml_attrs(
    workbook_path: Path, sheet_xml: str = "xl/worksheets/sheet1.xml"
) -> dict[str, str]:
    with zipfile.ZipFile(workbook_path) as zf:
        root = fromstring(zf.read(sheet_xml))
    page_setup = root.find("main:pageSetup", SHEET_NS)
    assert page_setup is not None
    return dict(page_setup.attrib)


@pytest.fixture(autouse=True)
def allow_tmp_path(monkeypatch, tmp_path):
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    monkeypatch.delenv("DIRECTORY", raising=False)


@pytest.fixture
def workbook_path(tmp_path):
    path = tmp_path / "print.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Report"
    ws["A1"] = "Quarterly"
    wb.save(path)
    return path


def test_landscape_and_fit_to_width_persist(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        orientation="landscape",
        fit_to_width=1,
        sheet_name="Report",
    )
    assert result["status"] == "success"
    assert result["data"]["fit_to_page"] is True
    assert result["data"]["fit_to_width"] == 1
    assert result["data"]["fit_to_height"] == 0

    ws = openpyxl.load_workbook(workbook_path)["Report"]
    assert ws.page_setup.orientation == "landscape"
    assert ws.sheet_properties.pageSetUpPr.fitToPage is True
    assert ws.page_setup.fitToWidth == 1
    assert ws.page_setup.fitToHeight == 0

    xml_attrs = _read_page_setup_xml_attrs(workbook_path)
    assert xml_attrs["fitToWidth"] == "1"
    assert xml_attrs["fitToHeight"] == "0"


def test_fit_to_height_only_sets_fit_to_width_zero(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        fit_to_width=None,
        fit_to_height=1,
        sheet_name="Report",
    )
    assert result["status"] == "success"
    assert result["data"]["fit_to_page"] is True
    assert result["data"]["fit_to_width"] == 0
    assert result["data"]["fit_to_height"] == 1

    ws = openpyxl.load_workbook(workbook_path)["Report"]
    assert ws.sheet_properties.pageSetUpPr.fitToPage is True
    assert ws.page_setup.fitToWidth == 0
    assert ws.page_setup.fitToHeight == 1

    xml_attrs = _read_page_setup_xml_attrs(workbook_path)
    assert xml_attrs["fitToWidth"] == "0"
    assert xml_attrs["fitToHeight"] == "1"


def test_both_fit_dimensions_none_omits_fit_attributes(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        fit_to_width=None,
        fit_to_height=None,
        sheet_name="Report",
    )
    assert result["status"] == "success"
    assert result["data"]["fit_to_page"] is False
    assert result["data"]["fit_to_width"] is None
    assert result["data"]["fit_to_height"] is None

    ws = openpyxl.load_workbook(workbook_path)["Report"]
    assert not ws.sheet_properties.pageSetUpPr.fitToPage
    assert ws.page_setup.fitToWidth is None
    assert ws.page_setup.fitToHeight is None

    xml_attrs = _read_page_setup_xml_attrs(workbook_path)
    assert "fitToWidth" not in xml_attrs
    assert "fitToHeight" not in xml_attrs


def test_explicit_zero_fit_dimensions_persist(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        fit_to_width=0,
        fit_to_height=0,
        sheet_name="Report",
    )
    assert result["status"] == "success"
    assert result["data"]["fit_to_page"] is True
    assert result["data"]["fit_to_width"] == 0
    assert result["data"]["fit_to_height"] == 0

    ws = openpyxl.load_workbook(workbook_path)["Report"]
    assert ws.sheet_properties.pageSetUpPr.fitToPage is True
    assert ws.page_setup.fitToWidth == 0
    assert ws.page_setup.fitToHeight == 0

    xml_attrs = _read_page_setup_xml_attrs(workbook_path)
    assert xml_attrs["fitToWidth"] == "0"
    assert xml_attrs["fitToHeight"] == "0"


def test_explicit_positive_fit_dimensions_persist(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        fit_to_width=2,
        fit_to_height=3,
        sheet_name="Report",
    )
    assert result["status"] == "success"
    assert result["data"]["fit_to_page"] is True
    assert result["data"]["fit_to_width"] == 2
    assert result["data"]["fit_to_height"] == 3

    ws = openpyxl.load_workbook(workbook_path)["Report"]
    assert ws.page_setup.fitToWidth == 2
    assert ws.page_setup.fitToHeight == 3

    xml_attrs = _read_page_setup_xml_attrs(workbook_path)
    assert xml_attrs["fitToWidth"] == "2"
    assert xml_attrs["fitToHeight"] == "3"


@pytest.mark.parametrize(
    ("fit_to_width", "fit_to_height", "expected_field"),
    [
        (-1, None, "fit_to_width"),
        (1, -2, "fit_to_height"),
        (-1, -1, "fit_to_width"),
    ],
)
def test_negative_fit_dimensions_are_rejected(
    workbook_path, fit_to_width, fit_to_height, expected_field
):
    result = configure_page_setup(
        filename=str(workbook_path),
        fit_to_width=fit_to_width,
        fit_to_height=fit_to_height,
        sheet_name="Report",
    )
    assert result["status"] == "error"
    assert expected_field in result["message"]


def test_paper_size_maps_to_openpyxl_constant(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        paper_size="A3",
        sheet_name="Report",
    )
    assert result["status"] == "success"
    assert (
        str(openpyxl.load_workbook(workbook_path)["Report"].page_setup.paperSize) == "8"
    )


def test_print_area_persists(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        print_area="A1:H50",
        sheet_name="Report",
    )
    assert result["status"] == "success"

    ws = openpyxl.load_workbook(workbook_path)["Report"]
    assert "$A$1:$H$50" in str(ws.print_area)


def test_header_and_footer_persist(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        header="Quarterly Report",
        footer="Confidential",
        sheet_name="Report",
    )
    assert result["status"] == "success"

    ws = openpyxl.load_workbook(workbook_path)["Report"]
    assert ws.oddHeader.center.text == "Quarterly Report"
    assert ws.oddFooter.center.text == "Confidential"


def test_center_horizontally_persists(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        center_horizontally=True,
        sheet_name="Report",
    )
    assert result["status"] == "success"
    assert (
        openpyxl.load_workbook(workbook_path)["Report"].print_options.horizontalCentered
        is True
    )


def test_invalid_orientation_is_rejected(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        orientation="diagonal",
        sheet_name="Report",
    )
    assert result["status"] == "error"
    assert "orientation" in result["message"].lower()


def test_invalid_paper_size_is_rejected(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        paper_size="Tabloid",
        sheet_name="Report",
    )
    assert result["status"] == "error"
    assert "paper size" in result["message"].lower()


def test_missing_sheet_is_rejected(workbook_path):
    result = configure_page_setup(filename=str(workbook_path), sheet_name="Missing")
    assert result["status"] == "error"
    assert "not found" in result["message"]


def test_missing_filename_is_rejected():
    result = configure_page_setup(sheet_name="Report")
    assert result["status"] == "error"
