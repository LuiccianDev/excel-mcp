"""Tests for excel_configure_page_setup."""

from __future__ import annotations

import openpyxl
import pytest

from excel_mcp.tools.page_tools import configure_page_setup
from ooxml_helpers import OOXML_NS, OoxmlPackage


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

    ws = openpyxl.load_workbook(workbook_path)["Report"]
    assert ws.page_setup.orientation == "landscape"
    assert ws.sheet_properties.pageSetUpPr.fitToPage is True
    assert ws.page_setup.fitToWidth == 1

    pkg = OoxmlPackage(workbook_path)
    pkg.assert_well_formed()
    ws_xml = pkg.worksheet_xml("Report")
    fit_pr = ws_xml.find("main:sheetPr/main:pageSetUpPr", OOXML_NS)
    assert fit_pr is not None
    assert fit_pr.attrib.get("fitToPage") == "1"
    page_setup = ws_xml.find("main:pageSetup", OOXML_NS)
    assert page_setup is not None
    assert page_setup.attrib.get("orientation") == "landscape"
    assert page_setup.attrib.get("fitToWidth") == "1"


def test_fit_to_height_and_print_title_rows_xml(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        orientation="landscape",
        fit_to_width=1,
        fit_to_height=2,
        print_area="A1:H50",
        print_title_rows="1:2",
        sheet_name="Report",
    )
    assert result["status"] == "success"

    pkg = OoxmlPackage(workbook_path)
    pkg.assert_well_formed()
    ws_xml = pkg.worksheet_xml("Report")
    page_setup = ws_xml.find("main:pageSetup", OOXML_NS)
    assert page_setup is not None
    assert page_setup.attrib.get("fitToWidth") == "1"
    assert page_setup.attrib.get("fitToHeight") == "2"

    defined_names = pkg.defined_names()
    assert "_xlnm.Print_Titles" in defined_names
    assert "$1:$2" in defined_names["_xlnm.Print_Titles"]
    assert "Report" in defined_names["_xlnm.Print_Titles"]
    assert "_xlnm.Print_Area" in defined_names
    assert "$A$1:$H$50" in defined_names["_xlnm.Print_Area"]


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
    ws_xml = OoxmlPackage(workbook_path).worksheet_xml("Report")
    page_setup = ws_xml.find("main:pageSetup", OOXML_NS)
    assert page_setup is not None
    assert page_setup.attrib.get("paperSize") == "8"


def test_print_area_persists(workbook_path):
    result = configure_page_setup(
        filename=str(workbook_path),
        print_area="A1:H50",
        sheet_name="Report",
    )
    assert result["status"] == "success"

    ws = openpyxl.load_workbook(workbook_path)["Report"]
    assert "$A$1:$H$50" in str(ws.print_area)

    defined_names = OoxmlPackage(workbook_path).defined_names()
    assert "_xlnm.Print_Area" in defined_names
    assert "$A$1:$H$50" in defined_names["_xlnm.Print_Area"]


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

    ws_xml = OoxmlPackage(workbook_path).worksheet_xml("Report")
    odd_header = ws_xml.find("main:headerFooter/main:oddHeader", OOXML_NS)
    odd_footer = ws_xml.find("main:headerFooter/main:oddFooter", OOXML_NS)
    assert odd_header is not None and "Quarterly Report" in (odd_header.text or "")
    assert odd_footer is not None and "Confidential" in (odd_footer.text or "")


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
    ws_xml = OoxmlPackage(workbook_path).worksheet_xml("Report")
    print_opts = ws_xml.find("main:printOptions", OOXML_NS)
    assert print_opts is not None
    assert print_opts.attrib.get("horizontalCentered") == "1"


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
