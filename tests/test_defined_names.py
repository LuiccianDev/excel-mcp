"""Tests for defined-name metadata exposure, sheet-edit syncing, and formula validation."""

from __future__ import annotations

from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
from openpyxl.workbook.defined_name import DefinedName
import pytest

from excel_mcp.config import ConfigurationManager
from excel_mcp.core._defined_names import (
    format_sheet_ref,
    rewrite_sheet_references_in_formula,
    sync_defined_names_on_delete,
)
from excel_mcp.core.calculations import (
    _validate_formula_body,
    apply_formula,
    apply_formula_secure,
    validate_formula_in_cell_operation,
)
from excel_mcp.core.ranges import delete_sheet, rename_sheet
from excel_mcp.core.workbook import get_workbook_info
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.tools.format_tools import get_workbook_metadata

_SS_NS = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def _read_xml_defined_names(path: Path) -> list[dict[str, str | None]]:
    """Read raw <definedName> elements directly from xl/workbook.xml."""
    with zipfile.ZipFile(path, "r") as zf:
        root = ET.fromstring(zf.read("xl/workbook.xml"))  # noqa: S314
    items: list[dict[str, str | None]] = []
    for elem in root.findall(".//main:definedNames/main:definedName", _SS_NS):
        items.append(
            {
                "name": elem.attrib.get("name"),
                "localSheetId": elem.attrib.get("localSheetId"),
                "text": elem.text or "",
            }
        )
    return items


class TestDefinedNamesMetadata:
    """Tests for exposing defined names in get_workbook_info and get_workbook_metadata."""

    def test_get_workbook_info_returns_empty_defined_names_when_none(
        self, tmp_path: Path
    ) -> None:
        path = tmp_path / "empty_names.xlsx"
        wb = openpyxl.Workbook()
        wb.active.title = "Data"
        wb.save(path)
        wb.close()

        info = get_workbook_info(path)

        assert info["filename"] == "empty_names.xlsx"
        assert info["sheets"] == ["Data"]
        assert info["used_ranges"] is None
        assert info["defined_names"] == []

    def test_get_workbook_info_returns_workbook_and_sheet_scoped_names(
        self, tmp_path: Path
    ) -> None:
        path = tmp_path / "with_names.xlsx"
        wb = openpyxl.Workbook()
        ws_data = wb.active
        ws_data.title = "Data"
        ws_summary = wb.create_sheet("Summary")

        wb.defined_names.add(DefinedName("Sales2025", attr_text="Data!$A$1:$A$10"))
        wb.defined_names.add(DefinedName("TaxRate", attr_text="0.21"))
        ws_summary.defined_names.add(
            DefinedName("LocalTotal", attr_text="Summary!$B$2:$B$10", localSheetId=1)
        )
        wb.save(path)
        wb.close()

        info = get_workbook_info(path)

        assert info["defined_names"] == [
            {"name": "Sales2025", "scope": "workbook", "formula": "Data!$A$1:$A$10"},
            {"name": "TaxRate", "scope": "workbook", "formula": "0.21"},
            {
                "name": "LocalTotal",
                "scope": "Summary",
                "formula": "Summary!$B$2:$B$10",
            },
        ]

    def test_get_workbook_metadata_tool_surfaces_defined_names(
        self, tmp_path: Path
    ) -> None:
        manager = ConfigurationManager()
        manager.reload_configuration(directory=str(tmp_path), log_level="INFO")

        path = tmp_path / "meta.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        wb.defined_names.add(DefinedName("Sales2025", attr_text="Data!$A$1:$A$5"))
        wb.save(path)
        wb.close()

        result = get_workbook_metadata(filename=str(path))

        assert result["status"] == "success"
        assert result["defined_names"] == [
            {"name": "Sales2025", "scope": "workbook", "formula": "Data!$A$1:$A$5"}
        ]


class TestDefinedNamesOnRename:
    """Tests for keeping defined names synchronized on rename_sheet."""

    def test_format_sheet_ref_quoting_rules(self) -> None:
        assert format_sheet_ref("Revenue") == "Revenue"
        assert format_sheet_ref("Sheet_2") == "Sheet_2"
        assert format_sheet_ref("Sales 2026") == "'Sales 2026'"
        assert format_sheet_ref("Bob's Data") == "'Bob''s Data'"
        assert format_sheet_ref("2026Data") == "'2026Data'"
        assert format_sheet_ref("Q1-2026") == "'Q1-2026'"
        assert format_sheet_ref("A1") == "'A1'"
        assert format_sheet_ref("R1C1") == "'R1C1'"

    def test_rewrite_sheet_references_preserves_literals_partials_and_external_refs(
        self,
    ) -> None:
        assert (
            rewrite_sheet_references_in_formula(
                'SUM(Data!$A$1:$A$10, MyData!$A$1, Data2!$A$1, "[Ext.xlsx]Data"!A1, "Data!A1")',
                "Data",
                "Sales 2026",
            )
            == 'SUM(\'Sales 2026\'!$A$1:$A$10, MyData!$A$1, Data2!$A$1, "[Ext.xlsx]Data"!A1, "Data!A1")'
        )
        assert (
            rewrite_sheet_references_in_formula(
                "'[External.xlsx]Data'!$A$1 + data!$B$2", "Data", "Sales 2026"
            )
            == "'[External.xlsx]Data'!$A$1 + 'Sales 2026'!$B$2"
        )
        assert (
            rewrite_sheet_references_in_formula(
                "Data:Summary!$A$1", "Data", "Sales 2026"
            )
            == "'Sales 2026:Summary'!$A$1"
        )

    def test_rename_sheet_rewrites_workbook_and_sheet_scoped_names_and_preserves_builtins(
        self, tmp_path: Path
    ) -> None:
        path = tmp_path / "rename_sync.xlsx"
        wb = openpyxl.Workbook()
        ws_data = wb.active
        ws_data.title = "Data"
        ws_summary = wb.create_sheet("Summary")
        ws_data["A1"] = 100
        ws_data.print_area = "A1:C10"
        ws_data.print_title_rows = "1:2"

        wb.defined_names.add(DefinedName("Sales2025", attr_text="Data!$A$1:$A$10"))
        ws_summary.defined_names.add(
            DefinedName("SummaryRef", attr_text="SUM(Data!$A$1:$A$10)", localSheetId=1)
        )
        wb.save(path)
        wb.close()

        result = rename_sheet(str(path), "Data", "Sales 2026")
        assert result["status"] == "success"

        xml_names = _read_xml_defined_names(path)
        by_name = {item["name"]: item for item in xml_names}

        assert by_name["Sales2025"]["text"] == "'Sales 2026'!$A$1:$A$10"
        assert by_name["SummaryRef"]["text"] == "SUM('Sales 2026'!$A$1:$A$10)"
        assert by_name["SummaryRef"]["localSheetId"] == "1"
        assert by_name["_xlnm.Print_Area"]["text"] == "'Sales 2026'!$A$1:$C$10"
        assert by_name["_xlnm.Print_Area"]["localSheetId"] == "0"
        assert by_name["_xlnm.Print_Titles"]["text"] == "'Sales 2026'!$1:$2"
        assert by_name["_xlnm.Print_Titles"]["localSheetId"] == "0"

        # Rename back to simple identifier and confirm unquoting
        rename_sheet(str(path), "Sales 2026", "Revenue")
        xml_names_after = _read_xml_defined_names(path)
        by_name_after = {item["name"]: item for item in xml_names_after}
        assert by_name_after["Sales2025"]["text"] == "Revenue!$A$1:$A$10"
        assert by_name_after["SummaryRef"]["text"] == "SUM(Revenue!$A$1:$A$10)"


class TestDefinedNamesOnDelete:
    """Tests for keeping defined names synchronized on delete_sheet."""

    def test_delete_sheet_removes_owned_and_dangling_names_and_shifts_local_sheet_ids(
        self, tmp_path: Path
    ) -> None:
        path = tmp_path / "delete_sync.xlsx"
        wb = openpyxl.Workbook()
        ws_data = wb.active
        ws_data.title = "Data"
        ws_summary = wb.create_sheet("Summary")
        ws_notes = wb.create_sheet("Notes")

        ws_data.print_area = "A1:B5"
        ws_summary.print_area = "A1:D10"
        ws_summary.print_title_rows = "1:1"

        wb.defined_names.add(DefinedName("Sales2025", attr_text="Data!$A$1:$A$10"))
        wb.defined_names.add(DefinedName("SummaryRange", attr_text="Summary!$A$1:$D$5"))
        ws_data.defined_names.add(
            DefinedName("DataLocal", attr_text="Data!$B$1", localSheetId=0)
        )
        ws_summary.defined_names.add(
            DefinedName("SummaryLocal", attr_text="Summary!$B$2", localSheetId=1)
        )
        ws_notes.defined_names.add(
            DefinedName("NotesLocal", attr_text="Notes!$C$3", localSheetId=2)
        )
        ws_notes.defined_names.add(
            DefinedName("NotesToData", attr_text="Data!$A$2", localSheetId=2)
        )
        wb.save(path)
        wb.close()

        result = delete_sheet(str(path), "Data")
        assert result["status"] == "success"
        assert set(result["removed_defined_names"]) == {
            "DataLocal",
            "Sales2025",
            "NotesToData",
        }

        xml_names = _read_xml_defined_names(path)
        by_name = {item["name"]: item for item in xml_names}

        assert "DataLocal" not in by_name
        assert "Sales2025" not in by_name
        assert "NotesToData" not in by_name

        assert by_name["SummaryRange"]["text"] == "Summary!$A$1:$D$5"
        assert by_name["SummaryRange"]["localSheetId"] is None
        assert by_name["SummaryLocal"]["localSheetId"] == "0"
        assert by_name["NotesLocal"]["localSheetId"] == "1"
        assert by_name["_xlnm.Print_Area"]["text"] == "'Summary'!$A$1:$D$10"
        assert by_name["_xlnm.Print_Area"]["localSheetId"] == "0"
        assert by_name["_xlnm.Print_Titles"]["text"] == "'Summary'!$1:$1"
        assert by_name["_xlnm.Print_Titles"]["localSheetId"] == "0"

        # Confirm metadata view stays clean after reload
        info = get_workbook_info(path)
        assert info["sheets"] == ["Summary", "Notes"]
        assert info["defined_names"] == [
            {
                "name": "SummaryRange",
                "scope": "workbook",
                "formula": "Summary!$A$1:$D$5",
            },
            {
                "name": "SummaryLocal",
                "scope": "Summary",
                "formula": "Summary!$B$2",
            },
            {
                "name": "NotesLocal",
                "scope": "Notes",
                "formula": "Notes!$C$3",
            },
        ]

    def test_sync_defined_names_on_delete_handles_legacy_wb_local_sheet_ids(
        self,
    ) -> None:
        wb = openpyxl.Workbook()
        wb.active.title = "First"
        wb.create_sheet("Second")
        wb.create_sheet("Third")
        wb.defined_names.add(
            DefinedName("LegacyFirst", attr_text="First!$A$1", localSheetId=0)
        )
        wb.defined_names.add(
            DefinedName("LegacyThird", attr_text="Third!$A$1", localSheetId=2)
        )
        del wb["First"]

        removed = sync_defined_names_on_delete(wb, "First", 0)

        assert removed == ["LegacyFirst"]
        assert "LegacyFirst" not in wb.defined_names
        assert wb.defined_names["LegacyThird"].localSheetId == 1


class TestDefinedNamesFormulaValidation:
    """Tests for recognizing workbook defined names during formula validation."""

    def test_validate_formula_body_accepts_known_defined_names(self) -> None:
        assert (
            _validate_formula_body(
                "B1",
                "=SUM(Sales2025)",
                require_equals=True,
                defined_names={"Sales2025"},
            )
            == "=SUM(Sales2025)"
        )
        assert (
            _validate_formula_body(
                "B1",
                "=SUM(Start2025:End2025)",
                require_equals=True,
                defined_names={"start2025", "end2025"},
            )
            == "=SUM(Start2025:End2025)"
        )
        with pytest.raises(ValidationError, match="Invalid cell reference"):
            _validate_formula_body("B1", "=SUM(Sales2025)", require_equals=True)
        with pytest.raises(ValidationError, match="Invalid cell reference"):
            _validate_formula_body(
                "B1",
                "=SUM($Sales2025)",
                require_equals=True,
                defined_names={"Sales2025"},
            )

    def test_apply_formula_and_validate_accept_defined_digit_suffixed_names(
        self, tmp_path: Path
    ) -> None:
        path = tmp_path / "formulas.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Summary"
        ws["A1"] = 10
        ws["A2"] = 20
        wb.defined_names.add(DefinedName("Sales2025", attr_text="Summary!$A$1:$A$2"))
        ws.defined_names.add(
            DefinedName("Local2025", attr_text="Summary!$A$1", localSheetId=0)
        )
        wb.save(path)
        wb.close()

        val_res = validate_formula_in_cell_operation(
            str(path), "Summary", "B1", "=SUM(Sales2025)"
        )
        assert val_res["status"] == "success"
        assert val_res["valid"] is True

        apply_res = apply_formula(str(path), "Summary", "B1", "=SUM(Sales2025)")
        assert apply_res["status"] == "success"
        assert apply_res["formula"] == "=SUM(Sales2025)"

        # Case-insensitive and sheet-scoped defined name
        secure_res = apply_formula_secure(
            str(path), "Summary", "B2", "=SUM(sales2025)+Local2025"
        )
        assert secure_res["status"] == "success"

        # Still rejects invalid coordinates and undefined digit-suffixed names
        with pytest.raises(ValidationError, match="Invalid cell reference"):
            apply_formula(str(path), "Summary", "B3", "=SUM(Unknown2025)")

        bad_val = validate_formula_in_cell_operation(
            str(path), "Summary", "B3", "=SUM(ZZZZ1)"
        )
        assert bad_val["status"] == "error"
        assert "Invalid cell reference" in bad_val["message"]

        wb2 = openpyxl.load_workbook(path, data_only=False)
        assert wb2["Summary"]["B1"].value == "=SUM(Sales2025)"
        assert wb2["Summary"]["B2"].value == "=SUM(sales2025)+Local2025"
        wb2.close()
