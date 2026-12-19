"""Unit tests for structure tools and operations."""

from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

from excel_mcp.core.calculations import FormulaSecurityError
from excel_mcp.core.structure import (
    append_rows_to_sheet,
    create_excel_table,
    delete_worksheet_dimension,
    format_worksheet_properties,
    insert_worksheet_dimension,
    sort_worksheet_range,
)
from excel_mcp.exceptions.exception_tools import ValidationError
from excel_mcp.tools.structure_tools import (
    append_rows,
    create_table,
    delete_rows_columns,
    format_sheet,
    insert_rows_columns,
    sort_range,
)
from ooxml_helpers import OOXML_NS, OoxmlPackage


class TestStructureOperations(unittest.TestCase):
    """Test suite for worksheet structure and layout operations."""

    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory()
        self.sample_workbook = str(Path(self.temp_dir.name) / "test_structure.xlsx")

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        ws.append(["Name", "Age", "Score"])
        ws.append(["Alice", 30, 85.5])
        ws.append(["Bob", 25, 92.0])
        ws.append(["Charlie", 35, 78.0])
        wb.save(self.sample_workbook)
        wb.close()

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    def test_append_rows_success(self) -> None:
        res = append_rows_to_sheet(
            self.sample_workbook,
            rows=[["David", 28, 88.0], ["Eve", 22, 95.0]],
            sheet_name="Data",
        )
        self.assertEqual(res["rows_appended"], 2)
        self.assertEqual(res["start_row"], 5)
        self.assertEqual(res["end_row"], 6)

        wb = openpyxl.load_workbook(self.sample_workbook)
        ws = wb["Data"]
        self.assertEqual(ws.cell(5, 1).value, "David")
        self.assertEqual(ws.cell(6, 1).value, "Eve")
        self.assertEqual(ws.cell(6, 2).value, 22)
        wb.close()

        pkg = OoxmlPackage(self.sample_workbook)
        pkg.assert_well_formed()
        ws_xml = pkg.worksheet_xml("Data")
        row_nums = [
            row.attrib.get("r")
            for row in ws_xml.findall("main:sheetData/main:row", OOXML_NS)
        ]
        self.assertEqual(row_nums, ["1", "2", "3", "4", "5", "6"])
        cell_refs = {
            c.attrib.get("r")
            for c in ws_xml.findall("main:sheetData/main:row/main:c", OOXML_NS)
        }
        self.assertIn("A5", cell_refs)
        self.assertIn("C6", cell_refs)

    def test_append_rows_blocks_injected_formula(self) -> None:
        with self.assertRaises(FormulaSecurityError):
            append_rows_to_sheet(
                self.sample_workbook,
                rows=[["Malicious", 99, "=cmd|' /C calc'!A0"]],
                sheet_name="Data",
            )

    def test_insert_and_delete_rows_columns(self) -> None:
        # Insert 1 row at row 2
        res_ins = insert_worksheet_dimension(
            self.sample_workbook, dimension="row", idx=2, amount=1, sheet_name="Data"
        )
        self.assertEqual(res_ins["action"], "insert")

        wb = openpyxl.load_workbook(self.sample_workbook)
        ws = wb["Data"]
        self.assertIsNone(ws.cell(2, 1).value)
        self.assertEqual(ws.cell(3, 1).value, "Alice")
        wb.close()

        pkg = OoxmlPackage(self.sample_workbook)
        pkg.assert_well_formed()
        ws_xml = pkg.worksheet_xml("Data")
        cell_a3 = ws_xml.find(
            "main:sheetData/main:row[@r='3']/main:c[@r='A3']", OOXML_NS
        )
        self.assertIsNotNone(cell_a3)

        # Delete the inserted row
        res_del = delete_worksheet_dimension(
            self.sample_workbook, dimension="row", idx=2, amount=1, sheet_name="Data"
        )
        self.assertEqual(res_del["action"], "delete")

        wb = openpyxl.load_workbook(self.sample_workbook)
        ws = wb["Data"]
        self.assertEqual(ws.cell(2, 1).value, "Alice")
        wb.close()

        ws_xml_after = OoxmlPackage(self.sample_workbook).worksheet_xml("Data")
        rows_after = [
            row.attrib.get("r")
            for row in ws_xml_after.findall("main:sheetData/main:row", OOXML_NS)
        ]
        self.assertEqual(rows_after, ["1", "2", "3", "4"])

    def test_format_worksheet_properties(self) -> None:
        res = format_worksheet_properties(
            self.sample_workbook,
            sheet_name="Data",
            freeze_panes="A2",
            auto_filter="A1:C4",
            show_grid_lines=True,
            column_widths={"A": 20.0, "B": 12.0},
        )
        self.assertIn("freeze_panes", res["properties_updated"])
        self.assertEqual(res["properties_updated"]["freeze_panes"], "A2")
        self.assertEqual(res["properties_updated"]["column_widths"]["A"], 20.0)

        wb = openpyxl.load_workbook(self.sample_workbook)
        ws = wb["Data"]
        self.assertEqual(ws.freeze_panes, "A2")
        self.assertEqual(ws.auto_filter.ref, "A1:C4")
        self.assertEqual(ws.column_dimensions["A"].width, 20.0)
        wb.close()

        pkg = OoxmlPackage(self.sample_workbook)
        pkg.assert_well_formed()
        ws_xml = pkg.worksheet_xml("Data")
        pane = ws_xml.find("main:sheetViews/main:sheetView/main:pane", OOXML_NS)
        self.assertIsNotNone(pane)
        assert pane is not None
        self.assertEqual(pane.attrib.get("state"), "frozen")
        self.assertEqual(pane.attrib.get("topLeftCell"), "A2")
        auto_filter = ws_xml.find("main:autoFilter", OOXML_NS)
        self.assertIsNotNone(auto_filter)
        assert auto_filter is not None
        self.assertEqual(auto_filter.attrib.get("ref"), "A1:C4")
        cols = ws_xml.findall("main:cols/main:col", OOXML_NS)
        self.assertTrue(any(col.attrib.get("min") == "1" for col in cols))

    def test_create_excel_table(self) -> None:
        res = create_excel_table(
            self.sample_workbook,
            range_string="A1:C4",
            table_name="UsersTable",
            sheet_name="Data",
        )
        self.assertEqual(res["table_name"], "UsersTable")

        wb = openpyxl.load_workbook(self.sample_workbook)
        ws = wb["Data"]
        self.assertIn("UsersTable", ws.tables)
        wb.close()

        pkg = OoxmlPackage(self.sample_workbook)
        pkg.assert_well_formed()
        self.assertEqual(len(pkg.table_parts()), 1)
        table_xml = pkg.table_xml(0)
        self.assertEqual(table_xml.attrib.get("name"), "UsersTable")
        self.assertEqual(table_xml.attrib.get("displayName"), "UsersTable")
        self.assertEqual(table_xml.attrib.get("ref"), "A1:C4")
        col_names = [
            col.attrib.get("name")
            for col in table_xml.findall("main:tableColumns/main:tableColumn", OOXML_NS)
        ]
        self.assertEqual(col_names, ["Name", "Age", "Score"])
        style_el = table_xml.find("main:tableStyleInfo", OOXML_NS)
        self.assertIsNotNone(style_el)
        assert style_el is not None
        self.assertEqual(style_el.attrib.get("name"), "TableStyleMedium9")
        ws_xml = pkg.worksheet_xml("Data")
        table_parts = ws_xml.find("main:tableParts", OOXML_NS)
        self.assertIsNotNone(table_parts)
        assert table_parts is not None
        self.assertEqual(table_parts.attrib.get("count"), "1")

        # Duplicate table name should raise ValidationError
        with self.assertRaises(ValidationError):
            create_excel_table(
                self.sample_workbook,
                range_string="A1:C4",
                table_name="UsersTable",
                sheet_name="Data",
            )

    def test_sort_worksheet_range(self) -> None:
        # Sort by Age (column 2 / B), ascending
        res = sort_worksheet_range(
            self.sample_workbook,
            range_string="A1:C4",
            key_column=2,
            ascending=True,
            has_header=True,
            sheet_name="Data",
        )
        self.assertEqual(res["sorted_rows"], 3)

        wb = openpyxl.load_workbook(self.sample_workbook)
        ws = wb["Data"]
        # Row 2 should now be Bob (age 25)
        self.assertEqual(ws.cell(2, 1).value, "Bob")
        self.assertEqual(ws.cell(2, 2).value, 25)
        # Row 3 Alice (30)
        self.assertEqual(ws.cell(3, 1).value, "Alice")
        # Row 4 Charlie (35)
        self.assertEqual(ws.cell(4, 1).value, "Charlie")
        wb.close()

        ws_xml = OoxmlPackage(self.sample_workbook).worksheet_xml("Data")
        b2_val = ws_xml.find(
            "main:sheetData/main:row[@r='2']/main:c[@r='B2']/main:v", OOXML_NS
        )
        b4_val = ws_xml.find(
            "main:sheetData/main:row[@r='4']/main:c[@r='B4']/main:v", OOXML_NS
        )
        self.assertIsNotNone(b2_val)
        self.assertIsNotNone(b4_val)
        assert b2_val is not None and b4_val is not None
        self.assertEqual(b2_val.text, "25")
        self.assertEqual(b4_val.text, "35")

    def test_structure_tools_guards(self) -> None:
        with patch.dict(
            os.environ,
            {"EXCEL_MCP_DIRS": os.path.dirname(self.sample_workbook)},
        ):
            r1 = append_rows(
                filename=self.sample_workbook,
                rows=[["Zara", 21, 99.0]],
                sheet_name="Data",
            )
            self.assertEqual(r1["status"], "success")

            r2 = format_sheet(
                filename=self.sample_workbook, sheet_name="Data", freeze_panes="A2"
            )
            self.assertEqual(r2["status"], "success")

            r3 = sort_range(
                filename=self.sample_workbook,
                range_string="A1:C5",
                key_column="Score",
                ascending=False,
            )
            self.assertEqual(r3["status"], "success")

            r4 = insert_rows_columns(
                filename=self.sample_workbook, dimension="column", index=1, amount=1
            )
            self.assertEqual(r4["status"], "success")

            r5 = delete_rows_columns(
                filename=self.sample_workbook, dimension="column", index=1, amount=1
            )
            self.assertEqual(r5["status"], "success")

            r6 = create_table(
                filename=self.sample_workbook,
                range_string="A1:C5",
                table_name="AutoTable",
            )
            self.assertEqual(r6["status"], "success")


if __name__ == "__main__":
    unittest.main()
