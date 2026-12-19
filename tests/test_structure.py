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

        # Delete the inserted row
        res_del = delete_worksheet_dimension(
            self.sample_workbook, dimension="row", idx=2, amount=1, sheet_name="Data"
        )
        self.assertEqual(res_del["action"], "delete")

        wb = openpyxl.load_workbook(self.sample_workbook)
        ws = wb["Data"]
        self.assertEqual(ws.cell(2, 1).value, "Alice")
        wb.close()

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

    def test_create_excel_table_rejects_cell_reference_and_long_names(self) -> None:
        invalid_names = [
            "Q1",
            "q1",
            "FY2025",
            "fy2025",
            "XFD1048576",
            "R",
            "r",
            "C",
            "c",
            "RC",
            "R1C1",
            "r12c34",
            "T" * 256,
        ]
        for bad_name in invalid_names:
            with self.subTest(table_name=bad_name):
                with self.assertRaises(ValidationError):
                    create_excel_table(
                        self.sample_workbook,
                        range_string="A1:C4",
                        table_name=bad_name,
                        sheet_name="Data",
                    )

    def test_create_excel_table_allows_out_of_bounds_ref_like_names_and_max_len(
        self,
    ) -> None:
        wb = openpyxl.load_workbook(self.sample_workbook)
        ws = wb["Data"]
        ws["E1"] = "ColA"
        ws["F1"] = "ColB"
        ws["E2"] = 1
        ws["F2"] = 2
        ws["H1"] = "ColC"
        ws["I1"] = "ColD"
        ws["H2"] = 3
        ws["I2"] = 4
        wb.save(self.sample_workbook)
        wb.close()

        res1 = create_excel_table(
            self.sample_workbook,
            range_string="A1:C4",
            table_name="XFE1",
            sheet_name="Data",
        )
        self.assertEqual(res1["table_name"], "XFE1")

        res2 = create_excel_table(
            self.sample_workbook,
            range_string="E1:F2",
            table_name="A1048577",
            sheet_name="Data",
        )
        self.assertEqual(res2["table_name"], "A1048577")

        max_len_name = "T" * 255
        res3 = create_excel_table(
            self.sample_workbook,
            range_string="H1:I2",
            table_name=max_len_name,
            sheet_name="Data",
        )
        self.assertEqual(res3["table_name"], max_len_name)

    def test_create_excel_table_case_insensitive_duplicate_across_sheets(self) -> None:
        wb = openpyxl.load_workbook(self.sample_workbook)
        ws2 = wb.create_sheet("Other")
        ws2.append(["Item", "Qty"])
        ws2.append(["Pen", 10])
        wb.save(self.sample_workbook)
        wb.close()

        create_excel_table(
            self.sample_workbook,
            range_string="A1:C4",
            table_name="table1",
            sheet_name="Data",
        )

        # Case-insensitive conflict on another sheet
        with self.assertRaises(ValidationError):
            create_excel_table(
                self.sample_workbook,
                range_string="A1:B2",
                table_name="TABLE1",
                sheet_name="Other",
            )

        # Auto-generated name should skip Table1 (case-insensitive) and pick Table2
        res = create_excel_table(
            self.sample_workbook,
            range_string="A1:B2",
            table_name=None,
            sheet_name="Other",
        )
        self.assertEqual(res["table_name"], "Table2")

    def test_create_excel_table_rejects_invalid_headers(self) -> None:
        header_cases: list[tuple[str, list[object]]] = [
            ("blank_none", ["Name", None, "Score"]),
            ("blank_whitespace", ["Name", "   ", "Score"]),
            ("numeric_int", ["Name", 2025, "Score"]),
            ("numeric_float", ["Name", 3.14, "Score"]),
            ("formula", ["Name", "=A2", "Score"]),
            ("duplicate_exact", ["Sales", "Sales", "Score"]),
            ("duplicate_case_insensitive", ["Sales", "sales", "Score"]),
        ]
        for label, headers in header_cases:
            with self.subTest(case=label):
                target = str(Path(self.temp_dir.name) / f"hdr_{label}.xlsx")
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Data"
                ws.append(headers)
                ws.append(["Alice", 30, 85.5])
                wb.save(target)
                wb.close()

                with self.assertRaises(ValidationError):
                    create_excel_table(
                        target,
                        range_string="A1:C2",
                        table_name="ValidTable",
                        sheet_name="Data",
                    )

    def test_create_excel_table_rejects_overlapping_table_merge_and_autofilter(
        self,
    ) -> None:
        # 1. Overlapping existing table (partial overlap)
        wb = openpyxl.load_workbook(self.sample_workbook)
        ws = wb["Data"]
        ws["D1"] = "Extra"
        ws["D2"] = "x"
        ws["D3"] = "y"
        ws["D4"] = "z"
        wb.save(self.sample_workbook)
        wb.close()

        create_excel_table(
            self.sample_workbook,
            range_string="A1:C4",
            table_name="FirstTable",
            sheet_name="Data",
        )
        with self.assertRaises(ValidationError):
            create_excel_table(
                self.sample_workbook,
                range_string="C1:D4",
                table_name="SecondTable",
                sheet_name="Data",
            )

        # 2. Overlapping merged cells
        merged_file = str(Path(self.temp_dir.name) / "merged.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        ws.append(["Name", "Age", "Score"])
        ws.append(["Alice", 30, 85.5])
        ws.append(["Bob", 25, 92.0])
        ws.merge_cells("B2:C2")
        wb.save(merged_file)
        wb.close()

        with self.assertRaises(ValidationError):
            create_excel_table(
                merged_file,
                range_string="A1:C3",
                table_name="MergedConflict",
                sheet_name="Data",
            )

        # 3. Overlapping worksheet autofilter
        af_file = str(Path(self.temp_dir.name) / "autofilter.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Data"
        ws.append(["Name", "Age", "Score"])
        ws.append(["Alice", 30, 85.5])
        ws.auto_filter.ref = "A1:C2"
        wb.save(af_file)
        wb.close()

        with self.assertRaises(ValidationError):
            create_excel_table(
                af_file,
                range_string="A1:C2",
                table_name="FilterConflict",
                sheet_name="Data",
            )


if __name__ == "__main__":
    unittest.main()
