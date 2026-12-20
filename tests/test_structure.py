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
    MAX_DIMENSION_AMOUNT,
    MAX_EXCEL_COLS,
    MAX_EXCEL_ROWS,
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

    def test_sort_worksheet_range_blank_cells_ascending_and_descending(self) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Scores"
        ws.append(["Name", "Score", "Note"])
        ws.append(["Alice", 10, "top"])
        ws.append(["Bob", None, None])
        ws.append(["Charlie", 5, "mid"])
        ws.append(["Dana", None, "pending"])
        blank_wb = str(Path(self.temp_dir.name) / "blank_sort.xlsx")
        wb.save(blank_wb)
        wb.close()

        # Ascending: numeric rows sorted ascending, blank-key rows at bottom, None preserved
        res_asc = sort_worksheet_range(
            blank_wb,
            range_string="A1:C5",
            key_column="Score",
            ascending=True,
            has_header=True,
            sheet_name="Scores",
        )
        self.assertEqual(res_asc["sorted_rows"], 4)

        wb = openpyxl.load_workbook(blank_wb)
        ws = wb["Scores"]
        asc_rows = [[ws.cell(r, c).value for c in range(1, 4)] for r in range(1, 6)]
        wb.close()
        self.assertEqual(
            asc_rows,
            [
                ["Name", "Score", "Note"],
                ["Charlie", 5, "mid"],
                ["Alice", 10, "top"],
                ["Bob", None, None],
                ["Dana", None, "pending"],
            ],
        )

        # Descending: numeric rows sorted descending, blank-key rows STILL at bottom, None preserved
        res_desc = sort_worksheet_range(
            blank_wb,
            range_string="A1:C5",
            key_column="B",
            ascending=False,
            has_header=True,
            sheet_name="Scores",
        )
        self.assertEqual(res_desc["sorted_rows"], 4)

        wb = openpyxl.load_workbook(blank_wb)
        ws = wb["Scores"]
        desc_rows = [[ws.cell(r, c).value for c in range(1, 4)] for r in range(1, 6)]
        wb.close()
        self.assertEqual(
            desc_rows,
            [
                ["Name", "Score", "Note"],
                ["Alice", 10, "top"],
                ["Charlie", 5, "mid"],
                ["Bob", None, None],
                ["Dana", None, "pending"],
            ],
        )

    def test_sort_worksheet_range_edge_cases_and_validation(self) -> None:
        # All-blank data rows and mixed numeric/text key values
        wb = openpyxl.Workbook()
        ws_blank = wb.active
        ws_blank.title = "AllBlank"
        ws_blank.append(["Name", "Score"])
        ws_blank.append([None, None])
        ws_blank.append([None, None])

        ws_mixed = wb.create_sheet("Mixed")
        ws_mixed.append(["Item", "Key"])
        ws_mixed.append(["a", "beta"])
        ws_mixed.append(["b", 10])
        ws_mixed.append(["c", "Alpha"])
        ws_mixed.append(["d", 2])
        ws_mixed.append(["e", None])

        edge_wb = str(Path(self.temp_dir.name) / "edge_sort.xlsx")
        wb.save(edge_wb)
        wb.close()

        # All-blank sort keeps None cells intact
        res_blank = sort_worksheet_range(
            edge_wb,
            range_string="A1:B3",
            key_column=2,
            ascending=False,
            has_header=True,
            sheet_name="AllBlank",
        )
        self.assertEqual(res_blank["sorted_rows"], 2)

        # Single-row / header-only range returns 0 sorted_rows
        res_single = sort_worksheet_range(
            edge_wb,
            range_string="A1:B1",
            key_column=1,
            has_header=True,
            sheet_name="AllBlank",
        )
        self.assertEqual(res_single["sorted_rows"], 0)

        # Mixed numeric and text values ascending: numbers first, then text, then blanks
        sort_worksheet_range(
            edge_wb,
            range_string="A1:B6",
            key_column=2,
            ascending=True,
            has_header=True,
            sheet_name="Mixed",
        )
        wb = openpyxl.load_workbook(edge_wb)
        ws_m = wb["Mixed"]
        mixed_keys = [ws_m.cell(r, 2).value for r in range(2, 7)]
        wb.close()
        self.assertEqual(mixed_keys, [2, 10, "Alpha", "beta", None])

        # Key column validation errors
        with self.assertRaises(ValidationError):
            sort_worksheet_range(
                edge_wb, range_string="A1:B6", key_column=True, sheet_name="Mixed"
            )
        with self.assertRaises(ValidationError):
            sort_worksheet_range(
                edge_wb, range_string="A1:B6", key_column=0, sheet_name="Mixed"
            )
        with self.assertRaises(ValidationError):
            sort_worksheet_range(
                edge_wb, range_string="A1:B6", key_column=3, sheet_name="Mixed"
            )
        with self.assertRaises(ValidationError):
            sort_worksheet_range(
                edge_wb, range_string="A1:B6", key_column="Z", sheet_name="Mixed"
            )
        with self.assertRaises(ValidationError):
            sort_worksheet_range(
                edge_wb,
                range_string="A1:B6",
                key_column="NonExistentHeader",
                has_header=True,
                sheet_name="Mixed",
            )
        with self.assertRaises(ValidationError):
            sort_worksheet_range(
                edge_wb,
                range_string="A1:B6",
                key_column="NonExistentHeader",
                has_header=False,
                sheet_name="Mixed",
            )

    def test_append_rows_empty_validates_sheet_and_does_not_rewrite(self) -> None:
        original_bytes = Path(self.sample_workbook).read_bytes()
        original_mtime_ns = Path(self.sample_workbook).stat().st_mtime_ns

        res_explicit = append_rows_to_sheet(
            self.sample_workbook, rows=[], sheet_name="Data"
        )
        self.assertEqual(res_explicit["sheet_name"], "Data")
        self.assertEqual(res_explicit["rows_appended"], 0)

        res_default = append_rows_to_sheet(
            self.sample_workbook, rows=[], sheet_name=None
        )
        self.assertEqual(res_default["sheet_name"], "")
        self.assertEqual(res_default["rows_appended"], 0)

        self.assertEqual(Path(self.sample_workbook).read_bytes(), original_bytes)
        self.assertEqual(
            Path(self.sample_workbook).stat().st_mtime_ns, original_mtime_ns
        )

        # Missing workbook must raise FileNotFoundError
        missing_path = str(Path(self.temp_dir.name) / "nonexistent.xlsx")
        with self.assertRaises(FileNotFoundError):
            append_rows_to_sheet(missing_path, rows=[], sheet_name="Data")

    def test_append_rows_bounds_validation(self) -> None:
        with self.assertRaises(ValidationError):
            append_rows_to_sheet(self.sample_workbook, rows=[[1]], start_column=0)
        with self.assertRaises(ValidationError):
            append_rows_to_sheet(
                self.sample_workbook, rows=[[1]], start_column=MAX_EXCEL_COLS + 1
            )
        with self.assertRaises(ValidationError):
            append_rows_to_sheet(
                self.sample_workbook, rows=[[1, 2]], start_column=MAX_EXCEL_COLS
            )
        with (
            patch(
                "excel_mcp.core.structure._last_non_empty_row",
                return_value=MAX_EXCEL_ROWS,
            ),
            self.assertRaises(ValidationError),
        ):
            append_rows_to_sheet(self.sample_workbook, rows=[[1]], sheet_name="Data")

    def test_create_excel_table_case_insensitive_auto_naming_and_validation(
        self,
    ) -> None:
        # Add a second sheet to test cross-sheet case-insensitive collision
        wb = openpyxl.load_workbook(self.sample_workbook)
        ws2 = wb.create_sheet("Other")
        ws2.append(["Col1", "Col2"])
        ws2.append(["v1", "v2"])
        wb.save(self.sample_workbook)
        wb.close()

        # Single-row range rejected
        with self.assertRaises(ValidationError):
            create_excel_table(
                self.sample_workbook, range_string="A1:C1", sheet_name="Data"
            )

        # Invalid table name regex rejected
        with self.assertRaises(ValidationError):
            create_excel_table(
                self.sample_workbook,
                range_string="A1:C4",
                table_name="123Invalid",
                sheet_name="Data",
            )

        # Create lowercase "table1" on Data
        res1 = create_excel_table(
            self.sample_workbook,
            range_string="A1:C4",
            table_name="table1",
            sheet_name="Data",
        )
        self.assertEqual(res1["table_name"], "table1")

        # Case-insensitive duplicate on same sheet raises ValidationError
        with self.assertRaises(ValidationError):
            create_excel_table(
                self.sample_workbook,
                range_string="A1:C4",
                table_name="Table1",
                sheet_name="Data",
            )

        # Case-insensitive duplicate on another sheet raises ValidationError
        with self.assertRaises(ValidationError):
            create_excel_table(
                self.sample_workbook,
                range_string="A1:B2",
                table_name="TABLE1",
                sheet_name="Other",
            )

        # Auto-naming skips existing lowercase "table1" and picks "Table2"
        res_auto = create_excel_table(
            self.sample_workbook,
            range_string="A1:B2",
            table_name=None,
            sheet_name="Other",
        )
        self.assertEqual(res_auto["table_name"], "Table2")

    def test_dimension_range_and_format_validation_branches(self) -> None:
        # Dimension argument validation
        with self.assertRaises(ValidationError):
            insert_worksheet_dimension(self.sample_workbook, dimension="row", idx=0)
        with self.assertRaises(ValidationError):
            insert_worksheet_dimension(
                self.sample_workbook, dimension="row", idx=1, amount=0
            )
        with self.assertRaises(ValidationError):
            insert_worksheet_dimension(
                self.sample_workbook,
                dimension="sheet",  # type: ignore[arg-type]
                idx=1,
            )
        with self.assertRaises(ValidationError):
            insert_worksheet_dimension(
                self.sample_workbook,
                dimension="row",
                idx=1,
                amount=MAX_DIMENSION_AMOUNT + 1,
            )
        with self.assertRaises(ValidationError):
            insert_worksheet_dimension(
                self.sample_workbook,
                dimension="column",
                idx=MAX_EXCEL_COLS + 1,
            )

        # Invalid and unbounded range specifications
        with self.assertRaises(ValidationError):
            sort_worksheet_range(
                self.sample_workbook, range_string="NOT_A_RANGE", key_column=1
            )
        with self.assertRaises(ValidationError):
            sort_worksheet_range(self.sample_workbook, range_string="A:C", key_column=1)

        # format_worksheet_properties boolean auto_filter and clearing freeze_panes
        res_on = format_worksheet_properties(
            self.sample_workbook,
            sheet_name="Data",
            freeze_panes="",
            auto_filter=True,
            show_grid_lines=False,
        )
        self.assertIsNone(res_on["properties_updated"]["freeze_panes"])
        self.assertEqual(res_on["properties_updated"]["auto_filter"], "A1:C4")
        self.assertFalse(res_on["properties_updated"]["show_grid_lines"])

        res_off = format_worksheet_properties(
            self.sample_workbook,
            sheet_name="Data",
            auto_filter=False,
        )
        self.assertIsNone(res_off["properties_updated"]["auto_filter"])


if __name__ == "__main__":
    unittest.main()
