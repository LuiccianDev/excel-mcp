"""Unit tests for search and profiling tools and operations."""

from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

from excel_mcp.core.search import find_cells_in_workbook, profile_worksheet
from excel_mcp.tools.analysis_tools import find_cells, profile_sheet


class TestSearchAndProfileOperations(unittest.TestCase):
    """Test suite for cell discovery and worksheet profiling."""

    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory()
        self.sample_workbook = str(Path(self.temp_dir.name) / "test_analysis.xlsx")

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Employees"
        ws.append(["Name", "Department", "Salary", "Active"])
        ws.append(["Alice Smith", "Engineering", 120000, True])
        ws.append(["Bob Jones", "Marketing", 95000, False])
        ws.append(["Charlie Brown", "Engineering", 110000, True])
        ws.append(["Diana Prince", "Finance", None, True])

        ws2 = wb.create_sheet(title="Summary")
        ws2.append(["Metric", "Formula"])
        ws2.append(["Avg Salary", "=AVERAGE(Employees!C2:C4)"])

        wb.save(self.sample_workbook)
        wb.close()

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    def test_find_cells_substring_and_case(self) -> None:
        # Case-insensitive substring search
        res = find_cells_in_workbook(self.sample_workbook, query="engineering")
        self.assertEqual(res["total_matches"], 2)
        cells = [m["cell"] for m in res["matches"]]
        self.assertIn("B2", cells)
        self.assertIn("B4", cells)

        # Case-sensitive search
        res_cs = find_cells_in_workbook(
            self.sample_workbook, query="engineering", match_case=True
        )
        self.assertEqual(res_cs["total_matches"], 0)

        # Formula detection
        res_formula = find_cells_in_workbook(self.sample_workbook, query="AVERAGE")
        self.assertEqual(res_formula["total_matches"], 1)
        self.assertTrue(res_formula["matches"][0]["is_formula"])
        self.assertEqual(res_formula["matches"][0]["sheet"], "Summary")

    def test_find_cells_regex(self) -> None:
        # All sheets match (4 employee names + "Avg Salary")
        res_all = find_cells_in_workbook(
            self.sample_workbook, query=r"^[A-Z][a-z]+ [A-Z][a-z]+$", use_regex=True
        )
        self.assertEqual(res_all["total_matches"], 5)

        # Scoped to Employees sheet only
        res_emp = find_cells_in_workbook(
            self.sample_workbook,
            query=r"^[A-Z][a-z]+ [A-Z][a-z]+$",
            sheet_name="Employees",
            use_regex=True,
        )
        self.assertEqual(res_emp["total_matches"], 4)

    def test_profile_worksheet(self) -> None:
        res = profile_worksheet(self.sample_workbook, sheet_name="Employees")
        self.assertEqual(res["total_columns"], 4)
        self.assertEqual(res["sampled_data_rows"], 4)

        cols = {c["header"]: c for c in res["columns"]}
        self.assertEqual(cols["Name"]["detected_type"], "string")
        self.assertEqual(cols["Department"]["detected_type"], "string")
        self.assertEqual(cols["Salary"]["detected_type"], "integer")
        self.assertEqual(cols["Salary"]["min"], 95000)
        self.assertEqual(cols["Salary"]["max"], 120000)
        self.assertEqual(cols["Salary"]["null_count"], 1)
        self.assertEqual(cols["Active"]["detected_type"], "boolean")

    def test_analysis_tools_guards(self) -> None:
        with patch.dict(
            os.environ,
            {"EXCEL_MCP_DIRS": os.path.dirname(self.sample_workbook)},
        ):
            r1 = find_cells(filename=self.sample_workbook, query="Alice")
            self.assertEqual(r1["status"], "success")
            self.assertGreaterEqual(r1["data"]["total_matches"], 1)

            r2 = profile_sheet(filename=self.sample_workbook, sheet_name="Employees")
            self.assertEqual(r2["status"], "success")
            self.assertEqual(len(r2["data"]["columns"]), 4)

    def test_find_cells_zero_readonly_allocations_and_data_type_parity(self) -> None:
        from datetime import date, datetime, time, timedelta

        from openpyxl.cell.read_only import ReadOnlyCell

        typed_path = str(Path(self.temp_dir.name) / "typed_cells.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Types"
        ws["C4"] = "hello-str"
        ws["D4"] = 42
        ws["E4"] = 3.14
        ws["F4"] = True
        ws["G4"] = datetime(2026, 5, 6, 7, 8)
        ws["H4"] = date(2026, 5, 7)
        ws["I4"] = time(9, 10)
        ws["J4"] = timedelta(hours=3)
        ws["K4"] = "=SUM(D4:E4)"
        ws["L4"] = "#DIV/0!"
        wb.save(typed_path)
        wb.close()

        alloc_count = 0
        orig_init = ReadOnlyCell.__init__

        def _counting_init(
            self_cell: ReadOnlyCell, *args: object, **kwargs: object
        ) -> None:
            nonlocal alloc_count
            alloc_count += 1
            orig_init(self_cell, *args, **kwargs)

        with patch.object(ReadOnlyCell, "__init__", _counting_init):
            res_str = find_cells_in_workbook(typed_path, query="hello-str")
            res_int = find_cells_in_workbook(typed_path, query="42", exact_match=True)
            res_float = find_cells_in_workbook(
                typed_path, query="3.14", exact_match=True
            )
            res_bool = find_cells_in_workbook(
                typed_path, query="True", exact_match=True
            )
            res_dt = find_cells_in_workbook(typed_path, query="2026-05-06")
            res_date = find_cells_in_workbook(typed_path, query="2026-05-07")
            res_time = find_cells_in_workbook(typed_path, query="09:10:00")
            res_td = find_cells_in_workbook(typed_path, query="3:00:00")
            res_formula = find_cells_in_workbook(typed_path, query="=SUM")
            res_err = find_cells_in_workbook(typed_path, query="#DIV/0!")

        self.assertEqual(alloc_count, 0)
        self.assertEqual(res_str["matches"][0]["cell"], "C4")
        self.assertEqual(res_str["matches"][0]["data_type"], "s")
        self.assertEqual(res_int["matches"][0]["cell"], "D4")
        self.assertEqual(res_int["matches"][0]["data_type"], "n")
        self.assertEqual(res_float["matches"][0]["cell"], "E4")
        self.assertEqual(res_float["matches"][0]["data_type"], "n")
        self.assertEqual(res_bool["matches"][0]["cell"], "F4")
        self.assertEqual(res_bool["matches"][0]["data_type"], "b")
        self.assertEqual(res_dt["matches"][0]["cell"], "G4")
        self.assertEqual(res_dt["matches"][0]["data_type"], "d")
        self.assertEqual(res_date["matches"][0]["cell"], "H4")
        self.assertEqual(res_date["matches"][0]["data_type"], "d")
        self.assertEqual(res_time["matches"][0]["cell"], "I4")
        self.assertEqual(res_time["matches"][0]["data_type"], "d")
        self.assertEqual(res_td["matches"][0]["cell"], "J4")
        self.assertEqual(res_td["matches"][0]["data_type"], "d")
        self.assertEqual(res_formula["matches"][0]["cell"], "K4")
        self.assertEqual(res_formula["matches"][0]["data_type"], "f")
        self.assertTrue(res_formula["matches"][0]["is_formula"])
        self.assertEqual(res_err["matches"][0]["cell"], "L4")
        self.assertEqual(res_err["matches"][0]["data_type"], "e")

    def test_outline_single_pass_and_unsized_write_only(self) -> None:
        from openpyxl.worksheet._read_only import ReadOnlyWorksheet

        from excel_mcp.core.search import inspect_workbook_outline

        # 1. Verify sized workbook performs at most one iter_rows(values_only=True) per sheet
        iter_calls: list[dict[str, object]] = []
        orig_iter_rows = ReadOnlyWorksheet.iter_rows

        def _tracking_iter_rows(
            self_ws: ReadOnlyWorksheet, *args: object, **kwargs: object
        ) -> object:
            iter_calls.append(dict(kwargs))
            return orig_iter_rows(self_ws, *args, **kwargs)

        with patch.object(ReadOnlyWorksheet, "iter_rows", _tracking_iter_rows):
            sized_outline = inspect_workbook_outline(self.sample_workbook)

        self.assertEqual(sized_outline.sheet_count, 2)
        self.assertEqual(len(iter_calls), 2)
        self.assertTrue(all(call.get("values_only") is True for call in iter_calls))

        # 2. Verify unsized write_only workbook reports headers, bounds, formulas, and cap warning
        unsized_path = str(Path(self.temp_dir.name) / "unsized_outline.xlsx")
        wb = openpyxl.Workbook(write_only=True)
        ws_small = wb.create_sheet("Small")
        ws_small.append(["Dept", "Revenue", "Formula"])
        ws_small.append(["Sales", 100, "=B2*2"])
        ws_small.append(["Ops", 200, "=B3*2"])

        ws_large = wb.create_sheet("Large")
        ws_large.append(["H1", "H2"])
        for row_idx in range(2, 515):
            ws_large.append([row_idx, f"r{row_idx}"])

        wb.create_sheet("Empty")
        wb.save(unsized_path)
        wb.close()

        iter_calls.clear()
        with patch.object(ReadOnlyWorksheet, "iter_rows", _tracking_iter_rows):
            unsized_outline = inspect_workbook_outline(unsized_path)

        self.assertEqual(len(iter_calls), 3)
        self.assertTrue(all(call.get("values_only") is True for call in iter_calls))

        by_name = {s.name: s for s in unsized_outline.sheets}
        small = by_name["Small"]
        self.assertEqual(small.max_row, 3)
        self.assertEqual(small.max_column, 3)
        self.assertEqual(small.dimension, "A1:C3")
        self.assertEqual(small.headers, ["Dept", "Revenue", "Formula"])
        self.assertTrue(small.has_formulas)
        self.assertEqual(small.formula_count, 2)
        self.assertEqual(small.warnings, [])

        large = by_name["Large"]
        self.assertEqual(large.max_row, 500)
        self.assertEqual(large.max_column, 2)
        self.assertEqual(large.dimension, "A1:B500")
        self.assertEqual(large.headers, ["H1", "H2"])
        self.assertEqual(len(large.warnings), 1)
        self.assertIn("capped at 500 rows", large.warnings[0])

        empty = by_name["Empty"]
        self.assertEqual(empty.max_row, 0)
        self.assertEqual(empty.max_column, 0)
        self.assertEqual(empty.headers, [])
        self.assertEqual(unsized_outline.total_cells_populated, 9 + 1000)


if __name__ == "__main__":
    unittest.main()
