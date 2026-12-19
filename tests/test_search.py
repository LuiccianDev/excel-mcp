"""Unit tests for search and profiling tools and operations."""

from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

from excel_mcp.core.builder import build_single_pass_workbook
from excel_mcp.core.search import (
    find_cells_in_workbook,
    inspect_workbook_outline,
    profile_worksheet,
)
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.tools.analysis_tools import find_cells, profile_sheet
from excel_mcp.tools.compound_tools import excel_data
from excel_mcp.utils.cell_utils import get_column_letter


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
            self.assertEqual(r2["data"]["header_row"], 1)

    def test_profile_worksheet_auto_detects_banner_header_row(self) -> None:
        banner_path = str(Path(self.temp_dir.name) / "banner_report.xlsx")
        build_single_pass_workbook(
            filename=banner_path,
            sheets=[
                {
                    "name": "Sales",
                    "title": "Q4 Corporate Sales Report",
                    "headers": ["Region", "Units", "Revenue", "Margin"],
                    "rows": [
                        ["North", 120, 45000.50, 0.28],
                        ["South", 95, 38200.75, 0.31],
                        ["West", 140, 52100.00, 0.25],
                    ],
                }
            ],
        )

        res = profile_worksheet(banner_path, sheet_name="Sales")
        outline = inspect_workbook_outline(banner_path)
        self.assertEqual(res["header_row"], 3)
        self.assertEqual(res["header_row"], outline.sheets[0].header_row)
        self.assertEqual(res["total_columns"], 4)
        self.assertEqual(res["sampled_data_rows"], 3)
        self.assertNotIn("empty_column_count", res)
        self.assertNotIn("empty_columns", res)

        cols = {c["header"]: c for c in res["columns"]}
        self.assertEqual(
            list(cols.keys()),
            ["Region", "Units", "Revenue", "Margin"],
        )
        self.assertEqual(cols["Region"]["detected_type"], "string")
        self.assertEqual(cols["Units"]["detected_type"], "integer")
        self.assertEqual(cols["Revenue"]["detected_type"], "numeric")
        self.assertEqual(cols["Margin"]["detected_type"], "float")

    def test_profile_worksheet_explicit_and_out_of_range_header_row(self) -> None:
        path = str(Path(self.temp_dir.name) / "offset_headers.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Deep"
        ws["A1"] = "Report Cover"
        ws["A8"] = "SKU"
        ws["B8"] = "Price"
        ws["A9"] = "X-100"
        ws["B9"] = 19.99
        ws["A10"] = "X-200"
        ws["B10"] = 29.50
        wb.save(path)
        wb.close()

        res = profile_worksheet(path, sheet_name="Deep", header_row=8)
        self.assertEqual(res["header_row"], 8)
        self.assertEqual(res["total_columns"], 2)
        self.assertEqual(res["sampled_data_rows"], 2)
        cols = {c["header"]: c for c in res["columns"]}
        self.assertEqual(cols["SKU"]["detected_type"], "string")
        self.assertEqual(cols["Price"]["detected_type"], "float")

        beyond = profile_worksheet(path, sheet_name="Deep", header_row=50)
        self.assertEqual(
            beyond,
            {
                "sheet_name": "Deep",
                "header_row": None,
                "total_columns": 0,
                "sampled_data_rows": 0,
                "columns": [],
            },
        )

    def test_profile_worksheet_omits_empty_columns_by_default(self) -> None:
        path = str(Path(self.temp_dir.name) / "wide_empty.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Wide"

        empty_indices = set(range(4, 61, 4))  # 15 empty columns out of 60
        headers = [f"Col_{i}" for i in range(1, 61)]
        ws.append(headers)
        for r in range(1, 4):
            ws.append([None if i in empty_indices else r * i for i in range(1, 61)])
        wb.save(path)
        wb.close()

        expected_empty_letters = [get_column_letter(i) for i in sorted(empty_indices)]

        compact = profile_worksheet(path, sheet_name="Wide")
        self.assertEqual(compact["header_row"], 1)
        self.assertEqual(compact["total_columns"], 60)
        self.assertEqual(len(compact["columns"]), 45)
        self.assertEqual(compact["empty_column_count"], 15)
        self.assertEqual(compact["empty_columns"], expected_empty_letters)
        self.assertTrue(all(c["detected_type"] != "empty" for c in compact["columns"]))

        full = profile_worksheet(path, sheet_name="Wide", include_empty_columns=True)
        self.assertEqual(full["total_columns"], 60)
        self.assertEqual(len(full["columns"]), 60)
        self.assertNotIn("empty_column_count", full)
        self.assertNotIn("empty_columns", full)
        empty_in_full = [
            c["column"] for c in full["columns"] if c["detected_type"] == "empty"
        ]
        self.assertEqual(empty_in_full, expected_empty_letters)

    def test_profile_worksheet_truncates_long_samples(self) -> None:
        path = str(Path(self.temp_dir.name) / "long_samples.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Notes"
        ws.append(["ID", "Description"])
        ws.append([1, "A" * 1200])
        ws.append([2, "Short note"])
        wb.save(path)
        wb.close()

        default_res = profile_worksheet(path, sheet_name="Notes")
        desc_col = {c["header"]: c for c in default_res["columns"]}["Description"]
        long_samples = [s for s in desc_col["samples"] if s.startswith("A")]
        self.assertEqual(len(long_samples), 1)
        self.assertEqual(len(long_samples[0]), 80)
        self.assertTrue(long_samples[0].endswith("..."))
        self.assertIn("Short note", desc_col["samples"])

        custom_res = profile_worksheet(path, sheet_name="Notes", max_sample_chars=20)
        desc_custom = {c["header"]: c for c in custom_res["columns"]}["Description"]
        for sample in desc_custom["samples"]:
            self.assertLessEqual(len(sample), 20)
        self.assertIn("A" * 17 + "...", desc_custom["samples"])

        tiny_res = profile_worksheet(path, sheet_name="Notes", max_sample_chars=3)
        desc_tiny = {c["header"]: c for c in tiny_res["columns"]}["Description"]
        for sample in desc_tiny["samples"]:
            self.assertLessEqual(len(sample), 3)

    def test_profile_worksheet_empty_sheet_unified_schema(self) -> None:
        path = str(Path(self.temp_dir.name) / "empty_sheet.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Blank"
        wb.save(path)
        wb.close()

        empty_res = profile_worksheet(path, sheet_name="Blank")
        populated_res = profile_worksheet(self.sample_workbook, sheet_name="Employees")
        self.assertEqual(
            empty_res,
            {
                "sheet_name": "Blank",
                "header_row": None,
                "total_columns": 0,
                "sampled_data_rows": 0,
                "columns": [],
            },
        )
        self.assertEqual(set(empty_res.keys()), set(populated_res.keys()))

    def test_profile_worksheet_validation_errors(self) -> None:
        for invalid in (0, -1, True, False):
            with self.assertRaises(ValidationError):
                profile_worksheet(
                    self.sample_workbook,
                    sheet_name="Employees",
                    header_row=invalid,  # type: ignore[arg-type]
                )
            with self.assertRaises(ValidationError):
                profile_worksheet(
                    self.sample_workbook,
                    sheet_name="Employees",
                    max_sample_chars=invalid,  # type: ignore[arg-type]
                )

    def test_profile_sheet_tool_and_compound_params_forwarding(self) -> None:
        path = str(Path(self.temp_dir.name) / "tool_forward.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Report"
        ws["A1"] = "Title"
        ws["A3"] = "Item"
        ws["B3"] = "BlankCol"
        ws["C3"] = "Notes"
        ws["A4"] = "Widget"
        ws["B4"] = None
        ws["C4"] = "Z" * 200
        wb.save(path)
        wb.close()

        with patch.dict(os.environ, {"EXCEL_MCP_DIRS": self.temp_dir.name}):
            direct = profile_sheet(
                filename=path,
                sheet_name="Report",
                header_row=3,
                max_sample_chars=15,
                include_empty_columns=True,
            )
            self.assertEqual(direct["status"], "success")
            self.assertEqual(direct["data"]["header_row"], 3)
            self.assertEqual(len(direct["data"]["columns"]), 3)
            notes_col = {c["header"]: c for c in direct["data"]["columns"]}["Notes"]
            self.assertEqual(notes_col["samples"], ["Z" * 12 + "..."])

            via_compound = excel_data(
                action="profile_sheet",
                filename=path,
                params={
                    "sheet_name": "Report",
                    "max_sample_chars": 12,
                    "include_empty_columns": False,
                },
            )
            self.assertEqual(via_compound["status"], "success")
            self.assertEqual(via_compound["data"]["header_row"], 3)
            self.assertEqual(via_compound["data"]["empty_column_count"], 1)
            self.assertEqual(via_compound["data"]["empty_columns"], ["B"])
            notes_compound = {c["header"]: c for c in via_compound["data"]["columns"]}[
                "Notes"
            ]
            self.assertEqual(notes_compound["samples"], ["Z" * 9 + "..."])


if __name__ == "__main__":
    unittest.main()
