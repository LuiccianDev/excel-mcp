"""Unit tests for search and profiling tools and operations."""

from __future__ import annotations

import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

from excel_mcp.core import search as search_module
from excel_mcp.core.search import (
    _has_nested_quantifier,
    find_cells_in_workbook,
    profile_worksheet,
)
from excel_mcp.exceptions.exception_core import ValidationError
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

    def test_static_regex_evasions_rejected(self) -> None:
        evasion_patterns = (
            # Backreferences (numeric and named)
            r"(a+)\1",
            r"(?P<x>a+)(?P=x)",
            r"(a+)\g<1>",
            r"(?P<x>a+)\k<x>",
            # Bounded quantifiers (nested, high upper bound, {,n})
            r"(a{1,5}){1,5}",
            r"(a+){1,5}",
            r"a{1,50}a{1,50}",
            r"a{,50}a+",
            r"a{1,500}",
            # Optional quantifiers and chains
            r"(a?)+$",
            r"((a?)+)$",
            r"(a?){2,5}",
            "a?" * 15 + "a" * 15,
            r"a+(?:b)?a+",
            # Non-adjacent unbounded quantifiers
            r".*x.*b",
            r"a+ba+ba+b",
            r".*x.*x.*b",
            r"a+.*b",
        )
        for bad_pattern in evasion_patterns:
            with self.subTest(pattern=bad_pattern):
                self.assertTrue(_has_nested_quantifier(bad_pattern))
                with self.assertRaises(ValidationError):
                    find_cells_in_workbook(
                        self.sample_workbook, query=bad_pattern, use_regex=True
                    )

    def test_safe_regex_patterns_allowed(self) -> None:
        safe_patterns = (
            r"^\d+-\d+$",
            r"^[A-Z][a-z]+ [A-Z][a-z]+$",
            r"^\d{4}-\d{2}-\d{2}$",
            r"^(?:foo)?bar$",
            r"^.*Alice$",
            r"(?i)^alice",
            r"(?#comment)^Alice",
            r"\\1",
            r"[a-z\1]+",
            r"a+?",
        )
        for pattern in safe_patterns:
            with self.subTest(pattern=pattern):
                self.assertFalse(_has_nested_quantifier(pattern))

    def test_find_cells_long_cell_text_truncation(self) -> None:
        long_wb_path = str(Path(self.temp_dir.name) / "long_cell.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Long"
        ws["A1"] = "PREFIX_" + ("x" * 200) + "_TAIL_NEEDLE"
        wb.save(long_wb_path)
        wb.close()

        with patch.object(search_module, "MAX_SEARCH_CELL_TEXT_LENGTH", 50):
            # Needle past truncation cap is not matched, and scan_truncated is flagged
            res_tail = find_cells_in_workbook(
                long_wb_path, query=r"TAIL_NEEDLE", use_regex=True
            )
            self.assertEqual(res_tail["total_matches"], 0)
            self.assertTrue(res_tail.get("scan_truncated"))

            # Prefix within cap still matches, and scan_truncated is flagged
            res_prefix = find_cells_in_workbook(
                long_wb_path, query=r"^PREFIX_", use_regex=True
            )
            self.assertEqual(res_prefix["total_matches"], 1)
            self.assertTrue(res_prefix.get("scan_truncated"))

            # Literal search remains unaffected
            res_literal = find_cells_in_workbook(
                long_wb_path, query="TAIL_NEEDLE", use_regex=False
            )
            self.assertEqual(res_literal["total_matches"], 1)
            self.assertNotIn("scan_truncated", res_literal)

    def test_find_cells_regex_per_cell_timeout(self) -> None:
        timeout_wb_path = str(Path(self.temp_dir.name) / "timeout_cell.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Slow"
        ws["A1"] = ("a" * 50) + "!"
        wb.save(timeout_wb_path)
        wb.close()

        # Bypass static guard to verify the regex engine timeout acts as defense-in-depth
        with (
            patch.object(search_module, "_has_nested_quantifier", return_value=False),
            patch.object(search_module, "PER_CELL_REGEX_TIMEOUT_SECONDS", 0.01),
        ):
            with self.assertRaisesRegex(ValidationError, "timed out"):
                find_cells_in_workbook(
                    timeout_wb_path, query=r"(a|aa)+$", use_regex=True
                )

    def test_find_cells_wall_time_budget_truncates(self) -> None:
        monotonic_values = iter([100.0, 100.0, 200.0])
        with (
            patch.object(search_module, "MAX_SEARCH_WALL_TIME_SECONDS", 1.0),
            patch.object(
                search_module.time,
                "monotonic",
                side_effect=lambda: next(monotonic_values, 200.0),
            ),
        ):
            res = find_cells_in_workbook(self.sample_workbook, query="Diana")
            self.assertTrue(res.get("scan_truncated"))
            self.assertFalse(res["limit_reached"])
            self.assertEqual(res["total_matches"], 0)


if __name__ == "__main__":
    unittest.main()
