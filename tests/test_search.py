"""Unit tests for search and profiling tools and operations."""

from __future__ import annotations

import json
import os
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

import openpyxl

from excel_mcp.core.search import (
    MAX_FIND_RESULTS,
    find_cells_in_workbook,
    profile_worksheet,
)
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.tools.analysis_tools import find_cells, profile_sheet


def _inject_cached_formula_value(
    xlsx_path: str, sheet_xml_path: str, formula_text: str, cached_value: str
) -> None:
    """Inject a cached <v> element into a formula cell in an .xlsx archive."""
    src = Path(xlsx_path)
    tmp = src.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(tmp, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == sheet_xml_path:
                xml_str = data.decode("utf-8")
                target = f"<f>{formula_text}</f>"
                replacement = f"<f>{formula_text}</f><v>{cached_value}</v>"
                assert target in xml_str, (
                    f"Formula {target!r} not found in {sheet_xml_path}"
                )
                data = xml_str.replace(target, replacement, 1).encode("utf-8")
            zout.writestr(item, data)
    tmp.replace(src)


class TestSearchAndProfileOperations(unittest.TestCase):
    """Test suite for cell discovery and worksheet profiling."""

    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory()
        self.sample_workbook = str(Path(self.temp_dir.name) / "test_analysis.xlsx")

        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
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
        # Case-insensitive substring search with compact sheet-grouped output
        res = find_cells_in_workbook(self.sample_workbook, query="engineering")
        self.assertEqual(res["returned_matches"], 2)
        self.assertEqual(res["offset"], 0)
        self.assertFalse(res["has_more"])
        self.assertNotIn("next_offset", res)
        self.assertNotIn("total_matches", res)
        self.assertEqual(list(res["matches_by_sheet"].keys()), ["Employees"])

        entries = res["matches_by_sheet"]["Employees"]
        self.assertEqual([m["cell"] for m in entries], ["B2", "B4"])
        for entry in entries:
            self.assertEqual(set(entry.keys()), {"cell", "value"})

        # Case-sensitive search
        res_cs = find_cells_in_workbook(
            self.sample_workbook, query="engineering", match_case=True
        )
        self.assertEqual(res_cs["returned_matches"], 0)
        self.assertEqual(res_cs["matches_by_sheet"], {})
        self.assertFalse(res_cs["has_more"])

        # Formula detection adds is_formula: True only on formula cells
        res_formula = find_cells_in_workbook(self.sample_workbook, query="AVERAGE")
        self.assertEqual(res_formula["returned_matches"], 1)
        summary_matches = res_formula["matches_by_sheet"]["Summary"]
        self.assertEqual(len(summary_matches), 1)
        self.assertTrue(summary_matches[0]["is_formula"])
        self.assertEqual(summary_matches[0]["cell"], "B2")
        self.assertNotIn("data_type", summary_matches[0])
        self.assertNotIn("sheet", summary_matches[0])

    def test_find_cells_include_metadata(self) -> None:
        res = find_cells_in_workbook(
            self.sample_workbook, query="Engineering", include_metadata=True
        )
        entries = res["matches_by_sheet"]["Employees"]
        self.assertEqual(len(entries), 2)
        for entry in entries:
            self.assertEqual(
                set(entry.keys()), {"cell", "value", "is_formula", "data_type"}
            )
            self.assertFalse(entry["is_formula"])
            self.assertEqual(entry["data_type"], "s")

        res_formula = find_cells_in_workbook(
            self.sample_workbook, query="AVERAGE", include_metadata=True
        )
        formula_entry = res_formula["matches_by_sheet"]["Summary"][0]
        self.assertTrue(formula_entry["is_formula"])
        self.assertEqual(formula_entry["data_type"], "f")

    def test_find_cells_regex(self) -> None:
        # All sheets match (4 employee names + "Avg Salary")
        res_all = find_cells_in_workbook(
            self.sample_workbook, query=r"^[A-Z][a-z]+ [A-Z][a-z]+$", use_regex=True
        )
        self.assertEqual(res_all["returned_matches"], 5)
        self.assertEqual(len(res_all["matches_by_sheet"]["Employees"]), 4)
        self.assertEqual(len(res_all["matches_by_sheet"]["Summary"]), 1)

        # Scoped to Employees sheet only
        res_emp = find_cells_in_workbook(
            self.sample_workbook,
            query=r"^[A-Z][a-z]+ [A-Z][a-z]+$",
            sheet_name="Employees",
            use_regex=True,
        )
        self.assertEqual(res_emp["returned_matches"], 4)
        self.assertEqual(list(res_emp["matches_by_sheet"].keys()), ["Employees"])

    def test_find_cells_value_truncation(self) -> None:
        long_wb = str(Path(self.temp_dir.name) / "long_text.xlsx")
        long_text = "Item description: " + ("x" * 120) + " TAIL_MARKER"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Notes"
        ws.append(["Short Item", long_text])
        wb.save(long_wb)
        wb.close()

        # Default truncation at 80 chars, matching still works on tail marker
        res_tail = find_cells_in_workbook(long_wb, query="TAIL_MARKER")
        self.assertEqual(res_tail["returned_matches"], 1)
        entry = res_tail["matches_by_sheet"]["Notes"][0]
        self.assertTrue(entry["truncated"])
        self.assertEqual(len(entry["value"]), 80)
        self.assertTrue(entry["value"].endswith("..."))

        # Short value has no truncated key
        res_short = find_cells_in_workbook(long_wb, query="Short Item")
        short_entry = res_short["matches_by_sheet"]["Notes"][0]
        self.assertNotIn("truncated", short_entry)
        self.assertEqual(short_entry["value"], "Short Item")

        # Disable truncation with max_value_chars=None
        res_full = find_cells_in_workbook(
            long_wb, query="TAIL_MARKER", max_value_chars=None
        )
        full_entry = res_full["matches_by_sheet"]["Notes"][0]
        self.assertNotIn("truncated", full_entry)
        self.assertEqual(full_entry["value"], long_text)

        # Small max_value_chars <= 3
        res_tiny = find_cells_in_workbook(
            long_wb, query="Short Item", max_value_chars=3
        )
        tiny_entry = res_tiny["matches_by_sheet"]["Notes"][0]
        self.assertTrue(tiny_entry["truncated"])
        self.assertEqual(tiny_entry["value"], "Sho")

    def test_find_cells_pagination_1000_matches_and_token_savings(self) -> None:
        bench_wb = str(Path(self.temp_dir.name) / "sales_bench.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Sales"
        ws.append(["Description"])
        for idx in range(1, 1001):
            ws.append([f"Item {idx:04d}"])
        wb.save(bench_wb)
        wb.close()

        # Paginate through all 1,000 matches in pages of 100
        seen_cells: list[str] = []
        offset = 0
        pages = 0
        first_page: dict[str, object] | None = None

        while True:
            page = find_cells_in_workbook(
                bench_wb, query="Item", max_results=100, offset=offset
            )
            if first_page is None:
                first_page = page
            pages += 1
            self.assertEqual(page["offset"], offset)
            sheet_entries = page["matches_by_sheet"].get("Sales", [])
            self.assertEqual(page["returned_matches"], len(sheet_entries))
            seen_cells.extend(m["cell"] for m in sheet_entries)

            if page["has_more"]:
                self.assertEqual(page["next_offset"], offset + page["returned_matches"])
                offset = page["next_offset"]
            else:
                self.assertNotIn("next_offset", page)
                break

        self.assertEqual(pages, 10)
        self.assertEqual(len(seen_cells), 1000)
        self.assertEqual(len(set(seen_cells)), 1000)
        self.assertEqual(seen_cells[0], "A2")
        self.assertEqual(seen_cells[-1], "A1001")

        # Verify compact payload token budget (<2,000 tokens) and >56% savings vs legacy 5-key flat format
        assert first_page is not None
        compact_json = json.dumps(first_page)
        legacy_payload = {
            "total_matches": 100,
            "matches": [
                {
                    "sheet": "Sales",
                    "cell": f"A{idx + 1}",
                    "value": f"Item {idx:04d}",
                    "is_formula": False,
                    "data_type": "s",
                }
                for idx in range(1, 101)
            ],
            "limit_reached": True,
        }
        legacy_json = json.dumps(legacy_payload)
        approx_tokens = len(compact_json) / 4
        reduction_ratio = 1.0 - (len(compact_json) / len(legacy_json))
        self.assertLess(approx_tokens, 2000)
        self.assertGreaterEqual(reduction_ratio, 0.56)

        # Out-of-range offset returns empty with has_more=False
        beyond = find_cells_in_workbook(
            bench_wb, query="Item", max_results=100, offset=1000
        )
        self.assertEqual(beyond["returned_matches"], 0)
        self.assertEqual(beyond["matches_by_sheet"], {})
        self.assertFalse(beyond["has_more"])
        self.assertNotIn("next_offset", beyond)

    def test_find_cells_search_values_cached_formula(self) -> None:
        _inject_cached_formula_value(
            self.sample_workbook,
            "xl/worksheets/sheet2.xml",
            "AVERAGE(Employees!C2:C4)",
            "108333.33",
        )

        # Default search_values=False matches raw formula text, not cached value
        raw_formula = find_cells_in_workbook(
            self.sample_workbook, query="AVERAGE", search_values=False
        )
        self.assertEqual(raw_formula["returned_matches"], 1)
        self.assertTrue(raw_formula["matches_by_sheet"]["Summary"][0]["is_formula"])

        raw_cached = find_cells_in_workbook(
            self.sample_workbook, query="108333", search_values=False
        )
        self.assertEqual(raw_cached["returned_matches"], 0)

        # search_values=True matches cached numeric result, not formula text
        val_cached = find_cells_in_workbook(
            self.sample_workbook, query="108333", search_values=True
        )
        self.assertEqual(val_cached["returned_matches"], 1)
        cached_entry = val_cached["matches_by_sheet"]["Summary"][0]
        self.assertEqual(cached_entry["cell"], "B2")
        self.assertAlmostEqual(cached_entry["value"], 108333.33)
        self.assertNotIn("is_formula", cached_entry)

        val_formula = find_cells_in_workbook(
            self.sample_workbook, query="AVERAGE", search_values=True
        )
        self.assertEqual(val_formula["returned_matches"], 0)

    def test_find_cells_validation_and_empty_query(self) -> None:
        with self.assertRaises(ValidationError):
            find_cells_in_workbook(
                self.sample_workbook, query="Alice", max_results=MAX_FIND_RESULTS + 1
            )
        with self.assertRaises(ValidationError):
            find_cells_in_workbook(self.sample_workbook, query="Alice", offset=-1)
        with self.assertRaises(ValidationError):
            find_cells_in_workbook(self.sample_workbook, query="Alice", offset=True)
        with self.assertRaises(ValidationError):
            find_cells_in_workbook(
                self.sample_workbook, query="Alice", max_value_chars=0
            )
        with self.assertRaises(ValidationError):
            find_cells_in_workbook(
                self.sample_workbook, query="Alice", max_value_chars=True
            )

        empty = find_cells_in_workbook(self.sample_workbook, query="", offset=5)
        self.assertEqual(
            empty,
            {
                "matches_by_sheet": {},
                "returned_matches": 0,
                "offset": 5,
                "has_more": False,
            },
        )

        missing = str(Path(self.temp_dir.name) / "missing.xlsx")
        with self.assertRaises(FileNotFoundError):
            find_cells_in_workbook(missing, query="")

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
            r1 = find_cells(
                filename=self.sample_workbook,
                query="Engineering",
                max_results=1,
                offset=0,
                include_metadata=True,
                max_value_chars=50,
                search_values=False,
            )
            self.assertEqual(r1["status"], "success")
            self.assertEqual(r1["data"]["returned_matches"], 1)
            self.assertTrue(r1["data"]["has_more"])
            self.assertEqual(r1["data"]["next_offset"], 1)
            self.assertIn("data_type", r1["data"]["matches_by_sheet"]["Employees"][0])

            r2 = profile_sheet(filename=self.sample_workbook, sheet_name="Employees")
            self.assertEqual(r2["status"], "success")
            self.assertEqual(len(r2["data"]["columns"]), 4)


if __name__ == "__main__":
    unittest.main()
