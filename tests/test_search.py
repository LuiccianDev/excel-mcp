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

from excel_mcp.core import search as search_module
from excel_mcp.core.builder import build_single_pass_workbook
from excel_mcp.core.search import (
    MAX_FIND_RESULTS,
    _has_nested_quantifier,
    find_cells_in_workbook,
    inspect_workbook_outline,
    profile_worksheet,
)
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.tools.analysis_tools import find_cells, profile_sheet
from excel_mcp.tools.compound_tools import excel_data
from excel_mcp.utils.cell_utils import get_column_letter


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
                target_with_empty_v = f"<f>{formula_text}</f><v />"
                target_plain = f"<f>{formula_text}</f>"
                replacement = f"<f>{formula_text}</f><v>{cached_value}</v>"
                if target_with_empty_v in xml_str:
                    data = xml_str.replace(target_with_empty_v, replacement, 1).encode(
                        "utf-8"
                    )
                else:
                    assert target_plain in xml_str, (
                        f"Formula {target_plain!r} not found in {sheet_xml_path}"
                    )
                    data = xml_str.replace(target_plain, replacement, 1).encode("utf-8")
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
            self.assertEqual(res_tail["returned_matches"], 0)
            self.assertTrue(res_tail.get("scan_truncated"))

            # Prefix within cap still matches, and scan_truncated is flagged
            res_prefix = find_cells_in_workbook(
                long_wb_path, query=r"^PREFIX_", use_regex=True
            )
            self.assertEqual(res_prefix["returned_matches"], 1)
            self.assertTrue(res_prefix.get("scan_truncated"))

            # Literal search remains unaffected
            res_literal = find_cells_in_workbook(
                long_wb_path, query="TAIL_NEEDLE", use_regex=False
            )
            self.assertEqual(res_literal["returned_matches"], 1)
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
            self.assertFalse(res["has_more"])
            self.assertEqual(res["returned_matches"], 0)


if __name__ == "__main__":
    unittest.main()
