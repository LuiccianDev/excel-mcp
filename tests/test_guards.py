"""Tests for tool_guard execution decorator."""

from __future__ import annotations

import asyncio
import unittest

from excel_mcp.exceptions.exception_core import SheetNotFoundError, ValidationError
from excel_mcp.utils.guards import tool_guard


class TestToolGuard(unittest.TestCase):
    """Test suite for tool_guard error handling decorator."""

    def test_sync_success(self) -> None:
        """Verify successful synchronous tool execution."""

        @tool_guard()
        def sample_tool(val: int) -> dict[str, str]:
            return {"status": "success", "result": str(val * 2)}

        res = sample_tool(5)
        self.assertEqual(res["status"], "success")
        self.assertEqual(res["result"], "10")

    def test_sync_exception_handling(self) -> None:
        """Verify synchronous exception translation into structured dict."""

        @tool_guard(tool_name="test_sheet_tool")
        def failing_tool(filename: str) -> None:
            raise SheetNotFoundError(f"Missing sheet in {filename}")

        res = failing_tool(filename="sample.xlsx")
        self.assertEqual(res["status"], "error")
        self.assertEqual(res["operation"], "test_sheet_tool")
        self.assertEqual(res["filename"], "sample.xlsx")
        self.assertEqual(res["error_type"], "SheetNotFoundError")
        self.assertIn("Missing sheet", res["message"])

    def test_async_success(self) -> None:
        """Verify successful asynchronous tool execution."""

        @tool_guard()
        async def async_tool(x: int) -> dict[str, int]:
            await asyncio.sleep(0.001)
            return {"status": "success", "computed": x + 1}

        res = asyncio.run(async_tool(9))
        self.assertEqual(res["status"], "success")
        self.assertEqual(res["computed"], 10)

    def test_async_exception_handling(self) -> None:
        """Verify asynchronous exception translation into structured dict."""

        @tool_guard()
        async def async_failing_tool(file_path: str) -> None:
            await asyncio.sleep(0.001)
            raise ValidationError("Invalid input range")

        res = asyncio.run(async_failing_tool(file_path="/data/test.xlsx"))
        self.assertEqual(res["status"], "error")
        self.assertEqual(res["filename"], "test.xlsx")
        self.assertEqual(res["error_type"], "ValidationError")
        self.assertIn("Invalid input range", res["message"])

    def test_guarded_legacy_tool_modules_return_structured_error(self) -> None:
        """Verify guarded tool functions convert real core errors via @tool_guard."""
        import os
        from pathlib import Path
        import tempfile
        from unittest.mock import patch

        import openpyxl

        from excel_mcp.tools.format_tools import delete_worksheet
        from excel_mcp.tools.formulas_excel_tools import apply_formula_excel

        with tempfile.TemporaryDirectory() as tmp_dir:
            sample_path = Path(tmp_dir) / "sample.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            assert ws is not None
            ws.title = "Sheet1"
            wb.save(sample_path)
            wb.close()

            with patch.dict(os.environ, {"EXCEL_MCP_DIRS": tmp_dir}):
                res = delete_worksheet(filename=str(sample_path), sheet_name="Missing")
                res2 = apply_formula_excel(
                    filename=str(sample_path),
                    sheet_name="Missing",
                    cell="A1",
                    formula="=1+1",
                )

            self.assertEqual(res["status"], "error")
            self.assertEqual(res["error_type"], "SheetNotFoundError")
            self.assertEqual(res["operation"], "delete_worksheet")
            self.assertEqual(res["filename"], "sample.xlsx")
            self.assertNotIn(tmp_dir, str(res["filename"]))

            self.assertEqual(res2["status"], "error")
            self.assertEqual(res2["error_type"], "ValidationError")
            self.assertEqual(res2["operation"], "apply_formula_excel")
            self.assertEqual(res2["filename"], "sample.xlsx")
            self.assertNotIn(tmp_dir, str(res2["filename"]))

    def test_exception_tool_sanitizes_host_paths_and_escapes_log_newlines(self) -> None:
        """Verify ExceptionTool redacts host paths in responses and escapes control chars in logs."""
        import os
        from pathlib import Path
        import tempfile
        from unittest.mock import patch

        from excel_mcp.exceptions.exception_tools import ExceptionTool

        with tempfile.TemporaryDirectory() as tmp_dir:
            allowed_dir = Path(tmp_dir) / "allowed_root"
            nested_dir = allowed_dir / "reports"
            nested_dir.mkdir(parents=True)
            nested_file = nested_dir / "q1.xlsx"
            outside_file = Path(tmp_dir) / "secret" / "hidden.xlsx"

            with patch.dict(os.environ, {"EXCEL_MCP_DIRS": str(allowed_dir)}):
                with self.assertLogs(
                    "excel_mcp.exceptions.exception_tools", level="ERROR"
                ) as cm:
                    res_inside = ExceptionTool.handle_error(
                        OSError(f"Failed reading '{nested_file}'\nFORGED LOG\r\tENTRY"),
                        filename=str(nested_file),
                        operation="read\nop",
                    )
                    res_outside = ExceptionTool.handle_error(
                        PermissionError(f"Denied access to {outside_file}"),
                        filename=str(outside_file),
                        operation="write_op",
                    )

            self.assertEqual(res_inside["filename"], "reports/q1.xlsx")
            self.assertNotIn(str(allowed_dir), res_inside["message"])
            self.assertNotIn(tmp_dir, res_inside["message"])
            self.assertIn("reports/q1.xlsx", res_inside["message"])

            self.assertEqual(res_outside["filename"], "hidden.xlsx")
            self.assertNotIn(tmp_dir, res_outside["message"])
            self.assertIn("hidden.xlsx", res_outside["message"])

            first_log_line = cm.records[0].getMessage()
            self.assertNotIn("\n", first_log_line)
            self.assertNotIn("\r", first_log_line)
            self.assertNotIn("\t", first_log_line)
            self.assertIn(r"\n", first_log_line)
            self.assertIn(r"\r", first_log_line)
            self.assertIn(r"\t", first_log_line)

    def test_check_resolved_access_omits_host_paths(self) -> None:
        """Verify _check_resolved_access never exposes absolute host paths."""
        from pathlib import Path
        import tempfile
        from unittest.mock import patch

        from excel_mcp.utils.guards import _check_resolved_access

        with tempfile.TemporaryDirectory() as tmp_dir:
            root = Path(tmp_dir)
            subdir = root / "folder.xlsx"
            subdir.mkdir()
            target_file = root / "locked.xlsx"
            target_file.write_text("x", encoding="utf-8")
            missing_file = root / "nested" / "new.xlsx"

            with self.assertRaises(PermissionError) as dir_ctx:
                _check_resolved_access(subdir, read_only=True, create_dirs=False)
            self.assertNotIn(tmp_dir, str(dir_ctx.exception))
            self.assertIn("folder.xlsx", str(dir_ctx.exception))

            with patch("os.access", return_value=False):
                with self.assertRaises(PermissionError) as read_ctx:
                    _check_resolved_access(
                        target_file, read_only=True, create_dirs=False
                    )
                self.assertNotIn(tmp_dir, str(read_ctx.exception))
                self.assertIn("locked.xlsx", str(read_ctx.exception))

                with self.assertRaises(PermissionError) as write_ctx:
                    _check_resolved_access(
                        target_file, read_only=False, create_dirs=False
                    )
                self.assertNotIn(tmp_dir, str(write_ctx.exception))
                self.assertIn("locked.xlsx", str(write_ctx.exception))

                with self.assertRaises(PermissionError) as ancestor_ctx:
                    _check_resolved_access(
                        missing_file, read_only=False, create_dirs=False
                    )
                self.assertNotIn(tmp_dir, str(ancestor_ctx.exception))

    def test_path_rejection_returns_error_and_logs_metric_in_full_and_compound(
        self,
    ) -> None:
        """Verify path rejections return PermissionError payloads and emit error metrics."""
        import json
        import os
        from pathlib import Path
        import tempfile
        from unittest.mock import patch

        from excel_mcp.tools.compound_tools import excel_data
        from excel_mcp.tools.content_tools import read_data_from_excel

        with tempfile.TemporaryDirectory() as tmp_dir:
            allowed_dir = Path(tmp_dir) / "allowed"
            allowed_dir.mkdir()
            metrics_path = Path(tmp_dir) / "metrics.jsonl"

            with patch.dict(
                os.environ,
                {
                    "EXCEL_MCP_DIRS": str(allowed_dir),
                    "EXCEL_MCP_METRICS_LOG": str(metrics_path),
                },
            ):
                full_res = read_data_from_excel(
                    filename="../outside.xlsx", sheet_name="Sheet1"
                )
                compound_res = excel_data(
                    "read",
                    "../outside.xlsx",
                    {"sheet_name": "Sheet1"},
                )

            self.assertEqual(full_res["status"], "error")
            self.assertEqual(full_res["error_type"], "PermissionError")
            self.assertEqual(full_res["operation"], "read_data_from_excel")

            self.assertEqual(compound_res["status"], "error")
            self.assertEqual(compound_res["error_type"], "PermissionError")
            self.assertEqual(compound_res["operation"], "read_data_from_excel")

            records = [
                json.loads(line)
                for line in metrics_path.read_text(encoding="utf-8").splitlines()
                if line.strip()
            ]
            self.assertGreaterEqual(len(records), 2)
            self.assertTrue(all(r["status"] == "error" for r in records))
            self.assertTrue(all(r["error_type"] == "PermissionError" for r in records))

    def test_src_modules_and_functions_respect_size_limits(self) -> None:
        """Verify all src/excel_mcp modules stay <=600 lines and functions <=150 lines."""
        import ast
        from pathlib import Path

        src_root = Path(__file__).resolve().parents[1] / "src" / "excel_mcp"
        oversized_modules: list[tuple[str, int]] = []
        oversized_functions: list[tuple[str, str, int]] = []

        for py_file in sorted(src_root.rglob("*.py")):
            text = py_file.read_text(encoding="utf-8")
            line_count = len(text.splitlines())
            if line_count > 600:
                oversized_modules.append((py_file.name, line_count))
            tree = ast.parse(text, filename=str(py_file))
            for node in ast.walk(tree):
                if isinstance(node, ast.FunctionDef | ast.AsyncFunctionDef):
                    assert node.end_lineno is not None
                    fn_lines = node.end_lineno - node.lineno + 1
                    if fn_lines > 150:
                        oversized_functions.append((py_file.name, node.name, fn_lines))

        self.assertEqual(oversized_modules, [])
        self.assertEqual(oversized_functions, [])


if __name__ == "__main__":
    unittest.main()
