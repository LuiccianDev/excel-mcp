"""Tests for canonical tool registration and legacy aliases switch."""

from __future__ import annotations

import os
from typing import Any
from unittest.mock import patch
import unittest

from mcp.types import ToolAnnotations

from excel_mcp.tools.register_tools import register_all_tools


class MockFastMCP:
    """Mock FastMCP server to record tool registrations and annotations."""

    def __init__(self) -> None:
        self.registered_tools: dict[str, object] = {}
        self.registered_annotations: dict[str, object] = {}

    def tool(
        self,
        name: str | None = None,
        annotations: object = None,
        output_schema: Any = None,
    ) -> object:
        def decorator(fn: object) -> object:
            tool_name = name or getattr(fn, "__name__", "unnamed")
            self.registered_tools[tool_name] = fn
            self.registered_annotations[tool_name] = annotations
            return fn

        return decorator


class _BrokenAnnotationsMCP:
    """Mock MCP server whose tool() rejects the annotations keyword argument."""

    def tool(self, name: str | None = None) -> object:
        return lambda fn: fn


class TestRegisterTools(unittest.TestCase):
    """Test suite for canonical tool registration."""

    def test_default_registers_compound_mode_and_full_mode_registers_canonical_names(
        self,
    ) -> None:
        """Verify default is compound (8 tools) and EXCEL_MCP_TOOLS=full registers 33 canonical tools."""
        with patch.dict(os.environ, {}, clear=True):
            compound_mcp = MockFastMCP()
            register_all_tools(compound_mcp)
            self.assertEqual(len(compound_mcp.registered_tools), 8)

        with patch.dict(os.environ, {"EXCEL_MCP_TOOLS": "full"}, clear=True):
            mock_mcp = MockFastMCP()
            register_all_tools(mock_mcp)

            tool_names = list(mock_mcp.registered_tools.keys())
            self.assertEqual(len(tool_names), 33)
            for name in tool_names:
                self.assertTrue(
                    name.startswith("excel_"),
                    f"Tool '{name}' should be prefixed with 'excel_' by default",
                )

            # Check specific canonical tools
            self.assertIn("excel_create_workbook", tool_names)
            self.assertIn("excel_create_worksheet", tool_names)
            self.assertIn("excel_format_range", tool_names)
            self.assertIn("excel_apply_formula", tool_names)
            self.assertIn("excel_append_rows", tool_names)
            self.assertIn("excel_format_sheet", tool_names)
            self.assertIn("excel_create_table", tool_names)
            self.assertIn("excel_sort_range", tool_names)
            self.assertIn("excel_insert_rows_columns", tool_names)
            self.assertIn("excel_delete_rows_columns", tool_names)
            self.assertIn("excel_find_cells", tool_names)
            self.assertIn("excel_profile_sheet", tool_names)
            self.assertNotIn("create_excel_workbook", tool_names)

    def test_all_registered_tools_have_complete_annotations_in_both_modes(self) -> None:
        """Every registered tool must expose ToolAnnotations with explicit hints and open_world_hint=False."""
        for mode, expected_count in (("compound", 8), ("full", 33)):
            mock_mcp = MockFastMCP()
            register_all_tools(mock_mcp, mode=mode)
            self.assertEqual(len(mock_mcp.registered_annotations), expected_count)

            for tool_name, tool_annotations in mock_mcp.registered_annotations.items():
                self.assertIsInstance(
                    tool_annotations,
                    ToolAnnotations,
                    f"Tool '{tool_name}' ({mode}) missing ToolAnnotations",
                )
                assert isinstance(tool_annotations, ToolAnnotations)
                self.assertIs(
                    tool_annotations.open_world_hint,
                    False,
                    f"Tool '{tool_name}' ({mode}) must set open_world_hint=False",
                )
                self.assertIsInstance(
                    tool_annotations.read_only_hint,
                    bool,
                    f"Tool '{tool_name}' ({mode}) must set explicit read_only_hint",
                )
                self.assertIsInstance(
                    tool_annotations.destructive_hint,
                    bool,
                    f"Tool '{tool_name}' ({mode}) must set explicit destructive_hint",
                )
                if tool_annotations.read_only_hint:
                    self.assertIs(tool_annotations.destructive_hint, False)

    def test_destructive_and_non_destructive_classifications(self) -> None:
        """Cell-overwriting and sheet-protection tools must be marked destructive; non-destructive writes must set destructive_hint=False."""
        full_mcp = MockFastMCP()
        register_all_tools(full_mcp, mode="full")

        expected_destructive = {
            "excel_build_workbook",
            "excel_batch_write_data",
            "excel_create_workbook",
            "excel_delete_worksheet",
            "excel_write_data",
            "excel_copy_range",
            "excel_delete_range",
            "excel_merge_cells",
            "excel_delete_rows_columns",
            "excel_sort_range",
            "excel_protect_sheet",
            "excel_apply_formula",
        }
        expected_read_only = {
            "excel_get_workbook_outline",
            "excel_list_documents",
            "excel_get_workbook_metadata",
            "excel_read_data",
            "excel_validate_range",
            "excel_find_cells",
            "excel_profile_sheet",
            "excel_validate_formula_syntax",
        }

        for tool_name, raw_annotations in full_mcp.registered_annotations.items():
            assert isinstance(raw_annotations, ToolAnnotations)
            if tool_name in expected_destructive:
                self.assertIs(raw_annotations.read_only_hint, False, tool_name)
                self.assertIs(raw_annotations.destructive_hint, True, tool_name)
            elif tool_name in expected_read_only:
                self.assertIs(raw_annotations.read_only_hint, True, tool_name)
                self.assertIs(raw_annotations.destructive_hint, False, tool_name)
            else:
                self.assertIs(raw_annotations.read_only_hint, False, tool_name)
                self.assertIs(raw_annotations.destructive_hint, False, tool_name)

    def test_annotation_registration_type_error_propagates(self) -> None:
        """Signature mismatch when attaching ToolAnnotations must raise TypeError instead of silently dropping metadata."""
        with self.assertRaises(TypeError):
            register_all_tools(_BrokenAnnotationsMCP(), mode="compound")


if __name__ == "__main__":
    unittest.main()
