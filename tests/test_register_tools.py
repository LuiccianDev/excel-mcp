"""Tests for canonical tool registration and legacy aliases switch."""

from __future__ import annotations

import os
from unittest.mock import patch
import unittest

from excel_mcp.tools.register_tools import register_all_tools


class MockFastMCP:
    """Mock FastMCP server to record tool registrations and annotations."""

    def __init__(self) -> None:
        self.registered_tools: dict[str, object] = {}
        self.registered_annotations: dict[str, object] = {}

    def tool(self, name: str | None = None, annotations: object = None) -> object:
        def decorator(fn: object) -> object:
            tool_name = name or getattr(fn, "__name__", "unnamed")
            self.registered_tools[tool_name] = fn
            self.registered_annotations[tool_name] = annotations
            return fn

        return decorator


class TestRegisterTools(unittest.TestCase):
    """Test suite for canonical tool registration."""

    def test_default_registers_compound_mode_and_full_mode_registers_canonical_names(
        self,
    ) -> None:
        """Verify default is compound (9 tools) and EXCEL_MCP_TOOLS=full registers 33 canonical tools."""
        with patch.dict(os.environ, {}, clear=True):
            compound_mcp = MockFastMCP()
            register_all_tools(compound_mcp)
            self.assertEqual(len(compound_mcp.registered_tools), 9)
            self.assertIn("excel_inspect", compound_mcp.registered_tools)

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

    def test_all_tools_emit_explicit_mcp_annotations_in_both_modes(self) -> None:
        """Every registered tool in full (33) and compound (9) modes must serialize all 4 MCP hints."""
        from mcp.types import ToolAnnotations

        required_keys = {
            "readOnlyHint",
            "destructiveHint",
            "idempotentHint",
            "openWorldHint",
        }

        for mode, expected_count in (("full", 33), ("compound", 9)):
            mcp = MockFastMCP()
            register_all_tools(mcp, mode=mode)
            self.assertEqual(len(mcp.registered_annotations), expected_count)

            for tool_name, ann in mcp.registered_annotations.items():
                self.assertIsInstance(
                    ann,
                    ToolAnnotations,
                    f"{mode} tool '{tool_name}' missing ToolAnnotations",
                )
                assert isinstance(ann, ToolAnnotations)
                dumped = ann.model_dump(by_alias=True, exclude_none=True)
                self.assertTrue(
                    required_keys.issubset(dumped.keys()),
                    f"{mode} tool '{tool_name}' omitted annotation keys: "
                    f"{required_keys - set(dumped.keys())}",
                )
                self.assertIs(
                    dumped["openWorldHint"],
                    False,
                    f"{mode} tool '{tool_name}' must declare openWorldHint=False",
                )

    def test_compound_mode_read_only_and_idempotent_annotations(self) -> None:
        """Compound mode must expose excel_inspect and excel_get_workbook_outline as read-only."""
        from mcp.types import ToolAnnotations

        mcp = MockFastMCP()
        register_all_tools(mcp, mode="compound")

        expected_compound = {
            "excel_build_workbook": {
                "readOnlyHint": False,
                "destructiveHint": True,
                "idempotentHint": False,
                "openWorldHint": False,
            },
            "excel_get_workbook_outline": {
                "readOnlyHint": True,
                "destructiveHint": False,
                "idempotentHint": True,
                "openWorldHint": False,
            },
            "excel_batch_write_data": {
                "readOnlyHint": False,
                "destructiveHint": False,
                "idempotentHint": True,
                "openWorldHint": False,
            },
            "excel_inspect": {
                "readOnlyHint": True,
                "destructiveHint": False,
                "idempotentHint": True,
                "openWorldHint": False,
            },
            "excel_workbook": {
                "readOnlyHint": False,
                "destructiveHint": True,
                "idempotentHint": False,
                "openWorldHint": False,
            },
            "excel_data": {
                "readOnlyHint": False,
                "destructiveHint": True,
                "idempotentHint": False,
                "openWorldHint": False,
            },
            "excel_format": {
                "readOnlyHint": False,
                "destructiveHint": False,
                "idempotentHint": False,
                "openWorldHint": False,
            },
            "excel_formula": {
                "readOnlyHint": False,
                "destructiveHint": False,
                "idempotentHint": True,
                "openWorldHint": False,
            },
            "excel_analytics": {
                "readOnlyHint": False,
                "destructiveHint": False,
                "idempotentHint": False,
                "openWorldHint": False,
            },
        }
        for tool_name, expected in expected_compound.items():
            ann = mcp.registered_annotations[tool_name]
            assert isinstance(ann, ToolAnnotations)
            self.assertEqual(
                ann.model_dump(by_alias=True, exclude_none=True),
                expected,
                f"Unexpected annotations for compound tool '{tool_name}'",
            )

    def test_register_all_tools_falls_back_when_annotations_unsupported(self) -> None:
        """Servers whose tool() decorator rejects annotations must still register all tools."""

        class _LegacyMCP:
            def __init__(self) -> None:
                self.registered: dict[str, object] = {}

            def tool(self, name: str | None = None) -> object:
                def decorator(fn: object) -> object:
                    self.registered[name or getattr(fn, "__name__", "unnamed")] = fn
                    return fn

                return decorator

        legacy = _LegacyMCP()
        register_all_tools(legacy, mode="compound")
        self.assertEqual(len(legacy.registered), 9)
        self.assertIn("excel_inspect", legacy.registered)


if __name__ == "__main__":
    unittest.main()
