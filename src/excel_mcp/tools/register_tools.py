"""Tool registration module for MCP Excel Server.

Coordinates registration of all Excel manipulation, batch synthesis,
and inspection tools with the FastMCP server.
"""

from __future__ import annotations

from enum import StrEnum
import logging
import os
from typing import Any

from fastmcp import FastMCP
from fastmcp.tools.function_tool import FunctionTool
from mcp.types import ToolAnnotations

from excel_mcp.tools import batch_tools, compound_tools

logger = logging.getLogger(__name__)


class ToolMode(StrEnum):
    """Supported MCP tool surface modes."""

    COMPOUND = "compound"
    FULL = "full"


def normalize_tool_mode(mode: ToolMode | str | None) -> ToolMode:
    """Normalize and validate an explicit tool mode string."""
    if mode is None:
        return get_tool_mode()
    if isinstance(mode, ToolMode):
        return mode
    normalized = mode.strip().lower()
    try:
        return ToolMode(normalized)
    except ValueError as exc:
        raise ValueError(
            f"Invalid tool mode '{mode}': expected 'compound' or 'full'."
        ) from exc


def get_tool_mode() -> ToolMode:
    """Return the configured MCP tool surface mode ('compound' default or 'full')."""
    raw = os.environ.get("EXCEL_MCP_TOOLS", "").strip().lower()
    if raw in (ToolMode.FULL, ToolMode.COMPOUND):
        return ToolMode(raw)
    if raw:
        logger.warning(
            "Unrecognized EXCEL_MCP_TOOLS=%r; defaulting to 'compound'.", raw
        )
    return ToolMode.COMPOUND


def register_all_tools(mcp: Any, mode: str | None = None) -> None:
    """Register Excel MCP tools with the server in 'compound' or 'full' mode."""
    read_only = ToolAnnotations(
        read_only_hint=True,
        destructive_hint=False,
        open_world_hint=False,
    )
    write = ToolAnnotations(
        read_only_hint=False,
        destructive_hint=False,
        open_world_hint=False,
    )
    destructive = ToolAnnotations(
        read_only_hint=False,
        destructive_hint=True,
        open_world_hint=False,
    )

    resolved_mode = normalize_tool_mode(mode)

    def _reg(
        canonical_name: str,
        fn: Any,
        annotations: ToolAnnotations,
    ) -> None:
        try:
            mcp.tool(name=canonical_name, annotations=annotations, output_schema=None)(
                fn
            )
        except TypeError as exc:
            if "output_schema" not in str(exc):
                raise
            mcp.tool(name=canonical_name, annotations=annotations)(fn)

    def _reg_compound(
        canonical_name: str,
        fn: Any,
        annotations: ToolAnnotations,
        parameters_schema: dict[str, Any],
    ) -> None:
        if not isinstance(mcp, FastMCP):
            _reg(canonical_name, fn, annotations)
            return
        try:
            tool = FunctionTool.from_function(
                fn,
                name=canonical_name,
                annotations=annotations,
                output_schema=None,
            )
        except TypeError:
            try:
                tool = FunctionTool.from_function(
                    fn,
                    name=canonical_name,
                    annotations=annotations,
                )
            except TypeError:
                logger.warning(
                    "Failed to attach ToolAnnotations for '%s'; registering without annotations.",
                    canonical_name,
                )
                tool = FunctionTool.from_function(fn, name=canonical_name)
        tool.parameters = parameters_schema
        mcp.add_tool(tool)

    _reg("excel_build_workbook", batch_tools.build_workbook, destructive)
    _reg("excel_get_workbook_outline", batch_tools.get_workbook_outline, read_only)
    _reg("excel_batch_write_data", batch_tools.batch_write_data, destructive)

    if resolved_mode == ToolMode.COMPOUND:
        for group, actions in compound_tools.COMPOUND_REGISTRY.items():
            if any(spec.destructive for spec in actions.values()):
                group_annotations = destructive
            elif all(spec.read_only for spec in actions.values()):
                group_annotations = read_only
            else:
                group_annotations = write
            _reg_compound(
                f"excel_{group}",
                getattr(compound_tools, f"excel_{group}"),
                group_annotations,
                compound_tools.build_group_input_schema(group),
            )
        logger.info("Excel MCP tools registered in compact compound mode (8 tools).")
        return

    for group_actions in compound_tools.COMPOUND_REGISTRY.values():
        for spec in group_actions.values():
            annotations = (
                destructive
                if spec.destructive
                else (read_only if spec.read_only else write)
            )
            _reg(
                spec.full_name,
                spec.handler,
                annotations,
            )

    logger.info("Excel MCP tools registered in full mode (33 canonical tools).")
