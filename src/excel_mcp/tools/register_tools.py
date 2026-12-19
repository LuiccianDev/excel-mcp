"""Tool registration module for MCP Excel Server.

Coordinates registration of all Excel manipulation, batch synthesis,
and inspection tools with the FastMCP server.
"""

from __future__ import annotations

from enum import StrEnum
import logging
import os
from typing import Any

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


def _build_annotations(
    *,
    read_only: bool,
    destructive: bool,
    idempotent: bool,
) -> ToolAnnotations:
    """Build explicit local-only MCP ToolAnnotations with all four hints populated."""
    return ToolAnnotations(
        read_only_hint=read_only,
        destructive_hint=destructive,
        idempotent_hint=idempotent,
        open_world_hint=False,
    )


def register_all_tools(mcp: Any, mode: str | None = None) -> None:
    """Register Excel MCP tools with the server in 'compound' or 'full' mode."""
    read_only = _build_annotations(
        read_only=True,
        destructive=False,
        idempotent=True,
    )
    write = _build_annotations(
        read_only=False,
        destructive=False,
        idempotent=False,
    )
    write_idempotent = _build_annotations(
        read_only=False,
        destructive=False,
        idempotent=True,
    )
    destructive = _build_annotations(
        read_only=False,
        destructive=True,
        idempotent=False,
    )

    resolved_mode = normalize_tool_mode(mode)

    def _reg(
        canonical_name: str,
        fn: Any,
        annotations: ToolAnnotations,
    ) -> None:
        try:
            mcp.tool(name=canonical_name, annotations=annotations)(fn)
        except TypeError:
            logger.warning(
                "Failed to attach ToolAnnotations for '%s'; registering without annotations.",
                canonical_name,
            )
            mcp.tool(name=canonical_name)(fn)

    _reg("excel_build_workbook", batch_tools.build_workbook, destructive)
    _reg("excel_get_workbook_outline", batch_tools.get_workbook_outline, read_only)
    _reg("excel_batch_write_data", batch_tools.batch_write_data, write_idempotent)

    if resolved_mode == ToolMode.COMPOUND:
        for group, actions in compound_tools.COMPOUND_REGISTRY.items():
            specs = tuple(actions.values())
            group_annotations = _build_annotations(
                read_only=all(spec.read_only for spec in specs),
                destructive=any(spec.destructive for spec in specs),
                idempotent=all(spec.idempotent for spec in specs),
            )
            _reg(
                f"excel_{group}",
                getattr(compound_tools, f"excel_{group}"),
                group_annotations,
            )
        logger.info("Excel MCP tools registered in compact compound mode (9 tools).")
        return

    for group_actions in compound_tools.COMPOUND_REGISTRY.values():
        for spec in group_actions.values():
            if spec.destructive:
                annotations = (
                    _build_annotations(
                        read_only=False,
                        destructive=True,
                        idempotent=True,
                    )
                    if spec.idempotent
                    else destructive
                )
            elif spec.read_only:
                annotations = read_only
            else:
                annotations = write_idempotent if spec.idempotent else write
            _reg(
                spec.full_name,
                spec.handler,
                annotations,
            )

    logger.info("Excel MCP tools registered in full mode (33 canonical tools).")
