"""Contract tests for the MCPB manifest and canonical tool registry."""

from __future__ import annotations

import json
import tomllib
from pathlib import Path
from typing import Any

from excel_mcp.tools.register_tools import (
    ToolMode,
    normalize_tool_mode,
    register_all_tools,
)


ROOT = Path(__file__).resolve().parents[1]


class _Collector:
    def __init__(self) -> None:
        self.tools: dict[str, Any] = {}

    def tool(self, *, name: str, annotations: Any) -> Any:
        def decorator(fn: Any) -> Any:
            self.tools[name] = fn
            return fn

        return decorator


def _manifest() -> dict[str, Any]:
    return json.loads((ROOT / "manifest.json").read_text(encoding="utf-8"))


def _package_version() -> str:
    with (ROOT / "pyproject.toml").open("rb") as handle:
        return tomllib.load(handle)["project"]["version"]


def _manifest_tool_mode(manifest: dict[str, Any]) -> ToolMode:
    env = manifest["server"]["mcp_config"].get("env", {})
    raw_mode = env.get("EXCEL_MCP_TOOLS")
    return normalize_tool_mode(raw_mode or ToolMode.COMPOUND)


def _canonical_tools(manifest: dict[str, Any]) -> set[str]:
    collector = _Collector()
    register_all_tools(collector, mode=_manifest_tool_mode(manifest))
    return set(collector.tools)


def test_manifest_version_matches_package_metadata() -> None:
    assert _manifest()["version"] == _package_version()


def test_manifest_tools_are_registered_canonical_tools() -> None:
    manifest = _manifest()
    mode = _manifest_tool_mode(manifest)
    canonical = _canonical_tools(manifest)
    manifest_names = {item["name"] for item in manifest["tools"]}

    assert mode == ToolMode.COMPOUND
    assert len(canonical) == 8
    assert manifest_names == canonical
    assert manifest_names == {
        "excel_build_workbook",
        "excel_get_workbook_outline",
        "excel_batch_write_data",
        "excel_workbook",
        "excel_data",
        "excel_format",
        "excel_formula",
        "excel_analytics",
    }


def test_manifest_directory_configuration_supports_multiple_roots() -> None:
    manifest = _manifest()
    assert manifest["user_config"]["directory"]["multiple"] is True

    excel_mcp_dirs = manifest["server"]["mcp_config"]["env"]["EXCEL_MCP_DIRS"]
    assert excel_mcp_dirs == "${user_config.directory}"
    assert ":" not in excel_mcp_dirs


def test_manifest_server_entrypoint_uses_package_main() -> None:
    server = _manifest()["server"]
    args = server["mcp_config"]["args"]

    assert server["entry_point"] == "src/excel_mcp/__main__.py"
    assert args == ["--directory", "${__dirname}", "run", "python", "-m", "excel_mcp"]
    assert "src/excel_mcp/server.py" not in args
