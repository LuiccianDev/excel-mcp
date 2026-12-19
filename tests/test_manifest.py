"""Contract tests for the MCPB manifest and canonical tool registry."""

from __future__ import annotations

import json
import tomllib
from pathlib import Path
from typing import Any

import pytest

from excel_mcp.tools.register_tools import register_all_tools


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


def _pyproject() -> dict[str, Any]:
    with (ROOT / "pyproject.toml").open("rb") as handle:
        return tomllib.load(handle)


def _package_version() -> str:
    return str(_pyproject()["project"]["version"])


def _canonical_tools() -> set[str]:
    collector = _Collector()
    register_all_tools(collector, mode="full")
    return set(collector.tools)


def test_manifest_version_matches_package_metadata() -> None:
    assert _manifest()["version"] == _package_version()


def test_manifest_tools_are_registered_canonical_tools() -> None:
    canonical = _canonical_tools()
    manifest_names = {item["name"] for item in _manifest()["tools"]}

    assert len(canonical) == 33
    assert manifest_names == canonical
    assert "excel_configure_page_setup" in manifest_names


def test_manifest_entrypoint_and_tool_mode_match_runtime(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    manifest = _manifest()
    server_cfg = manifest["server"]
    mcp_config = server_cfg["mcp_config"]
    scripts = _pyproject()["project"]["scripts"]

    assert server_cfg["entry_point"] == "src/excel_mcp/__main__.py"
    assert mcp_config["command"] == "uv"
    assert mcp_config["args"] == ["--directory", "${__dirname}", "run", "excel-mcp"]
    assert scripts["excel-mcp"] == "excel_mcp.__main__:main"
    assert mcp_config["env"]["EXCEL_MCP_TOOLS"] == "full"

    for key, value in mcp_config["env"].items():
        monkeypatch.setenv(key, value)

    runtime_collector = _Collector()
    register_all_tools(runtime_collector)
    manifest_names = {item["name"] for item in manifest["tools"]}
    assert len(runtime_collector.tools) == 33
    assert set(runtime_collector.tools) == manifest_names


def test_manifest_directory_configuration_supports_multiple_roots() -> None:
    assert _manifest()["user_config"]["directory"]["multiple"] is True
