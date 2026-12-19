#!/usr/bin/env python3
"""Fail when package, manifest, registered tools, or generated docs drift."""

from __future__ import annotations

import argparse
import json
import sys
import tomllib
from pathlib import Path
from typing import Any


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from excel_mcp.tools.register_tools import (  # noqa: E402
    ToolMode,
    normalize_tool_mode,
    register_all_tools,
)


class Collector:
    def __init__(self) -> None:
        self.names: set[str] = set()

    def tool(self, *, name: str, annotations: Any) -> Any:
        def decorator(fn: Any) -> Any:
            self.names.add(name)
            return fn

        return decorator


def _resolve_manifest_mode(manifest: dict[str, Any]) -> ToolMode:
    env = manifest.get("server", {}).get("mcp_config", {}).get("env", {})
    raw_mode = env.get("EXCEL_MCP_TOOLS")
    return normalize_tool_mode(raw_mode or ToolMode.COMPOUND)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--tag",
        help="Release tag (for example v2.1.4) that must match the pyproject version.",
    )
    args = parser.parse_args(argv)
    with (ROOT / "pyproject.toml").open("rb") as handle:
        project = tomllib.load(handle)["project"]
    manifest = json.loads((ROOT / "manifest.json").read_text(encoding="utf-8"))
    docs = (ROOT / "docs" / "TOOLS.md").read_text(encoding="utf-8")

    full_collector = Collector()
    register_all_tools(full_collector, mode=ToolMode.FULL)
    registered_full = full_collector.names

    manifest_mode = _resolve_manifest_mode(manifest)
    manifest_collector = Collector()
    register_all_tools(manifest_collector, mode=manifest_mode)
    registered_manifest = manifest_collector.names

    manifest_names = {item["name"] for item in manifest["tools"]}
    missing_docs = sorted(name for name in registered_full if f"`{name}`" not in docs)
    manifest_env = manifest.get("server", {}).get("mcp_config", {}).get("env", {})
    excel_mcp_dirs = manifest_env.get("EXCEL_MCP_DIRS")

    errors: list[str] = []
    if args.tag is not None and args.tag != f"v{project['version']}":
        errors.append(
            f"Tag {args.tag} does not match pyproject version {project['version']}"
        )
    if manifest["version"] != project["version"]:
        errors.append("manifest version does not match pyproject version")
    if manifest_names != registered_manifest:
        errors.append(
            f"manifest tool inventory differs from registered {manifest_mode} tools: "
            f"missing={sorted(registered_manifest - manifest_names)}, "
            f"extra={sorted(manifest_names - registered_manifest)}"
        )
    if excel_mcp_dirs != "${user_config.directory}":
        errors.append(
            "manifest server.mcp_config.env.EXCEL_MCP_DIRS must use "
            f"'${{user_config.directory}}', got {excel_mcp_dirs!r}"
        )
    if missing_docs:
        errors.append(f"docs/TOOLS.md is missing tools: {missing_docs}")
    if errors:
        for error in errors:
            print(f"ERROR: {error}", file=sys.stderr)
        return 1
    print(
        f"Repository consistency passed for {len(registered_full)} full tools "
        f"and {len(registered_manifest)} manifest tools ({manifest_mode}) "
        f"at version {project['version']}."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
