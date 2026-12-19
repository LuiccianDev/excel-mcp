#!/usr/bin/env python3
"""Fail when package, manifest, registered tools, or generated docs drift."""

from __future__ import annotations

import argparse
import json
import re
import sys
import tomllib
from pathlib import Path
from typing import Any


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from excel_mcp.tools.register_tools import register_all_tools  # noqa: E402


_SEMVER_RE = re.compile(r"^(\d+)\.(\d+)\.(\d+)$")
_TABLE_ROW_RE = re.compile(r"^\|\s*([^|]+?)\s*\|\s*([^|]+?)\s*\|$")


def check_security_policy(security_text: str, version: str) -> list[str]:
    match = _SEMVER_RE.fullmatch(version.strip())
    if not match:
        return [
            f"pyproject version '{version}' is not valid semver (major.minor.patch)"
        ]
    active_branch = f"{match.group(1)}.{match.group(2)}.x"
    for line in security_text.splitlines():
        row = _TABLE_ROW_RE.match(line.strip())
        if not row:
            continue
        ver_col = row.group(1).strip()
        status_col = row.group(2).strip()
        if ver_col.lower() == "version" or set(ver_col) <= {"-", " "}:
            continue
        if ver_col == active_branch:
            normalized_status = status_col.lower()
            if (
                normalized_status.startswith("supported")
                and "unsupported" not in normalized_status
            ):
                return []
            return [
                f"SECURITY.md lists active minor branch {active_branch} as '{status_col}' instead of Supported"
            ]
    return [
        f"SECURITY.md does not list active minor branch {active_branch} as Supported"
    ]


class Collector:
    def __init__(self) -> None:
        self.names: set[str] = set()

    def tool(self, *, name: str, annotations: Any) -> Any:
        def decorator(fn: Any) -> Any:
            self.names.add(name)
            return fn

        return decorator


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
    security_path = ROOT / "SECURITY.md"
    security_text = (
        security_path.read_text(encoding="utf-8") if security_path.is_file() else ""
    )

    collector = Collector()
    register_all_tools(collector, mode="full")
    registered = collector.names
    manifest_names = {item["name"] for item in manifest["tools"]}
    missing_docs = sorted(name for name in registered if f"`{name}`" not in docs)
    errors: list[str] = []
    if args.tag is not None and args.tag != f"v{project['version']}":
        errors.append(
            f"Tag {args.tag} does not match pyproject version {project['version']}"
        )
    if manifest["version"] != project["version"]:
        errors.append("manifest version does not match pyproject version")
    if manifest_names != registered:
        errors.append(
            "manifest tool inventory differs from registered tools: "
            f"missing={sorted(registered - manifest_names)}, "
            f"extra={sorted(manifest_names - registered)}"
        )
    if missing_docs:
        errors.append(f"docs/TOOLS.md is missing tools: {missing_docs}")
    if not security_path.is_file():
        errors.append("SECURITY.md is missing")
    else:
        errors.extend(check_security_policy(security_text, project["version"]))
    if errors:
        for error in errors:
            print(f"ERROR: {error}", file=sys.stderr)
        return 1
    print(
        f"Repository consistency passed for {len(registered)} tools at version {project['version']}."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
