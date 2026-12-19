#!/usr/bin/env python3
"""Fail when package, manifest, registered tools, or generated docs drift."""

from __future__ import annotations

import argparse
import importlib.util
import json
import re
import sys
import tomllib
from pathlib import Path
from typing import Any


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from excel_mcp.server import build_server_instructions  # noqa: E402
from excel_mcp.tools.compound_tools import COMPOUND_REGISTRY  # noqa: E402
from excel_mcp.tools.register_tools import register_all_tools  # noqa: E402

ENV_VAR_RE = re.compile(r"^[A-Z][A-Z0-9_]+(?:=.*)?$")
EXCEL_TOOL_RE = re.compile(r"\b(excel_[a-z0-9_]+)\b")
BACKTICK_RE = re.compile(r"`([^`]+)`")
KNOWN_PRESETS = frozenset({"corporate", "financial", "modern", "compact"})
KNOWN_MODES = frozenset({"compound", "full"})


class Collector:
    def __init__(self) -> None:
        self.names: set[str] = set()

    def tool(self, *, name: str, annotations: Any) -> Any:
        def decorator(fn: Any) -> Any:
            self.names.add(name)
            return fn

        return decorator


def _normalize_newlines(text: str) -> str:
    return text.replace("\r\n", "\n").rstrip("\n")


def _generate_expected_tools_markdown() -> str:
    script_path = ROOT / "scripts" / "generate-tools-doc.py"
    spec = importlib.util.spec_from_file_location("generate_tools_doc", script_path)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Unable to load generator module from {script_path}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return str(module.generate_tools_markdown())


def _find_invalid_instruction_references(
    registered_full: set[str],
    registered_compound: set[str],
) -> list[str]:
    all_registered = registered_full | registered_compound
    allowed_dirs = ["/allowed/workspace"]
    compound_groups = set(COMPOUND_REGISTRY.keys())
    compound_actions = {
        action for actions in COMPOUND_REGISTRY.values() for action in actions
    }
    allowed_non_tools = (
        set(allowed_dirs)
        | KNOWN_MODES
        | KNOWN_PRESETS
        | compound_groups
        | compound_actions
        | {"excel_"}
    )

    errors: list[str] = []
    for mode in ("compound", "full"):
        instructions = build_server_instructions(mode, allowed_dirs)
        invalid_excel_refs = sorted(
            ref
            for ref in set(EXCEL_TOOL_RE.findall(instructions))
            if ref not in all_registered
        )
        for ref in invalid_excel_refs:
            errors.append(
                f"build_server_instructions(mode='{mode}') references unregistered tool '{ref}'"
            )

        invalid_backtick_refs = sorted(
            token
            for token in set(BACKTICK_RE.findall(instructions))
            if token not in all_registered
            and token not in allowed_non_tools
            and not ENV_VAR_RE.match(token)
        )
        for token in invalid_backtick_refs:
            if token not in invalid_excel_refs:
                errors.append(
                    f"build_server_instructions(mode='{mode}') references unknown tool or token '{token}'"
                )
    return errors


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

    collector = Collector()
    register_all_tools(collector, mode="full")
    registered = collector.names

    compound_collector = Collector()
    register_all_tools(compound_collector, mode="compound")
    registered_compound = compound_collector.names

    manifest_names = {item["name"] for item in manifest["tools"]}
    missing_docs = sorted(name for name in registered if f"`{name}`" not in docs)
    expected_docs = _generate_expected_tools_markdown()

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
    if _normalize_newlines(docs) != _normalize_newlines(expected_docs):
        errors.append(
            "docs/TOOLS.md is out of sync with scripts/generate-tools-doc.py; "
            "run 'uv run python scripts/generate-tools-doc.py' to regenerate it."
        )
    errors.extend(_find_invalid_instruction_references(registered, registered_compound))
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
