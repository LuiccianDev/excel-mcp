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

from packaging.requirements import InvalidRequirement, Requirement
from packaging.utils import canonicalize_name
from packaging.version import InvalidVersion, Version


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from excel_mcp.server import build_server_instructions  # noqa: E402
from excel_mcp.tools.compound_tools import COMPOUND_REGISTRY  # noqa: E402
from excel_mcp.tools.register_tools import (  # noqa: E402
    ToolMode,
    normalize_tool_mode,
    register_all_tools,
)

ENV_VAR_RE = re.compile(r"^[A-Z][A-Z0-9_]+(?:=.*)?$")
EXCEL_TOOL_RE = re.compile(r"\b(excel_[a-z0-9_]+)\b")
BACKTICK_RE = re.compile(r"`([^`]+)`")
KNOWN_PRESETS = frozenset({"corporate", "financial", "modern", "compact"})
KNOWN_MODES = frozenset({"compound", "full"})
_SEMVER_RE = re.compile(r"^(\d+)\.(\d+)\.(\d+)$")
_TABLE_ROW_RE = re.compile(r"^\|\s*([^|]+?)\s*\|\s*([^|]+?)\s*\|$")
UPPER_BOUND_OPERATORS = frozenset({"<", "<=", "~=", "==", "==="})
LOWER_BOUND_OPERATORS = frozenset({">=", "~=", "==", "==="})
CALVER_PACKAGES = frozenset({"regex"})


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


def validate_runtime_dependencies(
    project: dict[str, Any],
    lock_data: dict[str, Any],
    *,
    approved_extras: dict[str, set[str]] | None = None,
) -> list[str]:
    """Verify runtime dependencies declare upper bounds, omit unapproved extras, and match uv.lock majors."""
    errors: list[str] = []
    allowed_extras_map = {
        canonicalize_name(name): set(extras)
        for name, extras in (approved_extras or {}).items()
    }

    locked_versions: dict[str, list[Version]] = {}
    for pkg in lock_data.get("package", []):
        name = pkg.get("name")
        raw_version = pkg.get("version")
        if not name or not raw_version:
            continue
        try:
            parsed_version = Version(str(raw_version))
        except InvalidVersion:
            continue
        locked_versions.setdefault(canonicalize_name(str(name)), []).append(
            parsed_version
        )

    for raw_dep in project.get("dependencies", []):
        try:
            req = Requirement(raw_dep)
        except InvalidRequirement as exc:
            errors.append(f"Invalid runtime dependency '{raw_dep}': {exc}")
            continue

        canonical_name = canonicalize_name(req.name)
        allowed_extras = allowed_extras_map.get(canonical_name, set())
        unapproved = sorted(
            extra for extra in req.extras if extra not in allowed_extras
        )
        if unapproved:
            errors.append(
                f"Runtime dependency '{raw_dep}' specifies unapproved extra(s): {unapproved}"
            )

        is_calver = canonical_name in CALVER_PACKAGES
        if not is_calver and not any(
            spec.operator in UPPER_BOUND_OPERATORS for spec in req.specifier
        ):
            errors.append(
                f"Runtime dependency '{raw_dep}' is missing an upper version bound"
            )

        resolved_list = locked_versions.get(canonical_name, [])
        if not resolved_list:
            errors.append(f"Runtime dependency '{req.name}' is missing from uv.lock")
            continue

        for resolved in resolved_list:
            if resolved not in req.specifier:
                errors.append(
                    f"Locked version {req.name}=={resolved} violates declared constraint '{raw_dep}'"
                )
                continue
            if is_calver:
                continue
            for spec in req.specifier:
                if "*" in spec.version:
                    continue
                try:
                    bound_version = Version(spec.version)
                except InvalidVersion:
                    continue
                if (
                    spec.operator in LOWER_BOUND_OPERATORS
                    and resolved.major != bound_version.major
                ):
                    errors.append(
                        f"Locked version {req.name}=={resolved} drifts across major boundary "
                        f"from declared lower bound '{spec}' in '{raw_dep}'"
                    )
                if spec.operator == "<":
                    max_major = (
                        bound_version.major - 1
                        if bound_version.minor == 0 and bound_version.micro == 0
                        else bound_version.major
                    )
                    if resolved.major != max_major:
                        errors.append(
                            f"Locked version {req.name}=={resolved} does not align with "
                            f"declared upper major bound '{spec}' in '{raw_dep}'"
                        )

    return errors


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
    with (ROOT / "uv.lock").open("rb") as handle:
        lock_data = tomllib.load(handle)
    manifest = json.loads((ROOT / "manifest.json").read_text(encoding="utf-8"))
    docs = (ROOT / "docs" / "TOOLS.md").read_text(encoding="utf-8")
    security_path = ROOT / "SECURITY.md"
    security_text = (
        security_path.read_text(encoding="utf-8") if security_path.is_file() else ""
    )

    full_collector = Collector()
    register_all_tools(full_collector, mode=ToolMode.FULL)
    registered_full = full_collector.names

    compound_collector = Collector()
    register_all_tools(compound_collector, mode=ToolMode.COMPOUND)
    registered_compound = compound_collector.names

    manifest_mode = _resolve_manifest_mode(manifest)
    manifest_collector = Collector()
    register_all_tools(manifest_collector, mode=manifest_mode)
    registered_manifest = manifest_collector.names

    manifest_names = {item["name"] for item in manifest["tools"]}
    missing_docs = sorted(name for name in registered_full if f"`{name}`" not in docs)
    expected_docs = _generate_expected_tools_markdown()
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
    if _normalize_newlines(docs) != _normalize_newlines(expected_docs):
        errors.append(
            "docs/TOOLS.md is out of sync with scripts/generate-tools-doc.py; "
            "run 'uv run python scripts/generate-tools-doc.py' to regenerate it."
        )
    errors.extend(
        _find_invalid_instruction_references(registered_full, registered_compound)
    )
    if not security_path.is_file():
        errors.append("SECURITY.md is missing")
    else:
        errors.extend(check_security_policy(security_text, project["version"]))
    errors.extend(validate_runtime_dependencies(project, lock_data))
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
