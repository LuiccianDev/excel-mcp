#!/usr/bin/env python3
"""Fail when package, manifest, registered tools, or generated docs drift."""

from __future__ import annotations

import argparse
import json
import sys
import tomllib
from pathlib import Path
from typing import Any

from packaging.requirements import InvalidRequirement, Requirement
from packaging.utils import canonicalize_name
from packaging.version import InvalidVersion, Version


ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from excel_mcp.tools.register_tools import register_all_tools  # noqa: E402

UPPER_BOUND_OPERATORS = frozenset({"<", "<=", "~=", "==", "==="})
LOWER_BOUND_OPERATORS = frozenset({">=", "~=", "==", "==="})


class Collector:
    def __init__(self) -> None:
        self.names: set[str] = set()

    def tool(self, *, name: str, annotations: Any) -> Any:
        def decorator(fn: Any) -> Any:
            self.names.add(name)
            return fn

        return decorator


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

        if not any(spec.operator in UPPER_BOUND_OPERATORS for spec in req.specifier):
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
    errors.extend(validate_runtime_dependencies(project, lock_data))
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
