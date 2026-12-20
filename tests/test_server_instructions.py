"""Tests for mode-aware server instructions and single-source COMPOUND_REGISTRY metadata."""

from __future__ import annotations

import importlib.util
import inspect
import re
from pathlib import Path
from typing import Any

from excel_mcp.server import build_server_instructions, create_server
from excel_mcp.tools import compound_tools, content_tools
from excel_mcp.tools.compound_tools import COMPOUND_REGISTRY
from excel_mcp.tools.register_tools import register_all_tools

REPO_ROOT = Path(__file__).resolve().parent.parent
ENV_VAR_RE = re.compile(r"^[A-Z][A-Z0-9_]+(?:=.*)?$")
EXCEL_TOOL_RE = re.compile(r"\b(excel_[a-z0-9_]+)\b")
BACKTICK_RE = re.compile(r"`([^`]+)`")
KNOWN_PRESETS = frozenset({"corporate", "financial", "modern", "compact"})
KNOWN_MODES = frozenset({"compound", "full"})


class _ToolCollector:
    def __init__(self) -> None:
        self.names: set[str] = set()

    def tool(self, *, name: str, annotations: Any = None) -> Any:
        def decorator(fn: Any) -> Any:
            self.names.add(name)
            return fn

        return decorator


def _registered_tools(mode: str) -> set[str]:
    collector = _ToolCollector()
    register_all_tools(collector, mode=mode)
    return collector.names


def _load_generate_tools_markdown() -> str:
    script_path = REPO_ROOT / "scripts" / "generate-tools-doc.py"
    spec = importlib.util.spec_from_file_location("generate_tools_doc", script_path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return str(module.generate_tools_markdown())


def test_create_server_compound_instructions_describe_dispatchers() -> None:
    mcp = create_server(mode="compound")
    instructions = mcp.instructions or ""
    assert "compound" in instructions.lower()
    for group, actions in COMPOUND_REGISTRY.items():
        assert f"excel_{group}" in instructions
        for action in actions:
            assert f"`{action}`" in instructions


def test_create_server_full_instructions_describe_full_mode() -> None:
    mcp = create_server(mode="full")
    instructions = mcp.instructions or ""
    assert "full" in instructions.lower()
    assert "33" in instructions
    for group in COMPOUND_REGISTRY.values():
        for spec in group.values():
            assert f"`{spec.full_name}`" in instructions


def test_compound_registry_entries_declare_unique_full_names() -> None:
    full_names = [
        spec.full_name
        for group in COMPOUND_REGISTRY.values()
        for spec in group.values()
    ]
    assert len(full_names) == 30
    assert all(name.startswith("excel_") for name in full_names)
    assert len(set(full_names)) == 30


def test_server_instructions_only_reference_registered_tools() -> None:
    all_registered = _registered_tools("full") | _registered_tools("compound")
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

    for mode in ("compound", "full"):
        instructions = build_server_instructions(mode, allowed_dirs)
        excel_refs = set(EXCEL_TOOL_RE.findall(instructions))
        unknown_excel_refs = sorted(excel_refs - all_registered)
        assert not unknown_excel_refs, (
            f"Unregistered excel_* tool(s) in {mode} instructions: {unknown_excel_refs}"
        )

        unknown_tokens = sorted(
            token
            for token in set(BACKTICK_RE.findall(instructions))
            if token not in all_registered
            and token not in allowed_non_tools
            and not ENV_VAR_RE.match(token)
        )
        assert not unknown_tokens, (
            f"Unknown backticked tool/token(s) in {mode} instructions: {unknown_tokens}"
        )


def test_compound_tool_docstrings_match_signature_meta() -> None:
    action_line_re = re.compile(r"^\s*-\s+`([a-z0-9_]+)`:\s*(.*)$")
    param_token_re = re.compile(r"`([a-z0-9_*]+)`")

    for group, actions in COMPOUND_REGISTRY.items():
        fn = getattr(compound_tools, f"excel_{group}")
        doc = inspect.getdoc(fn) or ""

        documented_actions: dict[str, str] = {}
        for line in doc.splitlines():
            match = action_line_re.match(line)
            if match:
                documented_actions[match.group(1)] = match.group(2)

        assert set(documented_actions.keys()) == set(actions.keys()), (
            f"excel_{group} docstring actions mismatch COMPOUND_REGISTRY"
        )

        for action, rest in documented_actions.items():
            spec = actions[action]
            accepted, required, _accepts_kwargs, _accepts_filename = spec.signature_meta

            if "no `filename` required" in rest:
                assert accepted == (), (
                    f"{group}.{action} documents no filename required but accepts {accepted}"
                )
                continue

            doc_params = param_token_re.findall(rest)
            for token in doc_params:
                if token.endswith("_*"):
                    prefix = token[:-1]
                    assert any(p.startswith(prefix) for p in accepted), (
                        f"excel_{group}.{action} wildcard '{token}' matches no parameter in {accepted}"
                    )
                else:
                    assert token in accepted, (
                        f"excel_{group}.{action} documents unknown parameter '{token}' "
                        f"(accepted: {accepted})"
                    )

            for req_param in required:
                if req_param == "filename":
                    continue
                assert req_param in doc_params, (
                    f"excel_{group}.{action} docstring is missing required parameter '{req_param}'"
                )


def test_tools_markdown_matches_generator_output() -> None:
    actual = (REPO_ROOT / "docs" / "TOOLS.md").read_text(encoding="utf-8")
    expected = _load_generate_tools_markdown()
    assert actual.replace("\r\n", "\n").rstrip("\n") == expected.replace(
        "\r\n", "\n"
    ).rstrip("\n")


def test_docstrings_and_summaries_reflect_actual_behavior() -> None:
    assert "formatted metadata" not in COMPOUND_REGISTRY["data"]["read"].summary.lower()
    assert (
        "one or more columns"
        not in COMPOUND_REGISTRY["data"]["sort_range"].summary.lower()
    )
    assert "key_column" in COMPOUND_REGISTRY["data"]["sort_range"].summary
    assert (
        "row heights" not in COMPOUND_REGISTRY["format"]["format_sheet"].summary.lower()
    )

    read_doc = inspect.getdoc(content_tools.read_data_from_excel) or ""
    assert "first empty row" not in read_doc.lower()
    assert "MAX_USED_RANGE_SCAN_ROWS" in read_doc
    assert "RangeError" in read_doc

    write_doc = inspect.getdoc(content_tools.write_data_to_excel) or ""
    assert "must already exist" not in write_doc.lower()
    assert "automatically" in write_doc.lower()
