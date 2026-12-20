"""Tests for Pydantic introspection validation and derived JSON schemas in compound mode."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import jsonschema
import openpyxl
import pytest
from pydantic import BaseModel

from excel_mcp.server import create_server
from excel_mcp.tools.batch_tools import build_workbook
from excel_mcp.tools.compound_schema import (
    _extract_param_descriptions,
    build_action_model,
    build_compound_group_schema,
)
from excel_mcp.tools.compound_tools import (
    COMPOUND_REGISTRY,
    CompoundActionSpec,
    build_group_input_schema,
    excel_data,
    excel_format,
)


def _extract_tool_payload(call_result: Any) -> dict[str, Any]:
    """Extract the structured JSON dict returned by FastMCP.call_tool."""
    structured = getattr(call_result, "structured_content", None)
    if isinstance(structured, dict):
        return structured
    content = getattr(call_result, "content", None)
    if isinstance(content, list) and content:
        text = getattr(content[0], "text", None)
        if isinstance(text, str):
            parsed = json.loads(text)
            if isinstance(parsed, dict):
                return parsed
    raise AssertionError(f"Unable to extract JSON payload from {call_result!r}")


def _resolve_params_branches(schema: dict[str, Any]) -> dict[str, dict[str, Any]]:
    """Return mapping of action title -> object schema from a compound tool's params.anyOf."""
    defs = schema.get("$defs", {})
    branches: dict[str, dict[str, Any]] = {}
    for entry in schema["properties"]["params"]["anyOf"]:
        if "$ref" in entry:
            ref_name = entry["$ref"].removeprefix("#/$defs/")
            resolved = defs[ref_name]
        else:
            resolved = entry
        if resolved.get("type") == "object":
            title = resolved["title"]
            branches[title] = resolved
    return branches


def _create_sample_workbook(target: Path) -> None:
    res = build_workbook(
        filename=str(target),
        sheets=[
            {
                "name": "Sheet1",
                "headers": ["Item", "Qty"],
                "rows": [["Alpha", 10], ["Beta", 20]],
            }
        ],
    )
    assert res["status"] == "success"


@pytest.mark.asyncio
async def test_protect_sheet_coerces_string_false_and_unprotects(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """protect_sheet with enabled='false' must coerce to False and unprotect the sheet."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    target = tmp_path / "protect.xlsx"
    _create_sample_workbook(target)

    # Protect first
    res_on = excel_format(
        "protect_sheet",
        str(target),
        {"sheet_name": "Sheet1", "enabled": True},
    )
    assert res_on["status"] == "success"
    assert res_on["data"]["protected"] is True

    # Unprotect via FastMCP compound call_tool with string "false"
    compound_server = create_server(mode="compound")
    raw_off = await compound_server.call_tool(
        "excel_format",
        {
            "action": "protect_sheet",
            "filename": str(target),
            "params": {"sheet_name": "Sheet1", "enabled": "false"},
        },
    )
    res_off = _extract_tool_payload(raw_off)
    assert res_off["status"] == "success"
    assert res_off["data"]["protected"] is False

    wb = openpyxl.load_workbook(target)
    try:
        assert wb["Sheet1"].protection.sheet is False
    finally:
        wb.close()

    # Verify parity with full mode
    full_server = create_server(mode="full")
    raw_full = await full_server.call_tool(
        "excel_protect_sheet",
        {"filename": str(target), "sheet_name": "Sheet1", "enabled": "false"},
    )
    res_full = _extract_tool_payload(raw_full)
    assert res_full["status"] == "success"
    assert res_full["data"]["protected"] is False


@pytest.mark.asyncio
async def test_append_rows_rejects_non_list_without_corrupting_sheet(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """append_rows with rows='not_a_list' must return structured ValidationError and not modify Sheet1."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    target = tmp_path / "append.xlsx"
    _create_sample_workbook(target)

    compound_server = create_server(mode="compound")
    raw = await compound_server.call_tool(
        "excel_data",
        {
            "action": "append_rows",
            "filename": str(target),
            "params": {"sheet_name": "Sheet1", "rows": "not_a_list"},
        },
    )
    res = _extract_tool_payload(raw)
    assert res["status"] == "error"
    assert res["error_type"] == "ValidationError"
    assert res["operation"] == "excel_data.append_rows"
    assert isinstance(res.get("details", {}).get("validation_errors"), list)
    assert len(res["details"]["validation_errors"]) >= 1
    first_err = res["details"]["validation_errors"][0]
    assert first_err["field"] == "rows"
    assert "list" in first_err["reason"].lower()
    assert "list" in first_err["expected_type"].lower()

    # Confirm Sheet1 was never modified
    wb = openpyxl.load_workbook(target)
    try:
        ws = wb["Sheet1"]
        rows = [[cell.value for cell in row] for row in ws.iter_rows()]
        assert len(rows) == 3
        assert rows[0] == ["Item", "Qty"]
        assert rows[1] == ["Alpha", 10]
        assert rows[2] == ["Beta", 20]
    finally:
        wb.close()


@pytest.mark.asyncio
async def test_insert_rows_columns_coerces_string_ints_in_compound_and_full(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """insert_rows_columns with index='2', amount='3' must coerce strings to ints without TypeError."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    target_compound = tmp_path / "insert_compound.xlsx"
    target_full = tmp_path / "insert_full.xlsx"
    _create_sample_workbook(target_compound)
    _create_sample_workbook(target_full)

    compound_server = create_server(mode="compound")
    raw_compound = await compound_server.call_tool(
        "excel_data",
        {
            "action": "insert_rows_columns",
            "filename": str(target_compound),
            "params": {
                "sheet_name": "Sheet1",
                "dimension": "row",
                "index": "2",
                "amount": "3",
            },
        },
    )
    res_compound = _extract_tool_payload(raw_compound)
    assert res_compound["status"] == "success"

    full_server = create_server(mode="full")
    raw_full = await full_server.call_tool(
        "excel_insert_rows_columns",
        {
            "filename": str(target_full),
            "sheet_name": "Sheet1",
            "dimension": "row",
            "index": "2",
            "amount": "3",
        },
    )
    res_full = _extract_tool_payload(raw_full)
    assert res_full["status"] == "success"

    wb_c = openpyxl.load_workbook(target_compound)
    wb_f = openpyxl.load_workbook(target_full)
    try:
        assert wb_c["Sheet1"].max_row == wb_f["Sheet1"].max_row == 6
    finally:
        wb_c.close()
        wb_f.close()


def test_literal_and_scalar_validation_errors_before_file_io(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Invalid Literal values and uncoercible scalars return structured errors without touching disk."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    missing_file = str(tmp_path / "does_not_exist.xlsx")

    bad_dim = excel_data(
        "insert_rows_columns",
        missing_file,
        {"dimension": "diagonal", "index": 1},
    )
    assert bad_dim["status"] == "error"
    assert bad_dim["error_type"] == "ValidationError"
    assert bad_dim["validation_errors"][0]["field"] == "dimension"
    assert "Literal" in bad_dim["validation_errors"][0]["expected_type"]

    bad_int = excel_data(
        "insert_rows_columns",
        missing_file,
        {"index": "not_an_int"},
    )
    assert bad_int["status"] == "error"
    assert bad_int["error_type"] == "ValidationError"
    assert bad_int["validation_errors"][0]["field"] == "index"

    bad_bool = excel_format(
        "protect_sheet",
        missing_file,
        {"enabled": "not_a_bool"},
    )
    assert bad_bool["status"] == "error"
    assert bad_bool["error_type"] == "ValidationError"
    assert bad_bool["validation_errors"][0]["field"] == "enabled"

    bad_val_type = excel_format(
        "add_data_validation",
        missing_file,
        {"cell_range": "A1:A5", "validation_type": "invalid_rule", "formula1": "1"},
    )
    assert bad_val_type["status"] == "error"
    assert bad_val_type["error_type"] == "ValidationError"
    assert bad_val_type["validation_errors"][0]["field"] == "validation_type"


@pytest.mark.asyncio
async def test_compound_list_tools_exposes_typed_schemas_matching_full_mode() -> None:
    """list_tools() in compound mode must expose typed action schemas matching full mode."""
    compound_server = create_server(mode="compound")
    full_server = create_server(mode="full")

    compound_tools = await compound_server.list_tools()
    full_tools = await full_server.list_tools()

    assert len(compound_tools) == 8
    assert len(full_tools) == 33

    compound_by_name = {t.name: t.to_mcp_tool().input_schema for t in compound_tools}
    full_by_name = {t.name: t.to_mcp_tool().input_schema for t in full_tools}

    covered_actions = 0
    for group, actions in COMPOUND_REGISTRY.items():
        tool_name = f"excel_{group}"
        schema = compound_by_name[tool_name]

        # Must be a valid JSON Schema Draft 2020-12
        jsonschema.Draft202012Validator.check_schema(schema)

        assert schema["type"] == "object"
        assert schema["additionalProperties"] is False
        assert schema["required"] == ["action"]
        assert schema["properties"]["action"]["enum"] == list(actions.keys())

        # params must NOT be an opaque dict with additionalProperties: true
        params_schema = schema["properties"]["params"]
        assert "anyOf" in params_schema
        for entry in params_schema["anyOf"]:
            assert entry.get("additionalProperties") is not True

        branches = _resolve_params_branches(schema)
        assert set(branches.keys()) == {f"{a}_params" for a in actions}

        for action_name, spec in actions.items():
            covered_actions += 1
            action_branch = branches[f"{action_name}_params"]
            full_schema = full_by_name[spec.full_name]

            # Every parameter from the full-mode handler must be exposed with matching type/enum/default
            full_props = full_schema.get("properties", {})
            compound_props = action_branch.get("properties", {})
            assert set(compound_props.keys()) == set(full_props.keys())

            for prop_name, full_prop in full_props.items():
                comp_prop = compound_props[prop_name]
                if "type" in full_prop:
                    assert comp_prop.get("type") == full_prop["type"]
                if "enum" in full_prop:
                    assert comp_prop.get("enum") == full_prop["enum"]
                if "default" in full_prop:
                    assert comp_prop.get("default") == full_prop["default"]

    assert covered_actions == 30


def test_build_group_input_schema_uses_defs_and_caches_models() -> None:
    """build_group_input_schema produces shared $defs and CompoundActionSpec caches params_model."""
    for group, actions in COMPOUND_REGISTRY.items():
        schema = build_group_input_schema(group)
        jsonschema.Draft202012Validator.check_schema(schema)
        assert "$defs" in schema
        assert {f"{a}_params" for a in actions}.issubset(set(schema["$defs"].keys()))
        for spec in actions.values():
            assert spec.params_model is spec.params_model

    with pytest.raises(KeyError, match="Unknown compound group"):
        build_group_input_schema("nonexistent")


class _NestedConfig(BaseModel):
    flag: bool = True


def test_compound_schema_helper_edge_cases() -> None:
    """Verify docstring parsing, **kwargs models, unannotated params, and nested $defs hoisting."""

    def _sample_handler(
        a: int,
        cfg: _NestedConfig | None = None,
        unannotated=None,  # type: ignore[no-untyped-def]
        **extra: Any,
    ) -> dict[str, Any]:
        """Do sample work.

        Args:
            a (int): First integer parameter
                spanning two lines.
            cfg: Nested configuration object.

        Returns:
            Result dict.
        """
        return {"a": a, "cfg": cfg, "unannotated": unannotated, "extra": extra}

    docs = _extract_param_descriptions(_sample_handler)
    assert docs["a"] == "First integer parameter spanning two lines."
    assert docs["cfg"] == "Nested configuration object."
    assert _extract_param_descriptions(lambda x: x) == {}

    model = build_action_model(_sample_handler, "sample_params")
    assert model.model_config.get("extra") == "allow"
    validated = model.model_validate({"a": "5", "custom_key": "ok"})
    assert validated.model_dump()["a"] == 5
    assert validated.model_extra == {"custom_key": "ok"}

    spec = CompoundActionSpec(
        handler=_sample_handler,
        summary="Sample action.",
        full_name="excel_sample_action",
    )
    group_schema = build_compound_group_schema("sample", {"run": spec})
    jsonschema.Draft202012Validator.check_schema(group_schema)
    assert "_NestedConfig" in group_schema["$defs"]
    assert "run_params" in group_schema["$defs"]


@pytest.mark.asyncio
async def test_compound_schema_stays_compact_vs_full_mode() -> None:
    """Compound tools/list payload must stay at least 30% smaller than full mode."""
    compound_tools = await create_server(mode="compound").list_tools()
    full_tools = await create_server(mode="full").list_tools()

    compound_bytes = len(
        json.dumps(
            [
                t.to_mcp_tool().model_dump(by_alias=True, exclude_none=True)
                for t in compound_tools
            ],
            separators=(",", ":"),
        ).encode("utf-8")
    )
    full_bytes = len(
        json.dumps(
            [
                t.to_mcp_tool().model_dump(by_alias=True, exclude_none=True)
                for t in full_tools
            ],
            separators=(",", ":"),
        ).encode("utf-8")
    )
    reduction = (full_bytes - compound_bytes) / full_bytes
    assert reduction >= 0.30, (
        f"Expected >=30% compound schema reduction vs full, got {reduction:.1%} "
        f"({compound_bytes} B vs {full_bytes} B)"
    )
