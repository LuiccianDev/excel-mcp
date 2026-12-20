"""Automated MCP schema contract tests for full and compound server modes."""

from __future__ import annotations

import asyncio
from pathlib import Path
from typing import Any

import openpyxl
import pytest
from pydantic import ValidationError as PydanticValidationError

from excel_mcp.core.builder import SheetChartSpec, SheetDataValidationSpec, SheetSpec
from excel_mcp.core.chart import ChartStyleSpec
from excel_mcp.core.formatting import (
    CellProtectionSpec,
    ConditionalFormatFillSpec,
    ConditionalFormatParamsSpec,
    ConditionalFormatSpec,
)
from excel_mcp.server import create_server
from excel_mcp.tools.batch_tools import build_workbook
from excel_mcp.tools.compound_tools import (
    COMPOUND_REGISTRY,
    excel_data,
    excel_format,
)
from excel_mcp.tools.format_tools import format_range_excel
from excel_mcp.tools.graphics_tools import create_chart


def _find_opaque_objects(node: Any, path: str = "") -> list[str]:
    """Recursively collect JSON Schema paths that emit opaque additionalProperties: true objects."""
    issues: list[str] = []
    if isinstance(node, dict):
        if (
            node.get("type") == "object"
            and node.get("additionalProperties") is True
            and not node.get("properties")
        ):
            issues.append(path or "<root>")
        for key, value in node.items():
            child_path = f"{path}.{key}" if path else key
            issues.extend(_find_opaque_objects(value, child_path))
    elif isinstance(node, list):
        for idx, item in enumerate(node):
            issues.extend(_find_opaque_objects(item, f"{path}[{idx}]"))
    return issues


def _list_server_tools(mode: str) -> dict[str, dict[str, Any]]:
    """Instantiate FastMCP server in the given mode and return tool_name -> inputSchema."""
    server = create_server(mode=mode)
    tools = asyncio.run(server.list_tools())
    return {tool.name: tool.parameters for tool in tools}


def test_full_mode_all_33_tools_have_strict_schemas() -> None:
    """Every tool in full mode must emit a strict, documented, non-opaque inputSchema."""
    schemas = _list_server_tools("full")
    assert len(schemas) == 33

    for tool_name, schema in sorted(schemas.items()):
        assert "anyOf" not in schema, f"{tool_name} must not emit root-level anyOf"
        properties = schema.get("properties", {})
        required = set(schema.get("required", []))

        assert "file_path" not in properties, (
            f"{tool_name} must not expose legacy file_path parameter"
        )

        if tool_name == "excel_list_documents":
            assert set(properties.keys()) <= {"pattern", "offset", "limit"}
            assert required == set()
        else:
            assert "filename" in required, (
                f"{tool_name} must declare 'filename' in required"
            )

        missing_descriptions = [
            param
            for param, param_schema in properties.items()
            if not str(param_schema.get("description", "")).strip()
        ]
        assert missing_descriptions == [], (
            f"{tool_name} has undocumented parameters: {missing_descriptions}"
        )

        opaque_paths = _find_opaque_objects(schema)
        assert opaque_paths == [], (
            f"{tool_name} exposes opaque additionalProperties:true objects at {opaque_paths}"
        )


def test_full_mode_promoted_domain_required_parameters() -> None:
    """Promoted domain parameters must appear in required arrays of full-mode schemas."""
    schemas = _list_server_tools("full")
    expected_required = {
        "excel_build_workbook": {"filename", "sheets"},
        "excel_batch_write_data": {"filename", "data_matrix"},
        "excel_append_rows": {"filename", "rows"},
        "excel_create_table": {"filename", "range_string"},
        "excel_sort_range": {"filename", "range_string", "key_column"},
        "excel_add_data_validation": {"filename", "cell_range", "formula1"},
        "excel_find_cells": {"filename", "query"},
    }
    for tool_name, expected in expected_required.items():
        actual = set(schemas[tool_name].get("required", []))
        assert expected <= actual, (
            f"{tool_name} required={actual} is missing {expected - actual}"
        )


def _extract_object_variant(prop_schema: dict[str, Any]) -> dict[str, Any]:
    """Return the object schema from a direct object property or an optional anyOf union."""
    if prop_schema.get("type") == "object":
        return prop_schema
    for branch in prop_schema.get("anyOf", []):
        if isinstance(branch, dict) and branch.get("type") == "object":
            return branch
    raise AssertionError(f"No object schema found in {prop_schema!r}")


def test_pydantic_models_expose_explicit_properties_and_forbid_extras() -> None:
    """excel_build_workbook, excel_format_range, and excel_create_chart must declare explicit sub-schemas."""
    schemas = _list_server_tools("full")

    sheet_item = schemas["excel_build_workbook"]["properties"]["sheets"]["items"]
    assert sheet_item.get("additionalProperties") is False
    sheet_props = sheet_item["properties"]
    assert {
        "name",
        "headers",
        "rows",
        "chart",
        "charts",
        "data_validations",
        "auto_totals",
        "freeze_panes",
        "auto_filter",
    } <= set(sheet_props.keys())

    chart_obj = _extract_object_variant(sheet_props["chart"])
    assert chart_obj.get("additionalProperties") is False
    assert {"type", "title", "data_column", "label_column", "position"} <= set(
        chart_obj["properties"].keys()
    )

    dv_obj = _extract_object_variant(sheet_props["data_validations"])
    assert dv_obj.get("additionalProperties") is False
    assert {"range", "cell_range", "type", "validation_type", "formula1"} <= set(
        dv_obj["properties"].keys()
    )

    fmt_props = schemas["excel_format_range"]["properties"]
    protection_obj = _extract_object_variant(fmt_props["protection"])
    assert protection_obj.get("additionalProperties") is False
    assert set(protection_obj["properties"].keys()) == {"locked", "hidden"}

    cf_obj = _extract_object_variant(fmt_props["conditional_format"])
    assert cf_obj.get("additionalProperties") is False
    assert set(cf_obj["properties"].keys()) == {"type", "params"}
    cf_params = cf_obj["properties"]["params"]
    assert cf_params.get("additionalProperties") is False
    assert {"operator", "formula", "fill", "color", "icon_style"} <= set(
        cf_params["properties"].keys()
    )

    style_obj = _extract_object_variant(
        schemas["excel_create_chart"]["properties"]["style"]
    )
    assert style_obj.get("additionalProperties") is False
    assert {
        "show_legend",
        "legend_position",
        "show_data_labels",
        "grid_lines",
    } <= set(style_obj["properties"].keys())

    with pytest.raises(PydanticValidationError):
        SheetChartSpec.model_validate({"type": "bar", "unknown_key": 1})
    with pytest.raises(PydanticValidationError):
        SheetDataValidationSpec.model_validate({"range": "A1:A5", "unknown_key": 1})
    with pytest.raises(PydanticValidationError):
        CellProtectionSpec.model_validate({"locked": True, "unknown_key": 1})
    with pytest.raises(PydanticValidationError):
        ConditionalFormatSpec.model_validate({"type": "cell_is", "unknown_key": 1})
    with pytest.raises(PydanticValidationError):
        ChartStyleSpec.model_validate({"show_legend": True, "unknown_key": 1})


def test_typed_models_execute_end_to_end(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Pydantic model instances work end-to-end with build_workbook, format_range_excel, and create_chart."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    workbook_path = tmp_path / "typed_models.xlsx"

    build_res = build_workbook(
        filename=str(workbook_path),
        sheets=[
            SheetSpec(
                name="Sales",
                headers=["Region", "Amount"],
                rows=[["North", 100], ["South", 200]],
                chart=SheetChartSpec(
                    type="bar", title="Sales Chart", data_column=2, label_column=1
                ),
                data_validations=[
                    SheetDataValidationSpec(
                        range="A2:A3",
                        type="list",
                        formula1='"North,South"',
                    )
                ],
            )
        ],
    )
    assert build_res["status"] == "success"

    fmt_res = format_range_excel(
        filename=str(workbook_path),
        sheet_name="Sales",
        start_cell="B2",
        end_cell="B3",
        protection=CellProtectionSpec(locked=False, hidden=True),
        conditional_format=ConditionalFormatSpec(
            type="cell_is",
            params=ConditionalFormatParamsSpec(
                operator="greaterThan",
                formula=["150"],
                fill=ConditionalFormatFillSpec(fgColor="FFC7CE"),
            ),
        ),
    )
    assert fmt_res["status"] == "success"

    chart_res = create_chart(
        filename=str(workbook_path),
        sheet_name="Sales",
        data_range="A1:B3",
        chart_type="line",
        target_cell="E2",
        style=ChartStyleSpec(
            show_legend=True,
            legend_position="b",
            show_data_labels=True,
            grid_lines=True,
        ),
    )
    assert chart_res["status"] == "success"

    wb = openpyxl.load_workbook(workbook_path)
    ws = wb["Sales"]
    assert ws["B2"].protection.locked is False
    assert ws["B2"].protection.hidden is True
    assert len(ws.data_validations.dataValidation) == 1
    assert len(ws._charts) == 2
    wb.close()


def test_compound_mode_signature_meta_detects_required_params() -> None:
    """CompoundActionSpec.signature_meta must automatically infer required params from unified signatures."""
    schemas = _list_server_tools("compound")
    assert len(schemas) == 8

    expected_compound_required = {
        ("data", "append_rows"): ("filename", "rows"),
        ("data", "sort_range"): ("filename", "range_string", "key_column"),
        ("data", "find_cells"): ("filename", "query"),
        ("data", "profile_sheet"): ("filename",),
        ("format", "create_table"): ("filename", "range_string"),
        ("format", "add_data_validation"): ("filename", "cell_range", "formula1"),
        ("format", "protect_sheet"): ("filename",),
        ("format", "configure_page_setup"): ("filename",),
    }
    for (group, action), expected in expected_compound_required.items():
        spec = COMPOUND_REGISTRY[group][action]
        _, required, _, _ = spec.signature_meta
        assert required == expected, (
            f"COMPOUND_REGISTRY[{group!r}][{action!r}].signature_meta required={required} != {expected}"
        )

    missing_sort = excel_data("sort_range", "sample.xlsx", {})
    assert missing_sort["status"] == "error"
    assert "range_string" in missing_sort["message"]
    assert "key_column" in missing_sort["message"]

    missing_dv = excel_format("add_data_validation", "sample.xlsx", {})
    assert missing_dv["status"] == "error"
    assert "cell_range" in missing_dv["message"]
    assert "formula1" in missing_dv["message"]
