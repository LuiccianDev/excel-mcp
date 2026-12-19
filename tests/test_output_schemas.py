"""End-to-end validation of MCP tool outputSchema contracts in full and compound modes."""

from __future__ import annotations

import ast
import asyncio
from pathlib import Path
from typing import Any
from unittest.mock import patch

from fastmcp import FastMCP
import jsonschema
import openpyxl
import pytest

from excel_mcp.models.response_models import (
    BatchWriteResult,
    BuildWorkbookResult,
    ToolResponse,
    WorkbookOutline,
)
from excel_mcp.tools.batch_tools import (
    batch_write_data,
    build_workbook,
    get_workbook_outline,
)
from excel_mcp.tools.register_tools import register_all_tools

ENVELOPE_KEYS = {"status", "data", "message", "error"}
UNTYPED_FALLBACK_SCHEMA = {"additionalProperties": True, "type": "object"}


def _seed_workbook(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Data"
    ws.append(["Category", "Region", "Sales", "Units"])
    ws.append(["Alpha", "North", 100, 10])
    ws.append(["Beta", "South", 200, 20])
    ws.append(["Alpha", "South", 150, 15])
    wb.create_sheet("Extra")
    wb.create_sheet("DeleteMe")
    wb.save(path)
    wb.close()
    return path


def _assert_valid_envelope(
    payload: Any,
    schema: dict[str, Any],
    *,
    expected_status: str,
    tool_name: str,
) -> None:
    assert isinstance(payload, dict), f"{tool_name}: expected dict structured_content"
    assert set(payload.keys()) == ENVELOPE_KEYS, (
        f"{tool_name}: unexpected root keys {set(payload.keys())}"
    )
    assert payload["status"] == expected_status, (
        f"{tool_name}: expected status={expected_status!r}, got {payload!r}"
    )
    if expected_status == "success":
        assert payload["error"] is None
    else:
        assert payload["data"] is None
        assert isinstance(payload["error"], dict)
        assert isinstance(payload["error"].get("error_type"), str)
    jsonschema.validate(instance=payload, schema=schema)


@pytest.mark.parametrize(
    ("mode", "expected_count"),
    [("full", 33), ("compound", 8)],
)
def test_all_registered_tools_publish_typed_output_schemas(
    mode: str, expected_count: int
) -> None:
    """Every registered tool in full and compound modes must expose a strict outputSchema."""
    mcp = FastMCP(f"schema-check-{mode}")
    register_all_tools(mcp, mode=mode)
    tools = asyncio.run(mcp.list_tools())

    assert len(tools) == expected_count
    for tool in tools:
        schema = tool.output_schema
        assert isinstance(schema, dict), f"{tool.name} missing output_schema"
        assert schema != UNTYPED_FALLBACK_SCHEMA, (
            f"{tool.name} fell back to untyped object schema"
        )
        assert schema.get("type") == "object"
        props = schema.get("properties")
        assert isinstance(props, dict)
        assert set(props.keys()) == ENVELOPE_KEYS, (
            f"{tool.name} schema root properties mismatch: {set(props.keys())}"
        )


def test_batch_tools_return_typed_pydantic_models_without_model_dump(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Batch tools must return ToolResponse wrapping typed models without .model_dump()."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))

    batch_tools_src = (
        Path(__file__).resolve().parents[1]
        / "src"
        / "excel_mcp"
        / "tools"
        / "batch_tools.py"
    )
    tree = ast.parse(batch_tools_src.read_text(encoding="utf-8"))
    model_dump_calls = [
        node
        for node in ast.walk(tree)
        if isinstance(node, ast.Call)
        and isinstance(node.func, ast.Attribute)
        and node.func.attr == "model_dump"
    ]
    assert model_dump_calls == []

    target = tmp_path / "typed_batch.xlsx"
    built = build_workbook(
        filename=str(target),
        sheets=[{"name": "Summary", "headers": ["Item", "Value"], "rows": [["A", 1]]}],
    )
    assert isinstance(built, ToolResponse)
    assert built.status == "success"
    assert isinstance(built.data, BuildWorkbookResult)

    outline = get_workbook_outline(filename=str(target))
    assert isinstance(outline, ToolResponse)
    assert outline.status == "success"
    assert isinstance(outline.data, WorkbookOutline)

    written = batch_write_data(
        filename=str(target),
        sheet_name="Summary",
        start_cell="A3",
        data_matrix=[["B", 2]],
    )
    assert isinstance(written, ToolResponse)
    assert written.status == "success"
    assert isinstance(written.data, BatchWriteResult)


def test_all_33_full_mode_tools_success_and_error_validate_against_output_schema(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Execute all 33 full-mode tools (success + error) and validate against outputSchema."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    mcp = FastMCP("full-schema-validation")
    register_all_tools(mcp, mode="full")

    async def _run() -> None:
        tools = await mcp.list_tools()
        tool_schemas = {t.name: t.output_schema for t in tools}
        assert len(tool_schemas) == 33

        wb_path = _seed_workbook(tmp_path / "full_suite.xlsx")
        wb_str = str(wb_path)
        built_str = str(tmp_path / "built.xlsx")
        created_str = str(tmp_path / "created.xlsx")
        outside = "../outside_sandbox.xlsx"

        success_calls: list[tuple[str, dict[str, Any]]] = [
            (
                "excel_build_workbook",
                {
                    "filename": built_str,
                    "sheets": [
                        {"name": "S1", "headers": ["K", "V"], "rows": [["a", 1]]}
                    ],
                },
            ),
            ("excel_get_workbook_outline", {"filename": wb_str}),
            (
                "excel_batch_write_data",
                {
                    "filename": wb_str,
                    "sheet_name": "Extra",
                    "start_cell": "A1",
                    "data_matrix": [["H1", "H2"], [1, 2]],
                },
            ),
            ("excel_create_workbook", {"filename": created_str}),
            ("excel_list_documents", {}),
            ("excel_get_workbook_metadata", {"filename": wb_str}),
            (
                "excel_create_worksheet",
                {"filename": wb_str, "sheet_name": "CreatedSheet"},
            ),
            (
                "excel_copy_worksheet",
                {
                    "filename": wb_str,
                    "source_sheet": "Data",
                    "target_sheet": "DataCopy",
                },
            ),
            (
                "excel_rename_worksheet",
                {
                    "filename": wb_str,
                    "old_name": "CreatedSheet",
                    "new_name": "RenamedSheet",
                },
            ),
            (
                "excel_delete_worksheet",
                {"filename": wb_str, "sheet_name": "DeleteMe"},
            ),
            (
                "excel_read_data",
                {"filename": wb_str, "sheet_name": "Data", "start_cell": "A1"},
            ),
            (
                "excel_write_data",
                {
                    "filename": wb_str,
                    "sheet_name": "RenamedSheet",
                    "data": [["X", 10], ["Y", 20]],
                    "start_cell": "A1",
                },
            ),
            (
                "excel_append_rows",
                {
                    "filename": wb_str,
                    "sheet_name": "RenamedSheet",
                    "rows": [["Z", 30]],
                },
            ),
            (
                "excel_copy_range",
                {
                    "filename": wb_str,
                    "sheet_name": "RenamedSheet",
                    "source_start": "A1",
                    "source_end": "B2",
                    "target_start": "D1",
                },
            ),
            (
                "excel_delete_range",
                {
                    "filename": wb_str,
                    "sheet_name": "RenamedSheet",
                    "start_cell": "D1",
                    "end_cell": "E2",
                },
            ),
            (
                "excel_merge_cells",
                {
                    "filename": wb_str,
                    "sheet_name": "RenamedSheet",
                    "start_cell": "G1",
                    "end_cell": "H1",
                },
            ),
            (
                "excel_unmerge_cells",
                {
                    "filename": wb_str,
                    "sheet_name": "RenamedSheet",
                    "start_cell": "G1",
                    "end_cell": "H1",
                },
            ),
            (
                "excel_insert_rows_columns",
                {
                    "filename": wb_str,
                    "sheet_name": "RenamedSheet",
                    "dimension": "row",
                    "index": 1,
                    "amount": 1,
                },
            ),
            (
                "excel_delete_rows_columns",
                {
                    "filename": wb_str,
                    "sheet_name": "RenamedSheet",
                    "dimension": "row",
                    "index": 1,
                    "amount": 1,
                },
            ),
            (
                "excel_sort_range",
                {
                    "filename": wb_str,
                    "sheet_name": "Data",
                    "range_string": "A1:D4",
                    "key_column": 3,
                    "ascending": True,
                    "has_header": True,
                },
            ),
            (
                "excel_validate_range",
                {
                    "filename": wb_str,
                    "sheet_name": "Data",
                    "start_cell": "A1",
                    "end_cell": "D4",
                },
            ),
            (
                "excel_find_cells",
                {"filename": wb_str, "query": "Alpha", "sheet_name": "Data"},
            ),
            (
                "excel_profile_sheet",
                {"filename": wb_str, "sheet_name": "Data"},
            ),
            (
                "excel_format_range",
                {
                    "filename": wb_str,
                    "sheet_name": "Data",
                    "start_cell": "A1",
                    "end_cell": "D1",
                    "bold": True,
                },
            ),
            (
                "excel_format_sheet",
                {
                    "filename": wb_str,
                    "sheet_name": "Data",
                    "freeze_panes": "A2",
                },
            ),
            (
                "excel_create_table",
                {
                    "filename": wb_str,
                    "sheet_name": "DataCopy",
                    "range_string": "A1:D4",
                    "table_name": "SalesTable",
                },
            ),
            (
                "excel_add_data_validation",
                {
                    "filename": wb_str,
                    "sheet_name": "Data",
                    "cell_range": "B2:B4",
                    "validation_type": "list",
                    "formula1": '"North,South"',
                },
            ),
            (
                "excel_protect_sheet",
                {
                    "filename": wb_str,
                    "sheet_name": "Extra",
                    "enabled": True,
                },
            ),
            (
                "excel_configure_page_setup",
                {
                    "filename": wb_str,
                    "sheet_name": "Data",
                    "orientation": "landscape",
                },
            ),
            (
                "excel_validate_formula_syntax",
                {
                    "filename": wb_str,
                    "sheet_name": "Data",
                    "cell": "C5",
                    "formula": "=SUM(C2:C4)",
                },
            ),
            (
                "excel_apply_formula",
                {
                    "filename": wb_str,
                    "sheet_name": "Data",
                    "cell": "C5",
                    "formula": "=SUM(C2:C4)",
                },
            ),
            (
                "excel_create_chart",
                {
                    "filename": wb_str,
                    "sheet_name": "Data",
                    "data_range": "A1:C4",
                    "chart_type": "bar",
                    "target_cell": "F2",
                    "title": "Sales",
                },
            ),
            (
                "excel_create_pivot_table",
                {
                    "filename": wb_str,
                    "sheet_name": "Data",
                    "data_range": "A1:D4",
                    "rows": ["Category"],
                    "values": ["Sales"],
                },
            ),
        ]

        executed_success: set[str] = set()
        for name, args in success_calls:
            res = await mcp.call_tool(name, args)
            _assert_valid_envelope(
                res.structured_content,
                tool_schemas[name],
                expected_status="success",
                tool_name=name,
            )
            executed_success.add(name)
        assert executed_success == set(tool_schemas.keys())

        error_calls: list[tuple[str, dict[str, Any]]] = [
            ("excel_build_workbook", {"filename": outside, "sheets": []}),
            ("excel_get_workbook_outline", {"filename": outside}),
            (
                "excel_batch_write_data",
                {
                    "filename": outside,
                    "sheet_name": "Data",
                    "start_cell": "A1",
                    "data_matrix": [[1]],
                },
            ),
            ("excel_create_workbook", {"filename": outside}),
            ("excel_get_workbook_metadata", {"filename": outside}),
            (
                "excel_create_worksheet",
                {"filename": outside, "sheet_name": "S1"},
            ),
            (
                "excel_copy_worksheet",
                {
                    "filename": outside,
                    "source_sheet": "Data",
                    "target_sheet": "Copy",
                },
            ),
            (
                "excel_rename_worksheet",
                {"filename": outside, "old_name": "A", "new_name": "B"},
            ),
            (
                "excel_delete_worksheet",
                {"filename": outside, "sheet_name": "Data"},
            ),
            ("excel_read_data", {"filename": outside, "sheet_name": "Data"}),
            (
                "excel_write_data",
                {"filename": outside, "sheet_name": "Data", "data": [[1]]},
            ),
            (
                "excel_append_rows",
                {"filename": outside, "rows": [[1]], "sheet_name": "Data"},
            ),
            (
                "excel_copy_range",
                {
                    "filename": outside,
                    "sheet_name": "Data",
                    "source_start": "A1",
                    "source_end": "A1",
                    "target_start": "B1",
                },
            ),
            (
                "excel_delete_range",
                {"filename": outside, "sheet_name": "Data", "start_cell": "A1"},
            ),
            (
                "excel_merge_cells",
                {
                    "filename": outside,
                    "sheet_name": "Data",
                    "start_cell": "A1",
                    "end_cell": "B1",
                },
            ),
            (
                "excel_unmerge_cells",
                {
                    "filename": outside,
                    "sheet_name": "Data",
                    "start_cell": "A1",
                    "end_cell": "B1",
                },
            ),
            (
                "excel_insert_rows_columns",
                {
                    "filename": outside,
                    "dimension": "row",
                    "index": 1,
                    "amount": 1,
                },
            ),
            (
                "excel_delete_rows_columns",
                {
                    "filename": outside,
                    "dimension": "row",
                    "index": 1,
                    "amount": 1,
                },
            ),
            (
                "excel_sort_range",
                {
                    "filename": outside,
                    "range_string": "A1:B2",
                    "key_column": 1,
                },
            ),
            (
                "excel_validate_range",
                {"filename": outside, "sheet_name": "Data", "start_cell": "A1"},
            ),
            ("excel_find_cells", {"filename": outside, "query": "Alpha"}),
            ("excel_profile_sheet", {"filename": outside, "sheet_name": "Data"}),
            (
                "excel_format_range",
                {"filename": outside, "sheet_name": "Data", "start_cell": "A1"},
            ),
            (
                "excel_format_sheet",
                {"filename": outside, "sheet_name": "Data", "freeze_panes": "A2"},
            ),
            (
                "excel_create_table",
                {
                    "filename": outside,
                    "range_string": "A1:B2",
                    "table_name": "T1",
                },
            ),
            (
                "excel_add_data_validation",
                {
                    "filename": outside,
                    "cell_range": "A1:A2",
                    "validation_type": "list",
                    "formula1": '"A,B"',
                },
            ),
            ("excel_protect_sheet", {"filename": outside, "enabled": True}),
            (
                "excel_configure_page_setup",
                {"filename": outside, "orientation": "landscape"},
            ),
            (
                "excel_validate_formula_syntax",
                {
                    "filename": outside,
                    "sheet_name": "Data",
                    "cell": "A1",
                    "formula": "=SUM(A1:A2)",
                },
            ),
            (
                "excel_apply_formula",
                {
                    "filename": outside,
                    "sheet_name": "Data",
                    "cell": "A1",
                    "formula": "=SUM(A1:A2)",
                },
            ),
            (
                "excel_create_chart",
                {
                    "filename": outside,
                    "sheet_name": "Data",
                    "data_range": "A1:B2",
                    "chart_type": "bar",
                    "target_cell": "D1",
                },
            ),
            (
                "excel_create_pivot_table",
                {
                    "filename": outside,
                    "sheet_name": "Data",
                    "data_range": "A1:D4",
                    "rows": ["Category"],
                    "values": ["Sales"],
                },
            ),
        ]

        executed_error: set[str] = set()
        for name, args in error_calls:
            res = await mcp.call_tool(name, args)
            _assert_valid_envelope(
                res.structured_content,
                tool_schemas[name],
                expected_status="error",
                tool_name=name,
            )
            executed_error.add(name)

        with patch(
            "excel_mcp.tools.excel_tools.list_excel_files_in_directory",
            side_effect=RuntimeError("simulated directory error"),
        ):
            list_err = await mcp.call_tool("excel_list_documents", {})
            _assert_valid_envelope(
                list_err.structured_content,
                tool_schemas["excel_list_documents"],
                expected_status="error",
                tool_name="excel_list_documents",
            )
            executed_error.add("excel_list_documents")

        assert executed_error == set(tool_schemas.keys())

    asyncio.run(_run())


def test_all_8_compound_mode_tools_success_and_error_validate_against_output_schema(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Execute all 8 compound-mode tools (success + error) and validate against outputSchema."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    mcp = FastMCP("compound-schema-validation")
    register_all_tools(mcp, mode="compound")

    async def _run() -> None:
        tools = await mcp.list_tools()
        tool_schemas = {t.name: t.output_schema for t in tools}
        assert len(tool_schemas) == 8

        wb_path = _seed_workbook(tmp_path / "compound_suite.xlsx")
        wb_str = str(wb_path)
        built_str = str(tmp_path / "compound_built.xlsx")
        outside = "../outside_sandbox.xlsx"

        success_calls: list[tuple[str, dict[str, Any]]] = [
            (
                "excel_build_workbook",
                {
                    "filename": built_str,
                    "sheets": [
                        {"name": "S1", "headers": ["K", "V"], "rows": [["a", 1]]}
                    ],
                },
            ),
            ("excel_get_workbook_outline", {"filename": wb_str}),
            (
                "excel_batch_write_data",
                {
                    "filename": wb_str,
                    "sheet_name": "Extra",
                    "start_cell": "A1",
                    "data_matrix": [["A", "B"], [1, 2]],
                },
            ),
            ("excel_workbook", {"action": "list"}),
            (
                "excel_workbook",
                {"action": "metadata", "filename": wb_str},
            ),
            (
                "excel_data",
                {
                    "action": "read",
                    "filename": wb_str,
                    "params": {"sheet_name": "Data", "start_cell": "A1"},
                },
            ),
            (
                "excel_data",
                {
                    "action": "find_cells",
                    "filename": wb_str,
                    "params": {"query": "Alpha", "sheet_name": "Data"},
                },
            ),
            (
                "excel_format",
                {
                    "action": "format_range",
                    "filename": wb_str,
                    "params": {
                        "sheet_name": "Data",
                        "start_cell": "A1",
                        "end_cell": "D1",
                        "bold": True,
                    },
                },
            ),
            (
                "excel_formula",
                {
                    "action": "apply",
                    "filename": wb_str,
                    "params": {
                        "sheet_name": "Data",
                        "cell": "C5",
                        "formula": "=SUM(C2:C4)",
                    },
                },
            ),
            (
                "excel_analytics",
                {
                    "action": "create_chart",
                    "filename": wb_str,
                    "params": {
                        "sheet_name": "Data",
                        "data_range": "A1:C4",
                        "chart_type": "bar",
                        "target_cell": "F2",
                    },
                },
            ),
            (
                "excel_analytics",
                {
                    "action": "create_pivot_table",
                    "filename": wb_str,
                    "params": {
                        "sheet_name": "Data",
                        "data_range": "A1:D4",
                        "rows": ["Category"],
                        "values": ["Sales"],
                    },
                },
            ),
        ]

        executed_success: set[str] = set()
        for name, args in success_calls:
            res = await mcp.call_tool(name, args)
            _assert_valid_envelope(
                res.structured_content,
                tool_schemas[name],
                expected_status="success",
                tool_name=name,
            )
            executed_success.add(name)
        assert executed_success == set(tool_schemas.keys())

        error_calls: list[tuple[str, dict[str, Any]]] = [
            ("excel_build_workbook", {"filename": outside, "sheets": []}),
            ("excel_get_workbook_outline", {"filename": outside}),
            (
                "excel_batch_write_data",
                {
                    "filename": outside,
                    "sheet_name": "Data",
                    "start_cell": "A1",
                    "data_matrix": [[1]],
                },
            ),
            ("excel_workbook", {"action": "metadata", "filename": outside}),
            (
                "excel_data",
                {
                    "action": "read",
                    "filename": outside,
                    "params": {"sheet_name": "Data"},
                },
            ),
            (
                "excel_format",
                {
                    "action": "format_range",
                    "filename": outside,
                    "params": {"sheet_name": "Data", "start_cell": "A1"},
                },
            ),
            (
                "excel_formula",
                {
                    "action": "apply",
                    "filename": outside,
                    "params": {
                        "sheet_name": "Data",
                        "cell": "A1",
                        "formula": "=SUM(A1:A2)",
                    },
                },
            ),
            (
                "excel_analytics",
                {
                    "action": "create_chart",
                    "filename": outside,
                    "params": {
                        "sheet_name": "Data",
                        "data_range": "A1:B2",
                        "chart_type": "bar",
                        "target_cell": "D1",
                    },
                },
            ),
        ]

        executed_error: set[str] = set()
        for name, args in error_calls:
            res = await mcp.call_tool(name, args)
            _assert_valid_envelope(
                res.structured_content,
                tool_schemas[name],
                expected_status="error",
                tool_name=name,
            )
            executed_error.add(name)
        assert executed_error == set(tool_schemas.keys())

    asyncio.run(_run())
