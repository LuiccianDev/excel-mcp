"""Tests for single-channel MCP serialization and generic output_schema suppression."""

from __future__ import annotations

import asyncio
import json
from pathlib import Path
from typing import Any

import pytest
from fastmcp import Client
from fastmcp.tools import ToolResult
from mcp.types import TextContent

from excel_mcp.server import create_server, is_structured_content_enabled
from excel_mcp.tools.register_tools import register_all_tools
from excel_mcp.utils.metrics import MetricTracker


@pytest.mark.parametrize(
    ("mode", "expected_count"),
    [("compound", 8), ("full", 33)],
)
def test_list_tools_omits_output_schema_in_compound_and_full_modes(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
    mode: str,
    expected_count: int,
) -> None:
    """Every registered tool must omit generic output_schema in compound and full modes."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    monkeypatch.delenv("EXCEL_MCP_STRUCTURED_CONTENT", raising=False)

    async def _list() -> list[Any]:
        mcp = create_server(mode=mode)
        async with Client(mcp) as client:
            return await client.list_tools()

    tools = asyncio.run(_list())
    assert len(tools) == expected_count
    assert [tool.name for tool in tools if tool.output_schema is not None] == []


def test_call_tool_returns_single_text_channel_without_structured_content(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    """excel_workbook(list) and excel_data(read) emit one TextContent block and no structured_content."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    monkeypatch.delenv("EXCEL_MCP_STRUCTURED_CONTENT", raising=False)
    xlsx_path = tmp_path / "sales.xlsx"

    async def _run() -> tuple[Any, Any]:
        mcp = create_server(mode="compound")
        async with Client(mcp) as client:
            await client.call_tool(
                "excel_build_workbook",
                {
                    "filename": str(xlsx_path),
                    "sheets": [
                        {
                            "name": "Data",
                            "headers": ["Item", "Qty"],
                            "rows": [["Widget", 10], ["Gadget", 25]],
                        }
                    ],
                },
            )
            list_res = await client.call_tool("excel_workbook", {"action": "list"})
            read_res = await client.call_tool(
                "excel_data",
                {
                    "action": "read",
                    "filename": str(xlsx_path),
                    "params": {
                        "sheet_name": "Data",
                        "start_cell": "A1",
                        "end_cell": "B3",
                    },
                },
            )
            return list_res, read_res

    list_res, read_res = asyncio.run(_run())

    for result in (list_res, read_res):
        assert result.structured_content is None
        assert len(result.content) == 1
        assert isinstance(result.content[0], TextContent)
        payload = json.loads(result.content[0].text)
        assert isinstance(payload, dict)
        assert payload["status"] == "success"


def test_structured_content_env_flag_restores_dual_channel(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    """EXCEL_MCP_STRUCTURED_CONTENT=1 opts back into structured_content emission."""
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))

    monkeypatch.delenv("EXCEL_MCP_STRUCTURED_CONTENT", raising=False)
    assert is_structured_content_enabled() is False

    monkeypatch.setenv("EXCEL_MCP_STRUCTURED_CONTENT", "false")
    assert is_structured_content_enabled() is False

    monkeypatch.setenv("EXCEL_MCP_STRUCTURED_CONTENT", "1")
    assert is_structured_content_enabled() is True

    async def _call() -> Any:
        mcp = create_server(mode="compound")
        async with Client(mcp) as client:
            return await client.call_tool("excel_workbook", {"action": "list"})

    result = asyncio.run(_call())
    assert isinstance(result.structured_content, dict)
    assert result.structured_content["status"] == "success"
    assert len(result.content) == 1
    assert isinstance(result.content[0], TextContent)
    assert json.loads(result.content[0].text) == result.structured_content


def test_metrics_integration_records_success_and_error_with_single_channel(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    """EXCEL_MCP_METRICS_LOG records accurate status and error_type with single-channel output."""
    metrics_file = tmp_path / "metrics.jsonl"
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(metrics_file))
    monkeypatch.delenv("EXCEL_MCP_STRUCTURED_CONTENT", raising=False)

    async def _run() -> tuple[Any, Any]:
        mcp = create_server(mode="compound")
        async with Client(mcp) as client:
            ok_res = await client.call_tool("excel_workbook", {"action": "list"})
            err_res = await client.call_tool(
                "excel_data",
                {
                    "action": "read",
                    "filename": str(tmp_path / "missing.xlsx"),
                    "params": {"sheet_name": "Sheet1"},
                },
                raise_on_error=False,
            )
            return ok_res, err_res

    ok_res, err_res = asyncio.run(_run())
    assert ok_res.structured_content is None
    assert err_res.structured_content is None

    err_payload = json.loads(err_res.content[0].text)
    assert err_payload["status"] == "error"

    records = [
        json.loads(line)
        for line in metrics_file.read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]
    assert len(records) == 2

    assert records[0]["tool"] == "excel_workbook"
    assert records[0]["action"] == "list"
    assert records[0]["status"] == "success"
    assert "error_type" not in records[0]

    assert records[1]["tool"] == "excel_data"
    assert records[1]["action"] == "read"
    assert records[1]["status"] == "error"
    assert records[1]["error_type"] == err_payload["error_type"]


def test_metric_tracker_observe_result_parses_text_content_fallback() -> None:
    """MetricTracker.observe_result falls back to content[0].text JSON when structured_content is None."""
    error_result = ToolResult(
        content=[
            TextContent(
                type="text",
                text=json.dumps({"status": "error", "error_type": "ValidationError"}),
            )
        ],
        structured_content=None,
    )
    tracker = MetricTracker()
    tracker.observe_result(error_result)
    assert tracker.status == "error"
    assert tracker.error_type == "ValidationError"

    ok_result = ToolResult(
        content=[TextContent(type="text", text=json.dumps({"status": "success"}))],
        structured_content=None,
    )
    ok_tracker = MetricTracker()
    ok_tracker.observe_result(ok_result)
    assert ok_tracker.status == "success"
    assert ok_tracker.error_type is None

    non_json_err = ToolResult(
        content=[TextContent(type="text", text="plain error message")],
        structured_content=None,
        is_error=True,
    )
    non_json_tracker = MetricTracker()
    non_json_tracker.observe_result(non_json_err)
    assert non_json_tracker.status == "error"
    assert non_json_tracker.error_type == "ToolError"

    list_json_result = ToolResult(
        content=[TextContent(type="text", text="[1, 2, 3]")],
        structured_content=None,
    )
    list_tracker = MetricTracker()
    list_tracker.observe_result(list_json_result)
    assert list_tracker.status == "success"
    assert list_tracker.error_type is None


def test_register_tools_fallback_preserves_annotations_without_output_schema() -> None:
    """_reg preserves ToolAnnotations when a test double does not accept output_schema."""
    recorded_annotations: dict[str, Any] = {}

    class _NoOutputSchemaMCP:
        def tool(self, name: str, annotations: Any = None) -> Any:
            recorded_annotations[name] = annotations
            return lambda fn: fn

    register_all_tools(_NoOutputSchemaMCP(), mode="compound")
    assert len(recorded_annotations) == 8
    assert getattr(recorded_annotations["excel_workbook"], "destructive_hint", False)

    recorded_minimal: list[str] = []

    class _MinimalMCP:
        def tool(self, name: str) -> Any:
            recorded_minimal.append(name)
            return lambda fn: fn

    with pytest.raises(TypeError):
        register_all_tools(_MinimalMCP(), mode="compound")
