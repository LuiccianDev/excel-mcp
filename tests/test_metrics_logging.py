"""Tests for optional JSONL tool execution metrics via EXCEL_MCP_METRICS_LOG."""

import asyncio
import json
from pathlib import Path

from excel_mcp.utils.guards import tool_guard


def test_metrics_disabled_by_default(monkeypatch, tmp_path: Path) -> None:
    monkeypatch.delenv("EXCEL_MCP_METRICS_LOG", raising=False)
    metrics_file = tmp_path / "metrics.jsonl"

    @tool_guard("sample_tool")
    def ok_tool() -> dict[str, str]:
        return {"status": "success"}

    result = ok_tool()
    assert result == {"status": "success"}
    assert not metrics_file.exists()


def test_metrics_records_success_and_error(monkeypatch, tmp_path: Path) -> None:
    metrics_file = tmp_path / "nested" / "metrics.jsonl"
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(metrics_file))

    @tool_guard("excel_data")
    def ok_tool(action: str = "read") -> dict[str, str]:
        return {"status": "success", "action": action}

    @tool_guard("excel_data")
    def fail_tool(action: str = "write") -> dict[str, str]:
        raise ValueError("bad input")

    assert ok_tool(action="read")["status"] == "success"
    err = fail_tool(action="write")
    assert err["status"] == "error"

    lines = [
        json.loads(line)
        for line in metrics_file.read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]
    assert len(lines) == 2

    assert lines[0]["tool"] == "excel_data"
    assert lines[0]["action"] == "read"
    assert lines[0]["status"] == "success"
    assert isinstance(lines[0]["duration_ms"], float)
    assert "timestamp" in lines[0]

    assert lines[1]["tool"] == "excel_data"
    assert lines[1]["action"] == "write"
    assert lines[1]["status"] == "error"
    assert lines[1]["error_type"] == "ValueError"
    assert isinstance(lines[1]["duration_ms"], float)


def test_metrics_async_tool_and_non_dict_return(monkeypatch, tmp_path: Path) -> None:
    metrics_file = tmp_path / "async_metrics.jsonl"
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(metrics_file))

    @tool_guard("async_sample")
    async def async_ok() -> str:
        return "plain-text"

    result = asyncio.run(async_ok())
    assert result == "plain-text"

    records = [
        json.loads(line)
        for line in metrics_file.read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]
    assert len(records) == 1
    assert records[0]["tool"] == "async_sample"
    assert records[0]["status"] == "success"


def test_metrics_unwritable_path_does_not_fail_tool(
    monkeypatch, tmp_path: Path
) -> None:
    # Point EXCEL_MCP_METRICS_LOG to an existing directory so open("a") raises IsADirectoryError/PermissionError
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(tmp_path))

    @tool_guard("resilient_tool")
    def ok_tool() -> dict[str, str]:
        return {"status": "success"}

    assert ok_tool() == {"status": "success"}


def test_server_middleware_records_single_pass_and_io_phases(
    monkeypatch, tmp_path: Path
) -> None:
    from excel_mcp.server import create_server

    metrics_file = tmp_path / "server_metrics.jsonl"
    xlsx_file = tmp_path / "sample.xlsx"
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(metrics_file))
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))

    async def run_calls() -> None:
        mcp = create_server()
        await mcp.call_tool(
            "excel_build_workbook",
            {
                "filename": str(xlsx_file),
                "sheets": [
                    {
                        "name": "Ventas",
                        "headers": ["Producto", "Cantidad"],
                        "rows": [["Laptop", 3]],
                    }
                ],
            },
        )
        await mcp.call_tool("excel_get_workbook_outline", {"filename": str(xlsx_file)})

    asyncio.run(run_calls())

    records = [
        json.loads(line)
        for line in metrics_file.read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]
    assert len(records) == 2
    assert records[0]["tool"] == "excel_build_workbook"
    assert records[0]["status"] == "success"
    assert "io_save_ms" in records[0]["phases"]

    assert records[1]["tool"] == "excel_get_workbook_outline"
    assert records[1]["status"] == "success"
    assert "io_read_ms" in records[1]["phases"]
    assert records[1]["request_bytes"] > 0
    assert records[1]["response_bytes"] > 0
    assert records[1]["estimated_tokens"] == (records[1]["response_bytes"] + 3) // 4
    assert records[1]["truncated"] is False


def test_server_middleware_records_payload_bytes_and_truncation(
    monkeypatch, tmp_path: Path
) -> None:
    from excel_mcp.server import create_server

    metrics_file = tmp_path / "payload_metrics.jsonl"
    xlsx_file = tmp_path / "items.xlsx"
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(metrics_file))
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))

    async def run_calls() -> int:
        mcp = create_server()
        await mcp.call_tool(
            "excel_build_workbook",
            {
                "filename": str(xlsx_file),
                "sheets": [
                    {
                        "name": "Data",
                        "headers": ["Item"],
                        "rows": [["alpha"], ["alpha"], ["alpha"]],
                    }
                ],
            },
        )
        find_res = await mcp.call_tool(
            "excel_data",
            {
                "action": "find_cells",
                "filename": str(xlsx_file),
                "params": {"query": "alpha", "max_results": 1},
            },
        )
        return sum(len(block.text.encode("utf-8")) for block in find_res.content)

    expected_content_bytes = asyncio.run(run_calls())

    records = [
        json.loads(line)
        for line in metrics_file.read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]
    assert len(records) == 2

    find_record = records[1]
    assert find_record["tool"] == "excel_data"
    assert find_record["action"] == "find_cells"
    assert find_record["status"] == "success"
    assert find_record["request_bytes"] > 0
    assert find_record["response_bytes"] == expected_content_bytes
    assert find_record["estimated_tokens"] == (expected_content_bytes + 3) // 4
    assert find_record["truncated"] is True


def test_tool_guard_records_payload_telemetry_and_truncation_keys(
    monkeypatch, tmp_path: Path
) -> None:
    metrics_file = tmp_path / "guard_telemetry.jsonl"
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(metrics_file))

    @tool_guard("guard_sample")
    def sample_tool(flag: str | None = None, is_err: bool = False) -> dict[str, object]:
        if is_err:
            return {
                "status": "error",
                "error_type": "ValidationError",
                "message": "invalid range",
            }
        payload: dict[str, object] = {"status": "success", "rows": [1, 2, 3]}
        if flag is not None:
            payload[flag] = True
        return payload

    sample_tool()
    for key in (
        "truncated",
        "scan_truncated",
        "columns_truncated",
        "limit_reached",
        "has_more",
    ):
        sample_tool(flag=key)
    sample_tool(is_err=True)

    records = [
        json.loads(line)
        for line in metrics_file.read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]
    assert len(records) == 7

    assert "request_bytes" not in records[0]
    assert records[0]["response_bytes"] > 0
    assert records[0]["estimated_tokens"] == (records[0]["response_bytes"] + 3) // 4
    assert records[0]["truncated"] is False

    for rec in records[1:6]:
        assert rec["truncated"] is True
        assert rec["response_bytes"] > 0
        assert rec["estimated_tokens"] == (rec["response_bytes"] + 3) // 4

    err_rec = records[6]
    assert err_rec["status"] == "error"
    assert err_rec["error_type"] == "ValidationError"
    assert err_rec["response_bytes"] > 0
    assert err_rec["estimated_tokens"] == (err_rec["response_bytes"] + 3) // 4
    assert err_rec["truncated"] is False


def test_metric_tracker_call_tool_result_edge_cases() -> None:
    from types import SimpleNamespace

    from excel_mcp.utils.metrics import MetricTracker

    # Both content and structured_content: measure only content to avoid doubling
    both_result = SimpleNamespace(
        is_error=False,
        content=[SimpleNamespace(text="hello world")],
        structured_content={
            "status": "success",
            "scan_truncated": True,
            "extra": "x" * 200,
        },
    )
    tracker = MetricTracker()
    tracker.observe_result(both_result)
    assert tracker.status == "success"
    assert tracker.truncated is True
    assert tracker.response_bytes == len(b"hello world")
    assert tracker.estimated_tokens == (len(b"hello world") + 3) // 4

    # Error CallToolResult without structured_content
    err_result = SimpleNamespace(
        isError=True,
        content=[SimpleNamespace(text="boom")],
        structured_content=None,
    )
    err_tracker = MetricTracker()
    err_tracker.observe_result(err_result)
    assert err_tracker.status == "error"
    assert err_tracker.error_type == "ToolError"
    assert err_tracker.response_bytes == 4
    assert err_tracker.estimated_tokens == 1
    assert err_tracker.truncated is False

    # Empty content falls back to structured_content, or 0 when absent
    empty_with_structured = SimpleNamespace(
        is_error=False,
        content=[],
        structured_content={"status": "success"},
    )
    t_struct = MetricTracker()
    t_struct.observe_result(empty_with_structured)
    assert t_struct.response_bytes == len(b'{"status":"success"}')

    empty_plain = SimpleNamespace(is_error=False, content=[], structured_content=None)
    t_empty = MetricTracker()
    t_empty.observe_result(empty_plain)
    assert t_empty.response_bytes == 0
    assert t_empty.estimated_tokens == 0


def test_metrics_non_serializable_and_broken_objects_do_not_fail(
    monkeypatch, tmp_path: Path
) -> None:
    from excel_mcp.utils.metrics import MetricTracker

    metrics_file = tmp_path / "non_serializable.jsonl"
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(metrics_file))

    class _BrokenStr:
        def __str__(self) -> str:
            raise TypeError("cannot stringify")

    # Path and custom objects serialize cleanly via default=str
    tracker_ok = MetricTracker()
    tracker_ok.observe_request({"path": tmp_path / "report.xlsx"})
    assert tracker_ok.request_bytes is not None and tracker_ok.request_bytes > 0

    # Circular reference triggers ValueError; broken __str__ triggers TypeError
    cyclic: dict[str, object] = {}
    cyclic["self"] = cyclic

    tracker_err = MetricTracker()
    tracker_err.observe_request(cyclic)
    assert tracker_err.request_bytes is None

    tracker_err.observe_request({"bad": _BrokenStr()})
    assert tracker_err.request_bytes is None

    @tool_guard("cyclic_tool")
    def cyclic_tool() -> dict[str, object]:
        return cyclic

    out = cyclic_tool()
    assert out is cyclic

    records = [
        json.loads(line)
        for line in metrics_file.read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]
    assert len(records) == 1
    assert records[0]["tool"] == "cyclic_tool"
    assert "response_bytes" not in records[0]
    assert "estimated_tokens" not in records[0]


def test_metrics_disabled_skips_serialization(monkeypatch) -> None:
    from excel_mcp.utils import metrics as metrics_module

    monkeypatch.delenv("EXCEL_MCP_METRICS_LOG", raising=False)

    def _fail_dumps(*_args: object, **_kwargs: object) -> str:
        raise AssertionError("json.dumps must not be called when metrics are disabled")

    monkeypatch.setattr(metrics_module.json, "dumps", _fail_dumps)

    with metrics_module.track_tool_metrics("disabled_tool", "read") as tracker:
        assert tracker.enabled is False
        tracker.observe_request({"filename": "book.xlsx"})
        tracker.observe_result({"status": "success", "data": [1, 2, 3]})
        assert tracker.request_bytes is None
        assert tracker.response_bytes is None
        assert tracker.estimated_tokens is None
        assert tracker.truncated is None

    @tool_guard("disabled_guard_tool")
    def ok_tool() -> dict[str, str]:
        return {"status": "success"}

    assert ok_tool() == {"status": "success"}
