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
    monkeypatch, tmp_path: Path, caplog
) -> None:
    # Point EXCEL_MCP_METRICS_LOG to an existing directory so open("a") raises IsADirectoryError/PermissionError
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(tmp_path))

    @tool_guard("resilient_tool")
    def ok_tool() -> dict[str, str]:
        return {"status": "success"}

    with caplog.at_level("DEBUG", logger="excel_mcp.utils.metrics"):
        assert ok_tool() == {"status": "success"}

    assert any("Failed to write tool metric" in rec.message for rec in caplog.records)


def test_metrics_concurrent_rotation_across_10mib_threshold(
    monkeypatch, tmp_path: Path
) -> None:
    """Concurrent record_tool_metric calls crossing the 10 MiB threshold lose zero records."""
    from concurrent.futures import ThreadPoolExecutor
    import threading

    from excel_mcp.utils.metrics import (
        DEFAULT_MAX_METRICS_LOG_BYTES,
        record_tool_metric,
    )

    metrics_file = tmp_path / "metrics.jsonl"
    rotated_file = tmp_path / "metrics.jsonl.1"
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(metrics_file))

    # Pre-seed the log file just below the 10 MiB rotation boundary with valid JSONL.
    seed_line = json.dumps({"tool": "seed", "pad": "x" * 980}) + "\n"
    seed_bytes = seed_line.encode("utf-8")
    seed_count = (DEFAULT_MAX_METRICS_LOG_BYTES - 2048) // len(seed_bytes)
    metrics_file.write_bytes(seed_bytes * seed_count)
    assert metrics_file.stat().st_size < DEFAULT_MAX_METRICS_LOG_BYTES

    num_threads = 8
    writes_per_thread = 40
    total_writes = num_threads * writes_per_thread
    barrier = threading.Barrier(num_threads)

    def worker(thread_idx: int) -> None:
        barrier.wait(timeout=10)
        for seq in range(writes_per_thread):
            record_tool_metric(
                "concurrent_tool",
                f"t{thread_idx}_s{seq}",
                1.25,
                "success",
            )

    with ThreadPoolExecutor(max_workers=num_threads) as pool:
        futures = [pool.submit(worker, i) for i in range(num_threads)]
        for fut in futures:
            fut.result()

    assert rotated_file.exists(), "Expected rotation to create metrics.jsonl.1"
    assert metrics_file.exists(), "Expected active metrics.jsonl after rotation"

    observed_actions: list[str] = []
    seed_seen = 0
    for file_path in (rotated_file, metrics_file):
        for raw_line in file_path.read_text(encoding="utf-8").splitlines():
            assert raw_line.strip()
            parsed = json.loads(raw_line)
            if parsed["tool"] == "seed":
                seed_seen += 1
            else:
                assert parsed["tool"] == "concurrent_tool"
                observed_actions.append(parsed["action"])

    assert seed_seen == seed_count
    assert len(observed_actions) == total_writes
    expected_actions = {
        f"t{t}_s{s}" for t in range(num_threads) for s in range(writes_per_thread)
    }
    assert set(observed_actions) == expected_actions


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


def test_metrics_rejects_symlink_and_sets_0600_permissions(
    monkeypatch, tmp_path: Path
) -> None:
    import os
    import stat

    import pytest

    from excel_mcp.utils.metrics import record_tool_metric

    target = tmp_path / "victim.txt"
    target.write_text("original", encoding="utf-8")
    link = tmp_path / "metrics_link.jsonl"
    try:
        link.symlink_to(target)
    except (OSError, NotImplementedError):
        pytest.skip("Symlinks not supported on this platform")

    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(link))
    record_tool_metric("excel_data", "read", 1.5, "success")
    assert target.read_text(encoding="utf-8") == "original"

    real_metrics = tmp_path / "secure_metrics.jsonl"
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(real_metrics))
    record_tool_metric("excel_data", "read", 1.5, "success")
    assert real_metrics.exists()
    if os.name == "posix":
        mode = stat.S_IMODE(real_metrics.stat().st_mode)
        assert mode == 0o600


def test_metrics_sanitizes_and_truncates_action(monkeypatch, tmp_path: Path) -> None:
    from excel_mcp.server import create_server
    from excel_mcp.utils.metrics import MAX_METRIC_ACTION_LENGTH, record_tool_metric

    metrics_file = tmp_path / "action_metrics.jsonl"
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(metrics_file))
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))

    oversized_action = "read\n\r\t" + ("x" * 200)
    record_tool_metric("excel_data", oversized_action, 2.0, "success")

    async def call_with_huge_action() -> None:
        mcp = create_server()
        try:
            await mcp.call_tool(
                "excel_data",
                {"action": "bad\naction\t" + ("y" * 200), "filename": "missing.xlsx"},
            )
        except Exception:
            pass

    asyncio.run(call_with_huge_action())

    records = [
        json.loads(line)
        for line in metrics_file.read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]
    assert len(records) >= 2
    for rec in records:
        action = rec["action"]
        assert len(action) <= MAX_METRIC_ACTION_LENGTH
        assert "\n" not in action
        assert "\r" not in action
        assert "\t" not in action
        assert action.isprintable()


def test_metrics_concurrent_writes_and_rotation(monkeypatch, tmp_path: Path) -> None:
    import threading

    from excel_mcp.utils import metrics as metrics_mod

    metrics_file = tmp_path / "concurrent_metrics.jsonl"
    monkeypatch.setenv("EXCEL_MCP_METRICS_LOG", str(metrics_file))
    monkeypatch.setattr(metrics_mod, "DEFAULT_MAX_METRICS_LOG_BYTES", 512)

    errors: list[Exception] = []

    def worker(idx: int) -> None:
        try:
            for j in range(10):
                metrics_mod.record_tool_metric(
                    "excel_data", f"act_{idx}_{j}", 0.5, "success"
                )
        except Exception as exc:
            errors.append(exc)

    threads = [threading.Thread(target=worker, args=(i,)) for i in range(4)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()

    assert errors == []
    rotated = tmp_path / "concurrent_metrics.jsonl.1"
    all_lines: list[str] = []
    if rotated.exists():
        all_lines.extend(
            line
            for line in rotated.read_text(encoding="utf-8").splitlines()
            if line.strip()
        )
    if metrics_file.exists():
        all_lines.extend(
            line
            for line in metrics_file.read_text(encoding="utf-8").splitlines()
            if line.strip()
        )
    assert len(all_lines) > 0
    for line in all_lines:
        parsed = json.loads(line)
        assert parsed["tool"] == "excel_data"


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
