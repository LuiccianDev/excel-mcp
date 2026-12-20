#!/usr/bin/env python3
"""Reproducible medium-scale benchmark suite for excel-mcp report workloads.

Separates wall-clock latency measurements (warmup + repeated runs without
``tracemalloc`` overhead) from isolated peak RAM profiling (``gc.collect()`` +
``tracemalloc``), measures MCP JSON payload and schema sizes, and optionally
compares the current working tree against another Git ref via a temporary
detached worktree.

Usage:
    uv run --no-sync python scripts/benchmark-suite.py
    uv run --no-sync python scripts/benchmark-suite.py --compare-ref master
    uv run --no-sync python scripts/benchmark-suite.py --compare-ref master --json-out bench.json
"""

from __future__ import annotations

import argparse
from collections.abc import Callable
from dataclasses import asdict, dataclass
import gc
import json
import os
from pathlib import Path
import queue
import statistics
import subprocess
import sys
import tempfile
import threading
import time
import tracemalloc
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT / "src") not in sys.path:
    sys.path.insert(0, str(ROOT / "src"))


@dataclass
class ScenarioMetric:
    """Measured latency, peak memory, and size metrics for one scenario."""

    name: str
    category: str
    status: str = "ok"
    median_ms: float | None = None
    min_ms: float | None = None
    max_ms: float | None = None
    peak_mib: float | None = None
    file_bytes: int | None = None
    json_bytes: int | None = None
    note: str = ""


def _make_rows(num_rows: int, *, include_formula: bool = False) -> list[list[Any]]:
    """Generate deterministic medium-scale report rows (15 columns)."""
    rows: list[list[Any]] = []
    for r in range(num_rows):
        base: list[Any] = [
            f"Region{r % 6}",
            f"Segment{r % 4}",
            round(1000.0 + (r % 50) * 125.5, 2),
            r + 1,
            f"item_{r:04d}",
        ]
        if include_formula:
            excel_row = r + 2
            base.append(f"=C{excel_row}*1.1")
            base.extend(f"val_{r}_{c}" for c in range(9))
        else:
            base.extend(f"val_{r}_{c}" for c in range(10))
        rows.append(base)
    return rows


def _make_headers(num_cols: int = 15) -> list[str]:
    return [f"Col{i}" for i in range(num_cols)]


def _measure_scenario(
    name: str,
    category: str,
    fn: Callable[[], dict[str, Any]],
    *,
    warmup: int = 1,
    runs: int = 3,
    skip_on_error: bool = False,
) -> ScenarioMetric:
    """Run latency pass without tracemalloc and a separate isolated peak RAM pass."""
    try:
        meta: dict[str, Any] = {}
        for _ in range(warmup):
            meta = fn()

        timings_ms: list[float] = []
        for _ in range(runs):
            t0 = time.perf_counter()
            meta = fn()
            timings_ms.append((time.perf_counter() - t0) * 1000.0)

        gc.collect()
        tracemalloc.start()
        try:
            fn()
            _, peak_bytes = tracemalloc.get_traced_memory()
        finally:
            tracemalloc.stop()

        return ScenarioMetric(
            name=name,
            category=category,
            status="ok",
            median_ms=round(statistics.median(timings_ms), 2),
            min_ms=round(min(timings_ms), 2),
            max_ms=round(max(timings_ms), 2),
            peak_mib=round(peak_bytes / (1024 * 1024), 3),
            file_bytes=meta.get("file_bytes"),
            json_bytes=meta.get("json_bytes"),
            note=str(meta.get("note", "")),
        )
    except Exception as exc:
        if skip_on_error:
            return ScenarioMetric(
                name=name,
                category=category,
                status="skipped",
                note=f"{type(exc).__name__}: {exc}",
            )
        return ScenarioMetric(
            name=name,
            category=category,
            status="error",
            note=f"{type(exc).__name__}: {exc}",
        )


def _json_size(payload: Any) -> int:
    return len(
        json.dumps(
            payload, default=str, ensure_ascii=False, separators=(",", ":")
        ).encode("utf-8")
    )


def _run_mcp_stdio_handshake(
    cwd: Path,
    src_dir: Path,
    tool_mode: str,
) -> dict[str, Any]:
    """Launch the MCP server over stdio and measure initialize + tools/list."""
    env = {
        k: v
        for k, v in os.environ.items()
        if not k.startswith(("COV_CORE_", "COVERAGE_"))
    }
    env["EXCEL_MCP_DIRS"] = str(cwd)
    env["EXCEL_MCP_TOOLS"] = tool_mode
    env["PYTHONPATH"] = (
        f"{src_dir}{os.pathsep}{env['PYTHONPATH']}"
        if env.get("PYTHONPATH")
        else str(src_dir)
    )
    env.pop("EXCEL_MCP_METRICS_LOG", None)

    proc = subprocess.Popen(
        [sys.executable, "-m", "excel_mcp"],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        cwd=str(cwd),
        env=env,
    )
    assert (
        proc.stdin is not None and proc.stdout is not None and proc.stderr is not None
    )

    out_queue: queue.Queue[bytes | None] = queue.Queue()

    def _read_stdout() -> None:
        assert proc.stdout is not None
        try:
            for line in iter(proc.stdout.readline, b""):
                out_queue.put(line)
        finally:
            out_queue.put(None)

    def _drain_stderr() -> None:
        assert proc.stderr is not None
        for _ in iter(proc.stderr.readline, b""):
            pass

    t_out = threading.Thread(target=_read_stdout, daemon=True)
    t_err = threading.Thread(target=_drain_stderr, daemon=True)
    t_out.start()
    t_err.start()

    def _send(obj: dict[str, Any]) -> None:
        assert proc.stdin is not None
        proc.stdin.write((json.dumps(obj) + "\n").encode("utf-8"))
        proc.stdin.flush()

    def _recv(expected_id: int, timeout: float = 45.0) -> dict[str, Any]:
        line = out_queue.get(timeout=timeout)
        if line is None:
            raise RuntimeError(f"EOF waiting for JSON-RPC response id={expected_id}")
        msg: dict[str, Any] = json.loads(line.decode("utf-8"))
        if msg.get("id") != expected_id or "error" in msg:
            raise RuntimeError(f"Unexpected JSON-RPC response: {msg}")
        return dict(msg["result"])

    try:
        _send(
            {
                "jsonrpc": "2.0",
                "id": 1,
                "method": "initialize",
                "params": {
                    "protocolVersion": "2024-11-05",
                    "capabilities": {},
                    "clientInfo": {"name": "benchmark-suite", "version": "1.0.0"},
                },
            }
        )
        _recv(1)
        _send({"jsonrpc": "2.0", "method": "notifications/initialized"})
        _send({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
        tools_result = _recv(2)
        tools = tools_result.get("tools", [])
        return {
            "json_bytes": _json_size(tools_result),
            "note": f"tools={len(tools)}",
        }
    finally:
        if not proc.stdin.closed:
            proc.stdin.close()
        try:
            proc.wait(timeout=5.0)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait(timeout=5.0)
        t_out.join(timeout=2.0)
        t_err.join(timeout=2.0)
        proc.stdout.close()
        proc.stderr.close()


def run_worker_benchmarks(src_dir: Path, *, warmup: int, runs: int) -> dict[str, Any]:
    """Execute all medium-scale report benchmarks against the imported excel_mcp."""
    from excel_mcp.core.builder import build_single_pass_workbook
    from excel_mcp.core.data import batch_write_matrix, read_excel_range
    from excel_mcp.core.pivot import create_pivot_table
    from excel_mcp.core.search import (
        find_cells_in_workbook,
        inspect_workbook_outline,
        profile_worksheet,
    )
    from excel_mcp.core.structure import sort_worksheet_range
    from excel_mcp.exceptions.exception_core import ValidationError

    read_structured: Callable[..., Any] | None
    try:
        from excel_mcp.core.data import read_excel_range_structured as _rs

        read_structured = _rs
    except ImportError:
        read_structured = None

    headers = _make_headers(15)
    rows_2000 = _make_rows(2000)
    rows_1000 = _make_rows(1000)
    rows_500 = _make_rows(500)
    rows_200_fx = _make_rows(200, include_formula=True)

    metrics: list[ScenarioMetric] = []

    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td)
        old_dirs = os.environ.get("EXCEL_MCP_DIRS")
        os.environ["EXCEL_MCP_DIRS"] = str(tmp)
        try:
            # --- Category 1: Build & Memory Scalability ---
            p_plain = tmp / "build_2000x15_plain.xlsx"
            metrics.append(
                _measure_scenario(
                    "build_2000x15_plain",
                    "Build",
                    lambda: (
                        build_single_pass_workbook(
                            str(p_plain),
                            [
                                {
                                    "name": "Data",
                                    "headers": headers,
                                    "rows": rows_2000,
                                    "auto_filter": True,
                                    "freeze_panes": "A2",
                                }
                            ],
                        ),
                        {"file_bytes": p_plain.stat().st_size},
                    )[1],
                    warmup=warmup,
                    runs=runs,
                )
            )

            p_totals = tmp / "build_2000x15_totals_chart.xlsx"
            metrics.append(
                _measure_scenario(
                    "build_2000x15_totals_chart",
                    "Build",
                    lambda: (
                        build_single_pass_workbook(
                            str(p_totals),
                            [
                                {
                                    "name": "Data",
                                    "headers": headers,
                                    "rows": rows_2000,
                                    "currency_columns": ["Col2"],
                                    "auto_totals": True,
                                    "auto_filter": True,
                                    "freeze_panes": "A2",
                                    "chart": {
                                        "type": "bar",
                                        "title": "Revenue",
                                        "data_column": 3,
                                        "label_column": 1,
                                    },
                                }
                            ],
                        ),
                        {"file_bytes": p_totals.stat().st_size},
                    )[1],
                    warmup=warmup,
                    runs=runs,
                )
            )

            p_banner = tmp / "build_2000x15_banner.xlsx"
            metrics.append(
                _measure_scenario(
                    "build_2000x15_banner",
                    "Build",
                    lambda: (
                        build_single_pass_workbook(
                            str(p_banner),
                            [
                                {
                                    "name": "Data",
                                    "title": "Quarterly Executive Report",
                                    "headers": headers,
                                    "rows": rows_2000,
                                    "auto_filter": True,
                                    "freeze_panes": "A4",
                                }
                            ],
                        ),
                        {"file_bytes": p_banner.stat().st_size},
                    )[1],
                    warmup=warmup,
                    runs=runs,
                )
            )

            p_dv = tmp / "build_2000x15_dv_standard.xlsx"
            metrics.append(
                _measure_scenario(
                    "build_2000x15_dv_standard",
                    "Build",
                    lambda: (
                        build_single_pass_workbook(
                            str(p_dv),
                            [
                                {
                                    "name": "Data",
                                    "headers": headers,
                                    "rows": rows_2000,
                                    "data_validations": [
                                        {
                                            "range": "A2:A2001",
                                            "type": "list",
                                            "formula1": '"Region0,Region1,Region2,Region3,Region4,Region5"',
                                        }
                                    ],
                                }
                            ],
                        ),
                        {"file_bytes": p_dv.stat().st_size},
                    )[1],
                    warmup=warmup,
                    runs=runs,
                )
            )

            p_exec = tmp / "build_500x15_report.xlsx"
            metrics.append(
                _measure_scenario(
                    "build_500x15_report",
                    "Build",
                    lambda: (
                        build_single_pass_workbook(
                            str(p_exec),
                            [
                                {
                                    "name": "Report",
                                    "headers": headers,
                                    "rows": rows_500,
                                    "currency_columns": ["Col2"],
                                    "auto_totals": True,
                                    "auto_filter": True,
                                    "freeze_panes": "A2",
                                }
                            ],
                        ),
                        {"file_bytes": p_exec.stat().st_size},
                    )[1],
                    warmup=warmup,
                    runs=runs,
                )
            )

            # --- Category 2: Multi-sheet Outline ---
            p_multi = tmp / "multi_3x1000x15.xlsx"
            build_single_pass_workbook(
                str(p_multi),
                [
                    {
                        "name": f"Tab{i}",
                        "headers": headers,
                        "rows": rows_1000,
                        "auto_filter": True,
                    }
                    for i in range(1, 4)
                ],
            )
            metrics.append(
                _measure_scenario(
                    "outline_3sheets_1000x15",
                    "Outline",
                    lambda: {
                        "json_bytes": _json_size(
                            inspect_workbook_outline(str(p_multi)).model_dump()
                        )
                    },
                    warmup=warmup,
                    runs=runs,
                )
            )

            # --- Category 3: Compact Read & Formulas ---
            def _read_100() -> dict[str, Any]:
                if read_structured is not None:
                    res: Any = read_structured(str(p_plain), "Data", "A1", "O100")
                else:
                    res = read_excel_range(str(p_plain), "Data", "A1", "O100")
                return {"json_bytes": _json_size(res)}

            def _read_1000() -> dict[str, Any]:
                if read_structured is not None:
                    res: Any = read_structured(str(p_plain), "Data", "A1", "O1000")
                else:
                    res = read_excel_range(str(p_plain), "Data", "A1", "O1000")
                return {"json_bytes": _json_size(res)}

            metrics.append(
                _measure_scenario(
                    "read_100x15", "Read", _read_100, warmup=warmup, runs=runs
                )
            )
            metrics.append(
                _measure_scenario(
                    "read_1000x15", "Read", _read_1000, warmup=warmup, runs=runs
                )
            )

            p_sparse = tmp / "sparse_500.xlsx"
            sparse_rows: list[list[Any]] = [
                ["Hit", i, i * 2.5, "ok"] if i % 20 == 0 else [None, None, None, None]
                for i in range(500)
            ]
            build_single_pass_workbook(
                str(p_sparse),
                [
                    {
                        "name": "Sparse",
                        "headers": ["A", "B", "C", "D"],
                        "rows": sparse_rows,
                    }
                ],
            )

            def _read_sparse() -> dict[str, Any]:
                if read_structured is not None:
                    res: Any = read_structured(str(p_sparse), "Sparse", "A1", "D501")
                else:
                    res = read_excel_range(str(p_sparse), "Sparse", "A1", "D501")
                return {"json_bytes": _json_size(res)}

            metrics.append(
                _measure_scenario(
                    "read_sparse_500", "Read", _read_sparse, warmup=warmup, runs=runs
                )
            )

            p_fx = tmp / "formulas_200x15.xlsx"
            build_single_pass_workbook(
                str(p_fx),
                [{"name": "Fx", "headers": headers, "rows": rows_200_fx}],
            )
            if read_structured is not None:
                _rs_fn = read_structured
                metrics.append(
                    _measure_scenario(
                        "read_200x15_formulas",
                        "Read",
                        lambda: {
                            "json_bytes": _json_size(
                                _rs_fn(
                                    str(p_fx),
                                    "Fx",
                                    "A1",
                                    "O201",
                                    include_formulas=True,
                                )
                            )
                        },
                        warmup=warmup,
                        runs=runs,
                    )
                )
            else:
                metrics.append(
                    ScenarioMetric(
                        name="read_200x15_formulas",
                        category="Read",
                        status="skipped",
                        note="read_excel_range_structured not available on this ref",
                    )
                )

            # --- Category 4: Search & ReDoS Resilience ---
            metrics.append(
                _measure_scenario(
                    "find_literal_50",
                    "Search",
                    lambda: {
                        "json_bytes": _json_size(
                            find_cells_in_workbook(
                                str(p_plain), "Region3", max_results=50
                            )
                        )
                    },
                    warmup=warmup,
                    runs=runs,
                )
            )
            metrics.append(
                _measure_scenario(
                    "find_regex_safe",
                    "Search",
                    lambda: {
                        "json_bytes": _json_size(
                            find_cells_in_workbook(
                                str(p_plain),
                                r"^Region[135]$",
                                use_regex=True,
                                max_results=50,
                            )
                        )
                    },
                    warmup=warmup,
                    runs=runs,
                )
            )

            def _find_redos() -> dict[str, Any]:
                try:
                    find_cells_in_workbook(
                        str(p_plain), r"(a+)+$", use_regex=True, max_results=10
                    )
                except ValidationError:
                    return {"note": "rejected"}
                raise RuntimeError("ReDoS pattern was not rejected")

            metrics.append(
                _measure_scenario(
                    "find_regex_redos_reject",
                    "Search",
                    _find_redos,
                    warmup=warmup,
                    runs=runs,
                    skip_on_error=True,
                )
            )

            # --- Category 5: Column Profiling ---
            metrics.append(
                _measure_scenario(
                    "profile_1000x15",
                    "Profile",
                    lambda: {
                        "json_bytes": _json_size(
                            profile_worksheet(str(p_multi), "Tab1")
                        )
                    },
                    warmup=warmup,
                    runs=runs,
                )
            )

            # --- Category 6: Dynamic Pivot & Mutations ---
            metrics.append(
                _measure_scenario(
                    "pivot_1000_rows_sum",
                    "Mutate",
                    lambda: {
                        "note": str(
                            create_pivot_table(
                                str(p_multi),
                                "Tab1",
                                "A1:E1001",
                                ["Col0"],
                                ["Col2"],
                                ["Col1"],
                                agg_func="sum",
                            ).get("status")
                        )
                    },
                    warmup=warmup,
                    runs=runs,
                )
            )

            matrix_500x10 = [
                [f"r{r}_c{c}" if c < 2 else r * 10 + c for c in range(10)]
                for r in range(500)
            ]

            def _batch_write() -> dict[str, Any]:
                p_bw = tmp / "batch_write_500x10.xlsx"
                build_single_pass_workbook(
                    str(p_bw),
                    [{"name": "Data", "headers": _make_headers(10), "rows": []}],
                )
                batch_write_matrix(str(p_bw), "Data", "A2", matrix_500x10)
                return {"file_bytes": p_bw.stat().st_size}

            metrics.append(
                _measure_scenario(
                    "batch_write_500x10",
                    "Mutate",
                    _batch_write,
                    warmup=warmup,
                    runs=runs,
                )
            )

            sort_rows = [
                [f"Item{500 - r}", r * 1.25, f"=B{r + 2}*2", r % 5, "ok", r, r + 1, "x"]
                for r in range(500)
            ]

            def _sort_fx() -> dict[str, Any]:
                p_srt = tmp / "sort_500x8.xlsx"
                build_single_pass_workbook(
                    str(p_srt),
                    [
                        {
                            "name": "SortMe",
                            "headers": [f"H{i}" for i in range(8)],
                            "rows": sort_rows,
                        }
                    ],
                )
                res = sort_worksheet_range(
                    str(p_srt),
                    "A1:H501",
                    key_column="H0",
                    ascending=True,
                    has_header=True,
                    sheet_name="SortMe",
                )
                return {"note": f"rows={res.get('sorted_rows')}"}

            metrics.append(
                _measure_scenario(
                    "sort_500x8_formulas",
                    "Mutate",
                    _sort_fx,
                    warmup=warmup,
                    runs=runs,
                )
            )

            # --- Category 7: Live MCP Protocol (stdio) ---
            def _make_mcp_runner(tool_mode: str) -> Callable[[], dict[str, Any]]:
                def _run() -> dict[str, Any]:
                    return _run_mcp_stdio_handshake(tmp, src_dir, tool_mode)

                return _run

            for mode in ("compound", "full"):
                metrics.append(
                    _measure_scenario(
                        f"mcp_stdio_{mode}",
                        "MCP",
                        _make_mcp_runner(mode),
                        warmup=0,
                        runs=1,
                        skip_on_error=True,
                    )
                )
        finally:
            if old_dirs is None:
                os.environ.pop("EXCEL_MCP_DIRS", None)
            else:
                os.environ["EXCEL_MCP_DIRS"] = old_dirs

    return {
        "src_dir": str(src_dir),
        "metrics": [asdict(m) for m in metrics],
    }


def _invoke_worker(
    src_dir: Path,
    *,
    warmup: int,
    runs: int,
) -> dict[str, Any]:
    """Run benchmark worker in a clean subprocess bound to ``src_dir``."""
    env = {
        k: v
        for k, v in os.environ.items()
        if not k.startswith(("COV_CORE_", "COVERAGE_"))
    }
    env["PYTHONPATH"] = str(src_dir)
    proc = subprocess.run(
        [
            sys.executable,
            str(Path(__file__).resolve()),
            "--worker",
            "--src-dir",
            str(src_dir),
            "--warmup",
            str(warmup),
            "--runs",
            str(runs),
        ],
        capture_output=True,
        text=True,
        env=env,
        check=True,
    )
    return dict(json.loads(proc.stdout))


def _format_comparison_markdown(
    current: dict[str, Any],
    baseline: dict[str, Any] | None,
    baseline_ref: str | None,
) -> str:
    """Format benchmark results as a sober Markdown report table."""
    cur_map = {m["name"]: m for m in current["metrics"]}
    base_map = {m["name"]: m for m in baseline["metrics"]} if baseline else {}

    lines: list[str] = []
    if baseline and baseline_ref:
        lines.append(
            f"| Scenario | Cat | {baseline_ref} ms | HEAD ms | Speedup | {baseline_ref} MiB | HEAD MiB | Payload (base -> HEAD) |"
        )
        lines.append("| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |")
        for name, cur in cur_map.items():
            base = base_map.get(name, {})
            b_ms = base.get("median_ms")
            c_ms = cur.get("median_ms")
            b_mib = base.get("peak_mib")
            c_mib = cur.get("peak_mib")
            b_json = base.get("json_bytes")
            c_json = cur.get("json_bytes")
            speedup = (
                f"{b_ms / c_ms:.2f}x"
                if isinstance(b_ms, int | float)
                and isinstance(c_ms, int | float)
                and c_ms > 0
                else "-"
            )
            payload = (
                f"{b_json} -> {c_json}"
                if b_json is not None or c_json is not None
                else "-"
            )
            lines.append(
                f"| `{name}` | {cur['category']} | "
                f"{b_ms if b_ms is not None else base.get('status', '-')} | "
                f"{c_ms if c_ms is not None else cur.get('status', '-')} | "
                f"{speedup} | "
                f"{b_mib if b_mib is not None else '-'} | "
                f"{c_mib if c_mib is not None else '-'} | "
                f"{payload} |"
            )
    else:
        lines.append(
            "| Scenario | Cat | Median ms | Min–Max ms | Peak MiB | File B | JSON B | Note |"
        )
        lines.append("| --- | --- | ---: | ---: | ---: | ---: | ---: | --- |")
        for cur in current["metrics"]:
            mm = (
                f"{cur['min_ms']}–{cur['max_ms']}"
                if cur.get("min_ms") is not None
                else cur.get("status", "-")
            )
            lines.append(
                f"| `{cur['name']}` | {cur['category']} | "
                f"{cur['median_ms'] if cur['median_ms'] is not None else '-'} | "
                f"{mm} | "
                f"{cur['peak_mib'] if cur['peak_mib'] is not None else '-'} | "
                f"{cur['file_bytes'] if cur['file_bytes'] is not None else '-'} | "
                f"{cur['json_bytes'] if cur['json_bytes'] is not None else '-'} | "
                f"{cur.get('note', '')} |"
            )
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--compare-ref",
        default=None,
        help="Git ref (for example 'master') to benchmark side-by-side via temp worktree.",
    )
    parser.add_argument("--warmup", type=int, default=1)
    parser.add_argument("--runs", type=int, default=3)
    parser.add_argument("--json-out", type=Path, default=None)
    parser.add_argument("--worker", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument(
        "--src-dir", type=Path, default=ROOT / "src", help=argparse.SUPPRESS
    )
    args = parser.parse_args(argv)

    if args.worker:
        result = run_worker_benchmarks(
            args.src_dir.resolve(), warmup=args.warmup, runs=args.runs
        )
        print(json.dumps(result))
        return 0

    current = _invoke_worker(ROOT / "src", warmup=args.warmup, runs=args.runs)
    baseline: dict[str, Any] | None = None

    if args.compare_ref:
        with tempfile.TemporaryDirectory() as wt_dir:
            wt_path = Path(wt_dir) / "baseline_wt"
            subprocess.run(
                ["git", "worktree", "add", "--detach", str(wt_path), args.compare_ref],
                cwd=str(ROOT),
                check=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            try:
                baseline = _invoke_worker(
                    wt_path / "src", warmup=args.warmup, runs=args.runs
                )
            finally:
                subprocess.run(
                    ["git", "worktree", "remove", "--force", str(wt_path)],
                    cwd=str(ROOT),
                    check=False,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )

    report = {
        "head": current,
        "baseline_ref": args.compare_ref,
        "baseline": baseline,
    }
    if args.json_out is not None:
        args.json_out.write_text(json.dumps(report, indent=2), encoding="utf-8")

    print(_format_comparison_markdown(current, baseline, args.compare_ref))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
