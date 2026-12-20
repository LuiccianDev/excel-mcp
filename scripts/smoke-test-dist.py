#!/usr/bin/env python3
"""Smoke-test built wheel and sdist artifacts in isolated uv environments.

Installs both distributions from ``dist/`` without development dependencies or
``src/`` path injection, verifies both console entry points (``luiccian-excel-mcp``
and ``excel-mcp``) plus ``python -m excel_mcp``, and executes live MCP JSON-RPC
``initialize`` and ``tools/list`` handshakes over stdio.
"""

from __future__ import annotations

import argparse
from collections import deque
from dataclasses import dataclass
import json
import os
from pathlib import Path
import queue
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from typing import Any


EXPECTED_SERVER_NAME = "excel_mcp"
EXPECTED_COMPOUND_TOOLS = 8
EXPECTED_FULL_TOOLS = 33
MCP_PROTOCOL_VERSION = "2024-11-05"
SHUTDOWN_TIMEOUT_SECONDS = 10.0
MAX_STDERR_LINES = 200


@dataclass(frozen=True)
class SmokeCase:
    """Single isolated invocation and expected MCP tool surface."""

    label: str
    command: list[str]
    tool_mode: str
    expected_tools: int


class SmokeTestError(RuntimeError):
    """Raised when an artifact smoke check fails."""


def discover_distributions(dist_dir: Path) -> tuple[Path, Path]:
    """Return the single wheel and sdist in dist_dir, failing closed otherwise."""
    if not dist_dir.is_dir():
        raise SmokeTestError(
            f"Distribution directory does not exist: {dist_dir}. Run `uv build` first."
        )

    wheels = sorted(p.resolve() for p in dist_dir.glob("*.whl") if p.is_file())
    sdists = sorted(p.resolve() for p in dist_dir.glob("*.tar.gz") if p.is_file())

    errors: list[str] = []
    if len(wheels) != 1:
        errors.append(
            f"expected exactly 1 wheel (.whl) in {dist_dir}, found {len(wheels)}: "
            f"{[p.name for p in wheels]}"
        )
    if len(sdists) != 1:
        errors.append(
            f"expected exactly 1 sdist (.tar.gz) in {dist_dir}, found {len(sdists)}: "
            f"{[p.name for p in sdists]}"
        )
    if errors:
        raise SmokeTestError("; ".join(errors))

    return wheels[0], sdists[0]


def build_isolated_env(work_dir: Path, tool_mode: str | None) -> dict[str, str]:
    """Build a clean subprocess environment with no src/ or venv leakage."""
    env = os.environ.copy()
    for key in (
        "PYTHONPATH",
        "VIRTUAL_ENV",
        "EXCEL_MCP_TOOLS",
        "EXCEL_MCP_METRICS_LOG",
    ):
        env.pop(key, None)

    env["EXCEL_MCP_DIRS"] = str(work_dir)
    if tool_mode is not None:
        env["EXCEL_MCP_TOOLS"] = tool_mode
    return env


def build_smoke_cases(
    artifact: Path,
    python_version: str | None,
) -> list[SmokeCase]:
    """Construct all smoke checks for a single wheel or sdist artifact."""
    uvx_prefix = ["uvx", "--isolated"]
    uv_run_prefix = ["uv", "run", "--isolated", "--no-project"]
    if python_version:
        uvx_prefix.extend(["--python", python_version])
        uv_run_prefix.extend(["--python", python_version])

    artifact_str = str(artifact)
    return [
        SmokeCase(
            label=f"{artifact.name} :: uvx luiccian-excel-mcp (compound)",
            command=[*uvx_prefix, "--from", artifact_str, "luiccian-excel-mcp"],
            tool_mode="compound",
            expected_tools=EXPECTED_COMPOUND_TOOLS,
        ),
        SmokeCase(
            label=f"{artifact.name} :: uvx luiccian-excel-mcp (full)",
            command=[*uvx_prefix, "--from", artifact_str, "luiccian-excel-mcp"],
            tool_mode="full",
            expected_tools=EXPECTED_FULL_TOOLS,
        ),
        SmokeCase(
            label=f"{artifact.name} :: uvx excel-mcp (compound)",
            command=[*uvx_prefix, "--from", artifact_str, "excel-mcp"],
            tool_mode="compound",
            expected_tools=EXPECTED_COMPOUND_TOOLS,
        ),
        SmokeCase(
            label=f"{artifact.name} :: python -m excel_mcp (compound)",
            command=[
                *uv_run_prefix,
                "--with",
                artifact_str,
                "python",
                "-m",
                "excel_mcp",
            ],
            tool_mode="compound",
            expected_tools=EXPECTED_COMPOUND_TOOLS,
        ),
    ]


def _start_stdout_reader(
    stream: Any,
    out_queue: queue.Queue[bytes | None],
) -> threading.Thread:
    def _reader() -> None:
        try:
            for line in iter(stream.readline, b""):
                out_queue.put(line)
        finally:
            out_queue.put(None)

    thread = threading.Thread(target=_reader, daemon=True)
    thread.start()
    return thread


def _start_stderr_reader(
    stream: Any,
    stderr_lines: deque[str],
) -> threading.Thread:
    def _reader() -> None:
        for raw_line in iter(stream.readline, b""):
            stderr_lines.append(raw_line.decode("utf-8", errors="replace").rstrip())

    thread = threading.Thread(target=_reader, daemon=True)
    thread.start()
    return thread


def _send_jsonrpc(proc: subprocess.Popen[bytes], payload: dict[str, Any]) -> None:
    assert proc.stdin is not None
    encoded = (json.dumps(payload) + "\n").encode("utf-8")
    try:
        proc.stdin.write(encoded)
        proc.stdin.flush()
    except BrokenPipeError as exc:
        raise SmokeTestError("Server closed stdin prematurely") from exc


def _parse_jsonrpc_line(raw_line: bytes) -> dict[str, Any]:
    text = raw_line.decode("utf-8", errors="replace").strip()
    if not text:
        raise SmokeTestError("Server emitted an empty/blank line on stdout")
    try:
        message = json.loads(text)
    except json.JSONDecodeError as exc:
        raise SmokeTestError(
            f"Server emitted non-JSON-RPC output on stdout: {text!r}"
        ) from exc
    if not isinstance(message, dict) or message.get("jsonrpc") != "2.0":
        raise SmokeTestError(
            f"Server emitted invalid JSON-RPC 2.0 frame on stdout: {text!r}"
        )
    return message


def _read_jsonrpc_response(
    out_queue: queue.Queue[bytes | None],
    expected_id: int,
    deadline: float,
) -> dict[str, Any]:
    remaining = deadline - time.monotonic()
    if remaining <= 0:
        raise SmokeTestError(
            f"Timed out waiting for JSON-RPC response id={expected_id}"
        )

    try:
        raw_line = out_queue.get(timeout=remaining)
    except queue.Empty as exc:
        raise SmokeTestError(
            f"Timed out waiting for JSON-RPC response id={expected_id}"
        ) from exc

    if raw_line is None:
        raise SmokeTestError(
            f"Server closed stdout (EOF) before returning JSON-RPC response id={expected_id}"
        )

    message = _parse_jsonrpc_line(raw_line)
    if message.get("id") != expected_id:
        raise SmokeTestError(
            f"Expected JSON-RPC response id={expected_id}, received: {message!r}"
        )
    if "error" in message:
        raise SmokeTestError(
            f"JSON-RPC error for id={expected_id}: {message['error']!r}"
        )
    result = message.get("result")
    if not isinstance(result, dict):
        raise SmokeTestError(
            f"Missing or invalid 'result' object for id={expected_id}: {message!r}"
        )
    return result


def run_stdio_handshake(
    command: list[str],
    *,
    cwd: Path,
    env: dict[str, str],
    expected_tools: int,
    timeout: float,
) -> tuple[str, int]:
    """Launch an MCP stdio server, run initialize + tools/list, and shut down cleanly."""
    proc = subprocess.Popen(
        command,
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        cwd=str(cwd),
        env=env,
    )
    assert proc.stdin is not None
    assert proc.stdout is not None
    assert proc.stderr is not None

    out_queue: queue.Queue[bytes | None] = queue.Queue()
    stderr_lines: deque[str] = deque(maxlen=MAX_STDERR_LINES)
    stdout_thread = _start_stdout_reader(proc.stdout, out_queue)
    stderr_thread = _start_stderr_reader(proc.stderr, stderr_lines)

    deadline = time.monotonic() + timeout
    try:
        _send_jsonrpc(
            proc,
            {
                "jsonrpc": "2.0",
                "id": 1,
                "method": "initialize",
                "params": {
                    "protocolVersion": MCP_PROTOCOL_VERSION,
                    "capabilities": {},
                    "clientInfo": {"name": "smoke-test-dist", "version": "1.0.0"},
                },
            },
        )
        init_result = _read_jsonrpc_response(
            out_queue, expected_id=1, deadline=deadline
        )

        server_info = init_result.get("serverInfo")
        if not isinstance(server_info, dict):
            raise SmokeTestError(
                f"Missing serverInfo in initialize result: {init_result!r}"
            )
        server_name = server_info.get("name")
        if server_name != EXPECTED_SERVER_NAME:
            raise SmokeTestError(
                f"Unexpected serverInfo.name={server_name!r}, expected {EXPECTED_SERVER_NAME!r}"
            )
        server_version = str(server_info.get("version", ""))
        if not server_version:
            raise SmokeTestError(
                f"Missing serverInfo.version in initialize result: {init_result!r}"
            )

        _send_jsonrpc(
            proc,
            {
                "jsonrpc": "2.0",
                "method": "notifications/initialized",
            },
        )
        _send_jsonrpc(
            proc,
            {
                "jsonrpc": "2.0",
                "id": 2,
                "method": "tools/list",
                "params": {},
            },
        )
        tools_result = _read_jsonrpc_response(
            out_queue, expected_id=2, deadline=deadline
        )

        tools = tools_result.get("tools")
        if not isinstance(tools, list):
            raise SmokeTestError(
                f"Missing 'tools' list in tools/list result: {tools_result!r}"
            )
        tool_names = [
            str(item["name"])
            for item in tools
            if isinstance(item, dict) and isinstance(item.get("name"), str)
        ]
        if len(tool_names) != len(tools):
            raise SmokeTestError(f"Malformed tool entries in tools/list: {tools!r}")
        if len(tool_names) != expected_tools:
            raise SmokeTestError(
                f"Expected {expected_tools} tools, got {len(tool_names)}: {sorted(tool_names)}"
            )

        proc.stdin.close()
        try:
            exit_code = proc.wait(
                timeout=min(
                    SHUTDOWN_TIMEOUT_SECONDS, max(1.0, deadline - time.monotonic())
                )
            )
        except subprocess.TimeoutExpired as exc:
            raise SmokeTestError(
                "Server did not exit cleanly after stdin closed"
            ) from exc

        stdout_thread.join(timeout=2.0)
        while not out_queue.empty():
            trailing = out_queue.get_nowait()
            if trailing is not None:
                _parse_jsonrpc_line(trailing)

        if exit_code != 0:
            raise SmokeTestError(f"Server exited with non-zero status {exit_code}")

        return server_version, len(tool_names)

    except SmokeTestError as exc:
        if proc.poll() is None:
            proc.terminate()
            try:
                proc.wait(timeout=5.0)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.wait(timeout=5.0)
        stderr_thread.join(timeout=1.0)
        stderr_tail = "\n".join(stderr_lines)
        details = f"{exc}\nCommand: {' '.join(command)}"
        if stderr_tail:
            details += f"\n--- stderr ---\n{stderr_tail}"
        raise SmokeTestError(details) from exc
    finally:
        if proc.stdin is not None and not proc.stdin.closed:
            proc.stdin.close()
        if proc.poll() is None:
            proc.terminate()
            try:
                proc.wait(timeout=5.0)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.wait(timeout=5.0)
        if proc.stdout is not None and not proc.stdout.closed:
            proc.stdout.close()
        if proc.stderr is not None and not proc.stderr.closed:
            proc.stderr.close()


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    """Parse CLI arguments."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--dist-dir",
        type=Path,
        default=Path("dist"),
        help="Directory containing built .whl and .tar.gz distributions (default: dist).",
    )
    parser.add_argument(
        "--python",
        default=os.environ.get("UV_PYTHON") or None,
        help="Optional Python version or interpreter forwarded to uv/uvx.",
    )
    parser.add_argument(
        "--timeout",
        type=float,
        default=60.0,
        help="Per-check timeout in seconds (default: 60).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    """Run isolated smoke tests across built wheel and sdist distributions."""
    args = parse_args(argv)

    for binary in ("uv", "uvx"):
        if shutil.which(binary) is None:
            print(
                f"ERROR: Required executable '{binary}' not found in PATH.",
                file=sys.stderr,
            )
            return 1

    try:
        wheel, sdist = discover_distributions(args.dist_dir)
    except SmokeTestError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    print(f"Discovered wheel: {wheel.name}")
    print(f"Discovered sdist: {sdist.name}")

    cases = [
        *build_smoke_cases(wheel, args.python),
        *build_smoke_cases(sdist, args.python),
    ]

    with tempfile.TemporaryDirectory(prefix="excel-mcp-smoke-") as tmp_dir:
        work_dir = Path(tmp_dir).resolve()
        for case in cases:
            tool_mode_env = "full" if case.tool_mode == "full" else None
            env = build_isolated_env(work_dir, tool_mode_env)
            started = time.monotonic()
            try:
                version, tool_count = run_stdio_handshake(
                    case.command,
                    cwd=work_dir,
                    env=env,
                    expected_tools=case.expected_tools,
                    timeout=args.timeout,
                )
            except SmokeTestError as exc:
                print(f"FAIL: {case.label}\n{exc}", file=sys.stderr)
                return 1
            elapsed = time.monotonic() - started
            print(
                f"PASS: {case.label} "
                f"(version={version}, tools={tool_count}, {elapsed:.2f}s)"
            )

    print(f"All {len(cases)} artifact smoke checks passed.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
