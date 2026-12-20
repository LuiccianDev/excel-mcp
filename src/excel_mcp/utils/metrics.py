"""Optional development metrics logger for MCP tool executions."""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import dataclass
from datetime import UTC, datetime
import json
import logging
import os
from pathlib import Path
import stat
import threading
import time
from typing import Any, Final

DEFAULT_MAX_METRICS_LOG_BYTES: Final[int] = 10 * 1024 * 1024
MAX_METRIC_ACTION_LENGTH: Final[int] = 64
_METRICS_FILE_MODE: Final[int] = 0o600
_metrics_lock = threading.Lock()

logger = logging.getLogger(__name__)
_metrics_lock = threading.Lock()

_TRUNCATION_KEYS: Final[tuple[str, ...]] = (
    "truncated",
    "scan_truncated",
    "columns_truncated",
    "limit_reached",
    "has_more",
)

_current_phases: ContextVar[dict[str, float] | None] = ContextVar(
    "_current_phases", default=None
)


def _is_payload_truncated(payload: dict[str, Any]) -> bool:
    """Return True if top-level payload or nested 'data' dict indicates truncation."""
    if any(bool(payload.get(key)) for key in _TRUNCATION_KEYS):
        return True
    nested = payload.get("data")
    if isinstance(nested, dict):
        return any(bool(nested.get(key)) for key in _TRUNCATION_KEYS)
    return False


def _measure_json_bytes(value: Any) -> int | None:
    """Return UTF-8 byte length of compact JSON serialization, or None on error."""
    try:
        serialized = json.dumps(
            value,
            ensure_ascii=False,
            separators=(",", ":"),
            default=str,
        )
        return len(serialized.encode("utf-8"))
    except (TypeError, ValueError):
        return None


def _measure_content_block_bytes(block: Any) -> int | None:
    """Measure UTF-8 byte length of a single MCP content block."""
    if isinstance(block, str):
        return len(block.encode("utf-8"))
    if isinstance(block, bytes):
        return len(block)
    text = getattr(block, "text", None)
    if isinstance(text, str):
        return len(text.encode("utf-8"))
    data = getattr(block, "data", None)
    if isinstance(data, str):
        return len(data.encode("utf-8"))
    if isinstance(data, bytes):
        return len(data)
    model_dump = getattr(block, "model_dump", None)
    if callable(model_dump):
        try:
            return _measure_json_bytes(model_dump())
        except (TypeError, ValueError):
            return None
    return _measure_json_bytes(block)


def _measure_response_bytes(result: Any) -> int | None:
    """Measure response payload bytes without double-counting structured_content."""
    if isinstance(result, str):
        return len(result.encode("utf-8"))
    if isinstance(result, bytes):
        return len(result)
    if not isinstance(result, dict):
        content = getattr(result, "content", None)
        if isinstance(content, list | tuple):
            if content:
                total = 0
                for block in content:
                    block_bytes = _measure_content_block_bytes(block)
                    if block_bytes is None:
                        return None
                    total += block_bytes
                return total
            structured = getattr(result, "structured_content", None)
            if structured is not None:
                return _measure_json_bytes(structured)
            return 0
    return _measure_json_bytes(result)


def _get_metrics_path() -> str | None:
    """Return stripped EXCEL_MCP_METRICS_LOG path or None when disabled or invalid."""
    raw = os.environ.get("EXCEL_MCP_METRICS_LOG", "").strip()
    if not raw or "\x00" in raw:
        return None
    return raw


def sanitize_metric_action(
    action: Any, max_length: int = MAX_METRIC_ACTION_LENGTH
) -> str | None:
    """Normalize and truncate an action label to bounded printable characters."""
    if action is None:
        return None
    cleaned = "".join(
        ch if ch.isprintable() and ch not in "\r\n\t" else " " for ch in str(action)
    )
    cleaned = " ".join(cleaned.split())
    if not cleaned:
        return None
    return cleaned[:max_length]


def is_metrics_enabled() -> bool:
    """Return True when EXCEL_MCP_METRICS_LOG is configured."""
    return _get_metrics_path() is not None


def add_metric_phase(name: str, duration_ms: float) -> None:
    """Accumulate duration_ms for a named internal phase in the active scope."""
    phases = _current_phases.get()
    if phases is None:
        return
    phases[name] = phases.get(name, 0.0) + duration_ms


@contextmanager
def measure_phase(name: str) -> Iterator[None]:
    """Measure elapsed time for a named internal phase if a metrics scope is active."""
    if _current_phases.get() is None:
        yield
        return
    start = time.perf_counter()
    try:
        yield
    finally:
        add_metric_phase(name, (time.perf_counter() - start) * 1000)


@dataclass
class MetricTracker:
    """Mutable outcome holder for a single tracked tool invocation."""

    status: str = "success"
    error_type: str | None = None
    request_bytes: int | None = None
    response_bytes: int | None = None
    estimated_tokens: int | None = None
    truncated: bool | None = None
    enabled: bool = True

    def observe_request(self, arguments: Any) -> None:
        """Measure serialized UTF-8 request argument bytes when tracking is enabled."""
        if not self.enabled or arguments is None:
            return
        self.request_bytes = _measure_json_bytes(arguments)

    def observe_result(self, result: Any) -> None:
        """Extract status, error_type, payload bytes, tokens, and truncation flags."""
        if not self.enabled:
            return
        is_err = bool(
            getattr(result, "isError", False) or getattr(result, "is_error", False)
        )
        payload = (
            result
            if isinstance(result, dict)
            else getattr(result, "structured_content", None)
        )
        if not isinstance(payload, dict):
            content = getattr(result, "content", None)
            if isinstance(content, list | tuple) and content:
                text = getattr(content[0], "text", None)
                if isinstance(text, str):
                    try:
                        parsed = json.loads(text)
                    except json.JSONDecodeError:
                        parsed = None
                    if isinstance(parsed, dict):
                        payload = parsed
        if isinstance(payload, dict):
            self.status = payload.get("status", "error" if is_err else "success")
            self.error_type = payload.get("error_type") or (
                "ToolError" if is_err else None
            )
            self.truncated = _is_payload_truncated(payload)
        else:
            if is_err:
                self.status = "error"
                self.error_type = "ToolError"
            self.truncated = False

        response_bytes = _measure_response_bytes(result)
        if response_bytes is not None:
            self.response_bytes = response_bytes
            self.estimated_tokens = (response_bytes + 3) // 4

    def observe_exception(self, exc: Exception) -> None:
        """Record an unhandled exception as an error outcome."""
        self.status = "error"
        self.error_type = type(exc).__name__


@contextmanager
def track_tool_metrics(tool_name: str, action: Any = None) -> Iterator[MetricTracker]:
    """Time a tool call and emit a JSONL record on exit if no outer scope is active."""
    if not is_metrics_enabled() or _current_phases.get() is not None:
        yield MetricTracker(enabled=False)
        return

    tracker = MetricTracker(enabled=True)
    token = _current_phases.set({})
    start = time.perf_counter()
    try:
        yield tracker
    finally:
        elapsed_ms = (time.perf_counter() - start) * 1000
        phases = _current_phases.get() or {}
        _current_phases.reset(token)
        record_tool_metric(
            tool_name,
            action,
            elapsed_ms,
            tracker.status,
            error_type=tracker.error_type,
            phases=phases,
            request_bytes=tracker.request_bytes,
            response_bytes=tracker.response_bytes,
            estimated_tokens=tracker.estimated_tokens,
            truncated=tracker.truncated,
        )


def _open_metrics_fd(path: Path) -> int | None:
    """Open metrics file without following symlinks and verify it is a regular file."""
    if path.is_symlink():
        return None
    flags = os.O_WRONLY | os.O_CREAT | os.O_APPEND | getattr(os, "O_NOFOLLOW", 0)
    fd = os.open(path, flags, _METRICS_FILE_MODE)
    try:
        st = os.fstat(fd)
        if not stat.S_ISREG(st.st_mode):
            os.close(fd)
            return None
        if hasattr(os, "fchmod"):
            try:
                os.fchmod(fd, _METRICS_FILE_MODE)
            except OSError:
                pass
        return fd
    except BaseException:
        os.close(fd)
        raise


def _write_metric_line(path: Path, payload: str) -> None:
    """Safely rotate if needed and append a single JSONL line under _metrics_lock."""
    if path.is_symlink():
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    fd = _open_metrics_fd(path)
    if fd is None:
        return
    try:
        if os.fstat(fd).st_size >= DEFAULT_MAX_METRICS_LOG_BYTES:
            os.close(fd)
            fd = None
            rotated = path.with_name(f"{path.name}.1")
            if rotated.is_symlink():
                return
            os.replace(path, rotated)
            fd = _open_metrics_fd(path)
            if fd is None:
                return
        fh = os.fdopen(fd, "a", encoding="utf-8")
        fd = None
        with fh:
            fh.write(payload)
    finally:
        if fd is not None:
            try:
                os.close(fd)
            except OSError:
                pass


def record_tool_metric(
    tool_name: str,
    action: Any,
    duration_ms: float,
    status: str,
    error_type: str | None = None,
    phases: dict[str, float] | None = None,
    request_bytes: int | None = None,
    response_bytes: int | None = None,
    estimated_tokens: int | None = None,
    truncated: bool | None = None,
) -> None:
    """Append a single JSONL metric record when EXCEL_MCP_METRICS_LOG is set."""
    metrics_path = _get_metrics_path()
    if not metrics_path:
        return
    record: dict[str, Any] = {
        "timestamp": datetime.now(UTC).isoformat(),
        "tool": tool_name,
        "duration_ms": round(duration_ms, 2),
        "status": status,
    }
    clean_action = sanitize_metric_action(action)
    if clean_action is not None:
        record["action"] = clean_action
    if error_type is not None:
        record["error_type"] = error_type
    if phases:
        record["phases"] = {k: round(v, 2) for k, v in phases.items()}
    if request_bytes is not None:
        record["request_bytes"] = request_bytes
    if response_bytes is not None:
        record["response_bytes"] = response_bytes
    if estimated_tokens is not None:
        record["estimated_tokens"] = estimated_tokens
    if truncated is not None:
        record["truncated"] = truncated
    serialized = json.dumps(record) + "\n"
    try:
        with _metrics_lock:
            _write_metric_line(Path(metrics_path), serialized)
    except OSError as exc:
        logger.debug("Failed to write tool metric: %s", type(exc).__name__)
