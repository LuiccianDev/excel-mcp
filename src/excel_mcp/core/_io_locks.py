"""Per-path reader-writer locking and stale temp file cleanup helpers."""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import contextmanager
import logging
import math
import os
from pathlib import Path
import threading
import time
from typing import Final

DEFAULT_LOCK_TIMEOUT_SECONDS: Final[float] = 30.0
DEFAULT_STALE_TMP_AGE_SECONDS: Final[float] = 3600.0

logger = logging.getLogger(__name__)


def _canonical_lock_key(path: str | Path) -> str:
    """Return a canonical, case-normalized path key for per-file locking."""
    return os.path.normcase(os.path.realpath(os.fspath(path)))


def _get_lock_timeout_seconds() -> float:
    """Return configured lock acquisition timeout from EXCEL_MCP_LOCK_TIMEOUT_SECONDS."""
    raw = os.environ.get("EXCEL_MCP_LOCK_TIMEOUT_SECONDS", "").strip()
    if not raw:
        return DEFAULT_LOCK_TIMEOUT_SECONDS
    try:
        value = float(raw)
    except ValueError:
        logger.warning(
            "Invalid EXCEL_MCP_LOCK_TIMEOUT_SECONDS=%r; falling back to %.1fs.",
            raw,
            DEFAULT_LOCK_TIMEOUT_SECONDS,
        )
        return DEFAULT_LOCK_TIMEOUT_SECONDS
    if not math.isfinite(value) or value < 0:
        logger.warning(
            "Non-finite or negative EXCEL_MCP_LOCK_TIMEOUT_SECONDS=%r; falling back to %.1fs.",
            raw,
            DEFAULT_LOCK_TIMEOUT_SECONDS,
        )
        return DEFAULT_LOCK_TIMEOUT_SECONDS
    return value


class _ReentrantRWLock:
    """Writer-preferring reentrant reader-writer lock using standard library primitives."""

    def __init__(self) -> None:
        self._cond = threading.Condition(threading.Lock())
        self._readers: dict[int, int] = {}
        self._writer: int | None = None
        self._write_count: int = 0
        self._waiting_writers: int = 0

    def acquire_read(self, timeout: float | None = None) -> bool:
        tid = threading.get_ident()
        deadline = None if timeout is None else time.monotonic() + timeout
        with self._cond:
            if self._writer == tid or tid in self._readers:
                self._readers[tid] = self._readers.get(tid, 0) + 1
                return True
            while self._writer is not None or self._waiting_writers > 0:
                if deadline is not None:
                    remaining = deadline - time.monotonic()
                    if remaining <= 0:
                        return False
                    self._cond.wait(remaining)
                else:
                    self._cond.wait()
            self._readers[tid] = 1
            return True

    def release_read(self) -> None:
        tid = threading.get_ident()
        with self._cond:
            count = self._readers.get(tid, 0)
            if count <= 0:
                raise RuntimeError("Cannot release unowned read lock.")
            if count == 1:
                del self._readers[tid]
                if not self._readers:
                    self._cond.notify_all()
            else:
                self._readers[tid] = count - 1

    def acquire_write(self, timeout: float | None = None) -> bool:
        tid = threading.get_ident()
        deadline = None if timeout is None else time.monotonic() + timeout
        with self._cond:
            if self._writer == tid:
                self._write_count += 1
                return True
            self._waiting_writers += 1
            try:
                while (
                    self._writer is not None
                    or (len(self._readers) - (1 if tid in self._readers else 0)) > 0
                ):
                    if deadline is not None:
                        remaining = deadline - time.monotonic()
                        if remaining <= 0:
                            return False
                        self._cond.wait(remaining)
                    else:
                        self._cond.wait()
                self._writer = tid
                self._write_count = 1
                return True
            finally:
                self._waiting_writers -= 1
                if self._writer is None and self._waiting_writers == 0:
                    self._cond.notify_all()

    def release_write(self) -> None:
        tid = threading.get_ident()
        with self._cond:
            if self._writer != tid or self._write_count <= 0:
                raise RuntimeError("Cannot release unowned write lock.")
            self._write_count -= 1
            if self._write_count == 0:
                self._writer = None
                self._cond.notify_all()


class _LockEntry:
    """Reference-counted lock entry stored in _PathLockRegistry."""

    __slots__ = ("lock", "refcount")

    def __init__(self) -> None:
        self.lock = _ReentrantRWLock()
        self.refcount = 0


class _PathLockRegistry:
    """Thread-safe registry of reference-counted per-path reader-writer locks."""

    def __init__(self) -> None:
        self._guard = threading.Lock()
        self._entries: dict[str, _LockEntry] = {}

    @contextmanager
    def acquire(
        self,
        path: str | Path,
        *,
        exclusive: bool,
        timeout: float | None = None,
    ) -> Iterator[None]:
        key = _canonical_lock_key(path)
        eff_timeout = _get_lock_timeout_seconds() if timeout is None else timeout
        with self._guard:
            entry = self._entries.get(key)
            if entry is None:
                entry = _LockEntry()
                self._entries[key] = entry
            entry.refcount += 1

        acquired = False
        try:
            if exclusive:
                acquired = entry.lock.acquire_write(timeout=eff_timeout)
            else:
                acquired = entry.lock.acquire_read(timeout=eff_timeout)
            if not acquired:
                mode_label = "exclusive" if exclusive else "shared"
                raise TimeoutError(
                    f"Timed out after {eff_timeout:g}s waiting for {mode_label} lock on workbook '{path}'."
                )
            yield
        finally:
            if acquired:
                if exclusive:
                    entry.lock.release_write()
                else:
                    entry.lock.release_read()
            with self._guard:
                entry.refcount -= 1
                if entry.refcount == 0 and self._entries.get(key) is entry:
                    del self._entries[key]


_path_locks = _PathLockRegistry()


def _cleanup_stale_temp_files(
    parent_dir: Path,
    *,
    max_age_seconds: float = DEFAULT_STALE_TMP_AGE_SECONDS,
) -> int:
    """Remove orphaned .tmp_* files older than max_age_seconds in parent_dir."""
    removed = 0
    cutoff = time.time() - max_age_seconds
    try:
        with os.scandir(parent_dir) as entries:
            for entry in entries:
                if not entry.name.startswith(".tmp_"):
                    continue
                try:
                    if not entry.is_file(follow_symlinks=False):
                        continue
                    if entry.stat(follow_symlinks=False).st_mtime < cutoff:
                        os.unlink(entry.path)
                        removed += 1
                except OSError:
                    pass
    except OSError:
        pass
    return removed
