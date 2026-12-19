"""Tests for per-path locking, concurrency safety, timeouts, and stale temp cleanup."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
import gc
import os
from pathlib import Path
import threading
import time
import tracemalloc

import openpyxl
import pytest

from excel_mcp.core._io import (
    DEFAULT_LOCK_TIMEOUT_SECONDS,
    DEFAULT_STALE_TMP_AGE_SECONDS,
    _canonical_lock_key,
    _get_lock_timeout_seconds,
    _path_locks,
    atomic_save,
    workbook_session,
)
from excel_mcp.core.formatting import format_range
from excel_mcp.core.structure import append_rows_to_sheet
from excel_mcp.core.workbook import create_sheet


def _make_workbook(path: Path, *, rows: int = 1, cols: int = 2) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Sheet1"
    for r in range(1, rows + 1):
        ws.append([f"r{r}c{c}" for c in range(1, cols + 1)])
    atomic_save(wb, path)
    wb.close()


def test_parallel_append_rows_and_create_sheet_persist_all_updates(
    tmp_path: Path,
) -> None:
    """8 parallel append_rows_to_sheet + 8 parallel create_sheet calls persist 100% of writes."""
    target = tmp_path / "shared.xlsx"
    _make_workbook(target, rows=1, cols=2)

    barrier = threading.Barrier(16)

    def append_worker(idx: int) -> dict[str, object]:
        barrier.wait(timeout=10)
        return append_rows_to_sheet(
            str(target),
            rows=[[f"row-{idx}", idx]],
            sheet_name="Sheet1",
        )

    def sheet_worker(idx: int) -> dict[str, object]:
        barrier.wait(timeout=10)
        return create_sheet(str(target), f"Extra_{idx}")

    with ThreadPoolExecutor(max_workers=16) as pool:
        append_futures = [pool.submit(append_worker, i) for i in range(8)]
        sheet_futures = [pool.submit(sheet_worker, i) for i in range(8)]
        for fut in append_futures + sheet_futures:
            fut.result()

    with workbook_session(target, mode="read") as wb:
        expected_sheets = {"Sheet1", *(f"Extra_{i}" for i in range(8))}
        assert set(wb.sheetnames) == expected_sheets

        ws = wb["Sheet1"]
        values = [row[0] for row in ws.iter_rows(min_row=2, values_only=True)]
        assert len(values) == 8
        assert set(values) == {f"row-{i}" for i in range(8)}


def test_four_concurrent_writers_peak_memory_near_single_writer(
    monkeypatch: pytest.MonkeyPatch,
    tmp_path: Path,
) -> None:
    """4 concurrent writers on a 50,000-cell workbook stay close to single-writer peak memory."""
    monkeypatch.setenv("EXCEL_MCP_LOCK_TIMEOUT_SECONDS", "120")
    target = tmp_path / "large_50k.xlsx"
    _make_workbook(target, rows=5_000, cols=10)

    def measure_single_writer() -> int:
        gc.collect()
        tracemalloc.start()
        try:
            append_rows_to_sheet(
                str(target),
                rows=[[f"single-{c}" for c in range(10)]],
                sheet_name="Sheet1",
            )
            _, peak = tracemalloc.get_traced_memory()
            return peak
        finally:
            tracemalloc.stop()

    def measure_four_concurrent_writers() -> int:
        barrier = threading.Barrier(4)

        def worker(idx: int) -> None:
            barrier.wait(timeout=15)
            append_rows_to_sheet(
                str(target),
                rows=[[f"parallel-{idx}-{c}" for c in range(10)]],
                sheet_name="Sheet1",
            )

        gc.collect()
        tracemalloc.start()
        try:
            with ThreadPoolExecutor(max_workers=4) as pool:
                futures = [pool.submit(worker, i) for i in range(4)]
                for fut in futures:
                    fut.result()
            _, peak = tracemalloc.get_traced_memory()
            return peak
        finally:
            tracemalloc.stop()

    single_peak = measure_single_writer()
    concurrent_peak = measure_four_concurrent_writers()

    # Serialized per-path writers should stay close to single-writer peak (<< 3.68x)
    assert concurrent_peak < single_peak * 2.0, (
        f"Expected concurrent peak ({concurrent_peak / (1024 * 1024):.2f} MiB) "
        f"to stay near single-writer peak ({single_peak / (1024 * 1024):.2f} MiB)"
    )

    with workbook_session(target, mode="read") as wb:
        ws = wb["Sheet1"]
        assert ws.max_row == 5_005


def test_different_workbook_paths_run_concurrently(tmp_path: Path) -> None:
    """Operations on distinct canonical paths do not block each other."""
    path_a = tmp_path / "a.xlsx"
    path_b = tmp_path / "b.xlsx"
    _make_workbook(path_a)
    _make_workbook(path_b)

    both_inside = threading.Barrier(2)

    def edit_file(path: Path, label: str) -> None:
        with workbook_session(path, mode="edit") as wb:
            # Will raise BrokenBarrierError if a global lock serialized the two paths.
            both_inside.wait(timeout=5)
            wb["Sheet1"]["A2"] = label

    with ThreadPoolExecutor(max_workers=2) as pool:
        f1 = pool.submit(edit_file, path_a, "from_a")
        f2 = pool.submit(edit_file, path_b, "from_b")
        f1.result()
        f2.result()

    with workbook_session(path_a, mode="read") as wb_a:
        assert wb_a["Sheet1"]["A2"].value == "from_a"
    with workbook_session(path_b, mode="read") as wb_b:
        assert wb_b["Sheet1"]["A2"].value == "from_b"


def test_parallel_readers_run_concurrently_and_block_writer(tmp_path: Path) -> None:
    """Shared read locks allow concurrent readers while excluding writers until close."""
    target = tmp_path / "readers.xlsx"
    _make_workbook(target)

    readers_inside = threading.Barrier(2)
    release_readers = threading.Event()
    writer_entered = threading.Event()

    def reader() -> None:
        with workbook_session(target, mode="read") as wb:
            readers_inside.wait(timeout=5)
            assert wb["Sheet1"]["A1"].value == "r1c1"
            release_readers.wait(timeout=5)

    def writer() -> None:
        with workbook_session(target, mode="edit") as wb:
            writer_entered.set()
            wb["Sheet1"]["A1"] = "updated"

    t_r1 = threading.Thread(target=reader)
    t_r2 = threading.Thread(target=reader)
    t_r1.start()
    t_r2.start()

    # Wait briefly for both readers to enter the barrier and hold shared locks
    time.sleep(0.1)
    t_w = threading.Thread(target=writer)
    t_w.start()

    # Writer must not enter while readers are active
    assert not writer_entered.wait(timeout=0.15)

    release_readers.set()
    t_r1.join(timeout=5)
    t_r2.join(timeout=5)
    t_w.join(timeout=5)

    assert writer_entered.is_set()
    with workbook_session(target, mode="read") as wb:
        assert wb["Sheet1"]["A1"].value == "updated"


def test_nested_save_false_and_explicit_atomic_save_no_deadlock(tmp_path: Path) -> None:
    """Nested workbook_session(..., mode='edit', save=False) + atomic_save does not deadlock."""
    target = tmp_path / "nested.xlsx"
    _make_workbook(target)

    with workbook_session(target, mode="edit", save=False) as wb:
        wb["Sheet1"]["A2"] = "explicit-save"
        atomic_save(wb, target)

    with workbook_session(target, mode="read") as wb:
        assert wb["Sheet1"]["A2"].value == "explicit-save"

    # Also verify a real save=False + atomic_save caller (format_range) succeeds
    res = format_range(str(target), "Sheet1", "A1", bold=True)
    assert res["status"] == "success"


def test_lock_acquisition_timeout_raises_clear_error(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Expired EXCEL_MCP_LOCK_TIMEOUT_SECONDS raises a clear TimeoutError."""
    target = tmp_path / "contended.xlsx"
    _make_workbook(target)

    monkeypatch.setenv("EXCEL_MCP_LOCK_TIMEOUT_SECONDS", "0.08")

    holder_entered = threading.Event()
    release_holder = threading.Event()

    def hold_exclusive() -> None:
        with workbook_session(target, mode="edit", save=False):
            holder_entered.set()
            release_holder.wait(timeout=5)

    holder = threading.Thread(target=hold_exclusive)
    holder.start()
    assert holder_entered.wait(timeout=5)
    try:
        with pytest.raises(TimeoutError, match="Timed out.*exclusive lock"):
            with workbook_session(target, mode="edit"):
                pass

        with pytest.raises(TimeoutError, match="Timed out.*shared lock"):
            with workbook_session(target, mode="read"):
                pass
    finally:
        release_holder.set()
        holder.join(timeout=5)


def test_invalid_lock_timeout_env_falls_back_to_default(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("EXCEL_MCP_LOCK_TIMEOUT_SECONDS", "not-a-number")
    assert _get_lock_timeout_seconds() == DEFAULT_LOCK_TIMEOUT_SECONDS

    monkeypatch.setenv("EXCEL_MCP_LOCK_TIMEOUT_SECONDS", "-5")
    assert _get_lock_timeout_seconds() == DEFAULT_LOCK_TIMEOUT_SECONDS

    monkeypatch.setenv("EXCEL_MCP_LOCK_TIMEOUT_SECONDS", "nan")
    assert _get_lock_timeout_seconds() == DEFAULT_LOCK_TIMEOUT_SECONDS

    monkeypatch.setenv("EXCEL_MCP_LOCK_TIMEOUT_SECONDS", "2.5")
    assert _get_lock_timeout_seconds() == 2.5


def test_lock_registry_cleans_up_idle_entries(tmp_path: Path) -> None:
    """Idle lock entries are removed from the registry after sessions complete."""
    keys: list[str] = []
    for idx in range(10):
        target = tmp_path / f"ephemeral_{idx}.xlsx"
        keys.append(_canonical_lock_key(target))
        with workbook_session(target, mode="create") as wb:
            wb["Sheet1"]["A1"] = idx

    for key in keys:
        assert key not in _path_locks._entries


def test_symlink_and_real_path_share_same_lock(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Symlink and real target path resolve to the same canonical lock key."""
    real_path = tmp_path / "real.xlsx"
    link_path = tmp_path / "alias.xlsx"
    _make_workbook(real_path)
    try:
        link_path.symlink_to(real_path)
    except OSError:
        pytest.skip("Symlinks not supported in this environment")

    assert _canonical_lock_key(link_path) == _canonical_lock_key(real_path)

    monkeypatch.setenv("EXCEL_MCP_LOCK_TIMEOUT_SECONDS", "0.08")
    holder_entered = threading.Event()
    release_holder = threading.Event()

    def hold_real() -> None:
        with workbook_session(real_path, mode="edit", save=False):
            holder_entered.set()
            release_holder.wait(timeout=5)

    holder = threading.Thread(target=hold_real)
    holder.start()
    assert holder_entered.wait(timeout=5)
    try:
        with pytest.raises(TimeoutError, match="Timed out"):
            with workbook_session(link_path, mode="edit"):
                pass
    finally:
        release_holder.set()
        holder.join(timeout=5)


def test_atomic_save_sweeps_stale_tmp_files_only(tmp_path: Path) -> None:
    """atomic_save removes .tmp_* files older than threshold and keeps recent ones."""
    target = tmp_path / "cleanup.xlsx"
    stale_tmp = tmp_path / ".tmp_deadbeef_cleanup.xlsx"
    recent_tmp = tmp_path / ".tmp_active_cleanup.xlsx"
    regular_file = tmp_path / "keep_me.txt"

    stale_tmp.write_bytes(b"stale")
    recent_tmp.write_bytes(b"recent")
    regular_file.write_text("keep", encoding="utf-8")

    old_mtime = time.time() - (DEFAULT_STALE_TMP_AGE_SECONDS + 120.0)
    os.utime(stale_tmp, (old_mtime, old_mtime))

    wb = openpyxl.Workbook()
    try:
        atomic_save(wb, target)
    finally:
        wb.close()

    assert target.exists()
    assert not stale_tmp.exists()
    assert recent_tmp.exists()
    assert regular_file.exists()
