"""Tests for dir_fd, O_NOFOLLOW, single-descriptor reads, and sandbox I/O guards."""

from __future__ import annotations

import asyncio
import os
from pathlib import Path
import socket
import stat
from types import SimpleNamespace
from unittest.mock import patch

import openpyxl
import pytest

from excel_mcp.core import _io
from excel_mcp.core._io import atomic_save, workbook_session
from excel_mcp.utils import guards, safe_io
from excel_mcp.utils.guards import _check_resolved_access, tool_guard
from excel_mcp.utils.paths import validate_file_constraints


def _count_open_fds() -> int:
    fd_dir = Path("/proc/self/fd")
    if fd_dir.is_dir():
        return len(list(fd_dir.iterdir()))
    return -1


def _write_sample_workbook(path: Path, value: str = "hello") -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws["A1"] = value
    wb.save(path)
    wb.close()


class TestValidateFileConstraintsSpecialFiles:
    """Requirement 1: validate_file_constraints rejects non-regular files via os.lstat."""

    def test_rejects_fifo_without_blocking(self, tmp_path: Path) -> None:
        if not hasattr(os, "mkfifo"):
            pytest.skip("os.mkfifo not supported on this platform")
        fifo_path = tmp_path / "pipe.xlsx"
        os.mkfifo(fifo_path)

        err = validate_file_constraints(fifo_path)
        assert err is not None
        assert "not a regular file" in err

    def test_rejects_unix_socket_without_blocking(self, tmp_path: Path) -> None:
        if not hasattr(socket, "AF_UNIX"):
            pytest.skip("AF_UNIX not supported on this platform")
        import tempfile

        sock_path = tmp_path / "ipc.xlsx"
        short_dir: tempfile.TemporaryDirectory[str] | None = None
        if len(str(sock_path).encode("utf-8")) >= 96 and Path("/tmp").is_dir():
            short_dir = tempfile.TemporaryDirectory(dir="/tmp")
            sock_path = Path(short_dir.name) / "ipc.xlsx"
        srv = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
        try:
            srv.bind(str(sock_path))
            err = validate_file_constraints(sock_path)
            assert err is not None
            assert "not a regular file" in err
        finally:
            srv.close()
            if short_dir is not None:
                short_dir.cleanup()

    def test_rejects_valid_and_broken_symlinks(self, tmp_path: Path) -> None:
        real_file = tmp_path / "real.xlsx"
        _write_sample_workbook(real_file)

        link_path = tmp_path / "link.xlsx"
        broken_link = tmp_path / "broken.xlsx"
        try:
            os.symlink(real_file, link_path)
            os.symlink(tmp_path / "does_not_exist.xlsx", broken_link)
        except (OSError, NotImplementedError):
            pytest.skip("Symlinks not supported on this platform")

        err_valid = validate_file_constraints(link_path)
        assert err_valid is not None
        assert "Symbolic links" in err_valid

        err_broken = validate_file_constraints(broken_link)
        assert err_broken is not None
        assert "Symbolic links" in err_broken

    def test_rejects_device_node(self, tmp_path: Path) -> None:
        fake_dev = tmp_path / "dev.xlsx"
        fake_stat = SimpleNamespace(st_mode=stat.S_IFCHR | 0o600, st_size=0)
        with patch("excel_mcp.utils.paths.os.lstat", return_value=fake_stat):
            err = validate_file_constraints(fake_dev)
        assert err is not None
        assert "not a regular file" in err

    def test_rejects_directory_with_xlsx_suffix(self, tmp_path: Path) -> None:
        dir_xlsx = tmp_path / "folder.xlsx"
        dir_xlsx.mkdir()
        err = validate_file_constraints(dir_xlsx)
        assert err is not None
        assert "directory" in err.lower()


class TestBoundedAncestorAccessCheck:
    """Requirement 2: _check_resolved_access never checks os.access outside sandbox."""

    def test_stops_at_missing_sandbox_root_without_probing_outside(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        missing_root = tmp_path / "nonexistent_sandbox"
        target = missing_root / "sub" / "book.xlsx"
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(missing_root))

        probed: list[Path] = []
        real_access = os.access

        def spy_access(p: object, mode: int, **kwargs: object) -> bool:
            probed.append(Path(os.fspath(p)))  # type: ignore[arg-type]
            return real_access(p, mode, **kwargs)  # type: ignore[arg-type]

        with patch.object(guards.os, "access", side_effect=spy_access):
            with pytest.raises(PermissionError, match="Write access denied"):
                _check_resolved_access(target, read_only=False, create_dirs=False)

        assert all(
            p == missing_root.resolve() or p.is_relative_to(missing_root.resolve())
            for p in probed
        )
        assert probed == []

    def test_rejects_path_outside_allowed_roots(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        allowed = tmp_path / "allowed"
        allowed.mkdir()
        outside = tmp_path / "outside" / "book.xlsx"
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(allowed))

        with pytest.raises(PermissionError, match="not in allowed directories"):
            _check_resolved_access(outside, read_only=False, create_dirs=False)


class TestSingleDescriptorReadAndSymlinkProtection:
    """Requirements 3 & 4: single open with O_NOFOLLOW | O_NONBLOCK and fstat."""

    def test_workbook_session_read_opens_target_once_with_dir_fd_and_nofollow(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        sub = tmp_path / "reports"
        sub.mkdir()
        target = sub / "metrics.xlsx"
        _write_sample_workbook(target, "single-fd-ok")

        file_opens: list[tuple[str, int, int | None]] = []
        real_os_open = os.open

        def spy_os_open(
            path: object, flags: int, mode: int = 0o777, *, dir_fd: int | None = None
        ) -> int:
            name = os.fspath(path)  # type: ignore[arg-type]
            if isinstance(name, str) and name.endswith("metrics.xlsx"):
                file_opens.append((name, flags, dir_fd))
            return real_os_open(path, flags, mode, dir_fd=dir_fd)  # type: ignore[arg-type]

        with patch.object(safe_io.os, "open", side_effect=spy_os_open):
            with workbook_session(target, mode="read", data_only=True) as wb:
                ws = wb.active
                assert ws is not None
                assert ws["A1"].value == "single-fd-ok"

        if safe_io._SUPPORTS_DIR_FD:
            assert len(file_opens) == 1
            opened_name, opened_flags, opened_dir_fd = file_opens[0]
            assert opened_name == "metrics.xlsx"
            assert opened_dir_fd is not None
            assert opened_flags & os.O_NOFOLLOW
            assert opened_flags & os.O_NONBLOCK

    def test_workbook_session_rejects_file_symlink(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        sandbox = tmp_path / "sandbox"
        outside = tmp_path / "outside"
        sandbox.mkdir()
        outside.mkdir()
        secret = outside / "secret.xlsx"
        _write_sample_workbook(secret, "secret")
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(sandbox))

        link = sandbox / "escaped.xlsx"
        try:
            os.symlink(secret, link)
        except (OSError, NotImplementedError):
            pytest.skip("Symlinks not supported on this platform")

        with pytest.raises(PermissionError, match="Symbolic link"):
            with workbook_session(link, mode="read"):
                pass

    def test_workbook_session_rejects_parent_dir_symlink(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        sandbox = tmp_path / "sandbox"
        outside = tmp_path / "outside"
        sandbox.mkdir()
        outside.mkdir()
        secret = outside / "secret.xlsx"
        _write_sample_workbook(secret, "secret")
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(sandbox))

        dir_link = sandbox / "sub"
        try:
            os.symlink(outside, dir_link)
        except (OSError, NotImplementedError):
            pytest.skip("Symlinks not supported on this platform")

        with pytest.raises(PermissionError, match="Symbolic link"):
            with workbook_session(dir_link / "secret.xlsx", mode="read"):
                pass

    def test_workbook_session_rejects_fifo_without_blocking(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        if not hasattr(os, "mkfifo"):
            pytest.skip("os.mkfifo not supported on this platform")
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        fifo = tmp_path / "pipe.xlsx"
        os.mkfifo(fifo)

        with pytest.raises(PermissionError, match="not a regular file"):
            with workbook_session(fifo, mode="read"):
                pass


class TestAtomicSaveCreateDirsAndDirFd:
    """Requirement 5: atomic_save respects create_dirs and uses dir_fd."""

    def test_atomic_save_fails_when_parent_missing_and_create_dirs_false(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        missing_parent = tmp_path / "missing_dir"
        target = missing_parent / "out.xlsx"
        wb = openpyxl.Workbook()
        try:
            with pytest.raises(FileNotFoundError):
                atomic_save(wb, target)
            assert not missing_parent.exists()
        finally:
            wb.close()

    def test_atomic_save_creates_parent_when_create_dirs_true_and_uses_dir_fd(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        target = tmp_path / "deep" / "nested" / "out.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws["A1"] = "dirfd-ok"

        replace_calls: list[tuple[object, object, int | None, int | None]] = []
        real_replace = os.replace

        def spy_replace(
            src: object,
            dst: object,
            *,
            src_dir_fd: int | None = None,
            dst_dir_fd: int | None = None,
        ) -> None:
            replace_calls.append((src, dst, src_dir_fd, dst_dir_fd))
            real_replace(
                src,
                dst,
                src_dir_fd=src_dir_fd,
                dst_dir_fd=dst_dir_fd,  # type: ignore[arg-type]
            )

        try:
            with patch.object(_io.os, "replace", side_effect=spy_replace):
                saved = atomic_save(wb, target, create_dirs=True)
            assert saved == target
            assert target.exists()
            if safe_io._SUPPORTS_DIR_FD:
                assert len(replace_calls) == 1
                _, dst, src_fd, dst_fd = replace_calls[0]
                assert dst == "out.xlsx"
                assert src_fd is not None and src_fd == dst_fd
        finally:
            wb.close()

    def test_tool_guard_propagates_create_dirs_false_and_true(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))

        @tool_guard(path_param="filename", create_dirs=False)
        def write_no_mkdir(filename: str) -> dict[str, str]:
            with workbook_session(filename, mode="create") as wb:
                assert wb.active is not None
                wb.active["A1"] = "nope"
            return {"status": "success"}

        @tool_guard(path_param="filename", create_dirs=True)
        async def write_with_mkdir(filename: str) -> dict[str, str]:
            with workbook_session(filename, mode="create") as wb:
                assert wb.active is not None
                wb.active["A1"] = "yes"
            return {"status": "success"}

        blocked_dir = tmp_path / "should_not_exist"
        res_blocked = write_no_mkdir(str(blocked_dir / "a.xlsx"))
        assert res_blocked["status"] == "error"
        assert not blocked_dir.exists()

        allowed_dir = tmp_path / "should_exist"
        res_allowed = asyncio.run(write_with_mkdir(str(allowed_dir / "b.xlsx")))
        assert res_allowed["status"] == "success"
        assert (allowed_dir / "b.xlsx").exists()

    def test_atomic_save_rejects_existing_symlink_destination(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        sandbox = tmp_path / "sandbox"
        outside = tmp_path / "outside"
        sandbox.mkdir()
        outside.mkdir()
        victim = outside / "victim.xlsx"
        _write_sample_workbook(victim, "untouched")
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(sandbox))

        link = sandbox / "target.xlsx"
        try:
            os.symlink(victim, link)
        except (OSError, NotImplementedError):
            pytest.skip("Symlinks not supported on this platform")

        wb = openpyxl.Workbook()
        try:
            with pytest.raises(PermissionError, match="symbolic link"):
                atomic_save(wb, link)
        finally:
            wb.close()

        # Verify outside victim file was never modified
        with workbook_session(victim, mode="read") as check_wb:
            assert check_wb.active is not None
            assert check_wb.active["A1"].value == "untouched"

    def test_atomic_save_rejects_existing_fifo_destination(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        if not hasattr(os, "mkfifo"):
            pytest.skip("os.mkfifo not supported on this platform")
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        fifo = tmp_path / "dest.xlsx"
        os.mkfifo(fifo)

        wb = openpyxl.Workbook()
        try:
            with pytest.raises(PermissionError, match="non-regular file"):
                atomic_save(wb, fifo)
        finally:
            wb.close()


class TestDescriptorHygieneAndWindowsFallback:
    """Verify deterministic descriptor cleanup and Windows fallback parity."""

    def test_no_file_descriptor_leaks_across_operations(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        before = _count_open_fds()
        if before < 0:
            pytest.skip("/proc/self/fd not available on this platform")

        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        target = tmp_path / "fd_check.xlsx"
        with workbook_session(target, mode="create") as wb:
            assert wb.active is not None
            wb.active["A1"] = "ok"

        with workbook_session(target, mode="read") as wb:
            assert wb.active is not None
            assert wb.active["A1"].value == "ok"

        with pytest.raises(FileNotFoundError):
            with workbook_session(tmp_path / "missing.xlsx", mode="read"):
                pass

        with pytest.raises(FileNotFoundError):
            with workbook_session(tmp_path / "nope" / "x.xlsx", mode="create"):
                pass

        after = _count_open_fds()
        assert after == before

    def test_windows_fallback_roundtrip_and_create_dirs(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
        monkeypatch.setattr(safe_io, "_SUPPORTS_DIR_FD", False)

        missing_target = tmp_path / "win_sub" / "book.xlsx"
        wb = openpyxl.Workbook()
        try:
            with pytest.raises(FileNotFoundError):
                atomic_save(wb, missing_target, create_dirs=False)
            assert not missing_target.parent.exists()

            saved = atomic_save(wb, missing_target, create_dirs=True)
            assert saved == missing_target
        finally:
            wb.close()

        with workbook_session(missing_target, mode="read") as loaded:
            assert loaded.active is not None

        # Symlink rejection on Windows fallback
        link = tmp_path / "win_link.xlsx"
        try:
            os.symlink(missing_target, link)
        except (OSError, NotImplementedError):
            return
        with pytest.raises(PermissionError, match="Symbolic link"):
            with workbook_session(link, mode="read"):
                pass
