"""Tests for default Documents directory fallback and environment overrides."""

from __future__ import annotations

import os
import sys
from pathlib import Path

import openpyxl
import pytest

from excel_mcp.config import MCPExcelConfig, _default_documents_directory
from excel_mcp.core._io import atomic_save
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.utils.paths import (
    is_path_allowed,
    resolve_and_check_path,
    resolve_target_path,
    validate_path_safety,
)


def test_default_directory_uses_user_documents(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """When ~/Documents is writable and env vars are unset, default to ~/Documents."""
    fake_home = tmp_path / "Users" / "Tester"
    (fake_home / "Documents").mkdir(parents=True)

    monkeypatch.delenv("DIRECTORY", raising=False)
    monkeypatch.delenv("EXCEL_MCP_DIRS", raising=False)
    monkeypatch.setattr(Path, "home", staticmethod(lambda: fake_home))

    expected = str(fake_home / "Documents")
    assert _default_documents_directory() == expected
    assert MCPExcelConfig().directory == expected


def test_directory_env_var_overrides_default(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Explicit DIRECTORY env var still overrides the ~/Documents default."""
    custom_dir = tmp_path / "custom_sheets"
    custom_dir.mkdir(parents=True)

    monkeypatch.setenv("DIRECTORY", str(custom_dir))
    assert MCPExcelConfig().directory == str(custom_dir)


def test_relative_filename_resolves_inside_allowed_root(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Relative filenames anchor to the primary allowed directory instead of cwd."""
    docs_dir = tmp_path / "Documents"
    docs_dir.mkdir(parents=True)
    other_cwd = tmp_path / "System32"
    other_cwd.mkdir(parents=True)

    monkeypatch.setenv("EXCEL_MCP_DIRS", str(docs_dir))
    monkeypatch.setattr(Path, "cwd", staticmethod(lambda: other_cwd))

    resolved, err = resolve_and_check_path("reporte.xlsx")
    assert err is None
    assert resolved == str((docs_dir / "reporte.xlsx").resolve())
    assert (
        resolve_target_path("sub/enero.xlsx")
        == (docs_dir / "sub" / "enero.xlsx").resolve()
    )


def test_relative_path_traversal_is_blocked(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Relative path traversal escaping the allowed root must still be rejected."""
    docs_dir = tmp_path / "Documents"
    docs_dir.mkdir(parents=True)
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(docs_dir))

    allowed, msg = is_path_allowed("../../Windows/System32/evil.xlsx")
    assert not allowed
    assert msg is not None and "not in allowed directories" in msg

    resolved, err = resolve_and_check_path("../../Windows/System32/evil.xlsx")
    assert resolved is None
    assert err is not None and err["status"] == "error"


def test_windir_fallback_returns_user_documents_when_cwd_inside_windir(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """When ~/Documents does not exist and cwd is under WINDIR, prefer ~/Documents."""
    fake_home = tmp_path / "Users" / "ServiceAccount"
    fake_home.mkdir(parents=True)
    fake_windir = tmp_path / "Windows"
    fake_sys32 = fake_windir / "System32"
    fake_sys32.mkdir(parents=True)

    monkeypatch.setenv("WINDIR", str(fake_windir))
    monkeypatch.setattr(Path, "home", staticmethod(lambda: fake_home))
    monkeypatch.setattr(Path, "cwd", staticmethod(lambda: fake_sys32))

    assert _default_documents_directory() == str(fake_home / "Documents")


def test_windir_fallback_uses_local_documents_when_cwd_outside_windir(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """When ~/Documents is absent and cwd is outside WINDIR, fall back to ./documents."""
    fake_home = tmp_path / "Users" / "NoDocs"
    fake_home.mkdir(parents=True)
    fake_windir = tmp_path / "Windows"
    fake_windir.mkdir(parents=True)
    project_dir = tmp_path / "workspace"
    project_dir.mkdir(parents=True)

    monkeypatch.setenv("WINDIR", str(fake_windir))
    monkeypatch.setattr(Path, "home", staticmethod(lambda: fake_home))
    monkeypatch.setattr(Path, "cwd", staticmethod(lambda: project_dir))

    assert _default_documents_directory() == "./documents"


@pytest.mark.skipif(sys.platform != "win32", reason="Windows-only native WINDIR check")
def test_native_windows_windir_fallback(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """On native Windows runners, real WINDIR triggers the ~/Documents fallback."""
    windir = Path(os.environ["WINDIR"])
    assert windir.is_dir()

    fake_home = tmp_path / "NoDocsHome"
    fake_home.mkdir(parents=True)
    monkeypatch.setattr(Path, "home", staticmethod(lambda: fake_home))
    monkeypatch.chdir(windir)

    assert _default_documents_directory() == str(fake_home / "Documents")


@pytest.mark.skipif(sys.platform != "darwin", reason="macOS-only native path check")
def test_native_macos_symlink_path_resolution(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """On native macOS runners, /var -> /private/var resolution stays inside EXCEL_MCP_DIRS."""
    docs_dir = tmp_path / "docs"
    docs_dir.mkdir(parents=True)
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(docs_dir))

    resolved, err = resolve_and_check_path(str(docs_dir / "quarterly.xlsx"))
    assert err is None
    assert resolved == str((docs_dir / "quarterly.xlsx").resolve())


@pytest.mark.parametrize(
    ("candidate", "expected_fragment"),
    [
        ("CON.xlsx", "Reserved Windows device name"),
        ("nul.xlsx", "Reserved Windows device name"),
        ("sub/PRN.xlsx", "Reserved Windows device name"),
        ("AUX.xlsx", "Reserved Windows device name"),
        ("COM1.xlsx", "Reserved Windows device name"),
        ("LPT9.xlsx", "Reserved Windows device name"),
        (r"\\fileserver\share\report.xlsx", "UNC network paths"),
        ("//fileserver/share/report.xlsx", "UNC network paths"),
        ("report.xlsx:hidden_stream", "Alternate data streams"),
        (r"C:\Users\demo\report.xlsx:ads", "Alternate data streams"),
    ],
)
def test_windows_device_name_unc_and_ads_guards(
    candidate: str, expected_fragment: str
) -> None:
    """Windows path hazards are blocked consistently across Linux, macOS, and Windows."""
    err = validate_path_safety(candidate)
    assert err is not None
    assert expected_fragment in err


def test_valid_windows_drive_prefix_passes_safety_check() -> None:
    """Standard Windows drive letter prefixes are not rejected as alternate data streams."""
    assert validate_path_safety(r"C:\Users\Tester\Documents\budget.xlsx") is None


def test_atomic_save_replaces_existing_workbook_cleanly(tmp_path: Path) -> None:
    """atomic_save atomically replaces an existing .xlsx without leaving temp files."""
    target = tmp_path / "ledger.xlsx"

    wb1 = openpyxl.Workbook()
    assert wb1.active is not None
    wb1.active["A1"] = "v1"
    saved1 = atomic_save(wb1, target)
    wb1.close()
    assert saved1 == target.resolve()

    wb2 = openpyxl.Workbook()
    assert wb2.active is not None
    wb2.active["A1"] = "v2"
    wb2.active["B1"] = 42
    saved2 = atomic_save(wb2, target)
    wb2.close()
    assert saved2 == target.resolve()

    leftovers = [p.name for p in tmp_path.iterdir() if p.name.startswith(".tmp_")]
    assert leftovers == []

    reloaded = openpyxl.load_workbook(target)
    try:
        assert reloaded.active is not None
        assert reloaded.active["A1"].value == "v2"
        assert reloaded.active["B1"].value == 42
    finally:
        reloaded.close()


def test_atomic_save_preserves_existing_file_when_size_limit_exceeded(
    tmp_path: Path,
) -> None:
    """A rejected atomic_save cleans up its temp file and preserves the prior workbook."""
    target = tmp_path / "protected.xlsx"

    wb_initial = openpyxl.Workbook()
    assert wb_initial.active is not None
    wb_initial.active["A1"] = "original"
    atomic_save(wb_initial, target)
    wb_initial.close()

    wb_oversized = openpyxl.Workbook()
    assert wb_oversized.active is not None
    wb_oversized.active["A1"] = "oversized"
    with pytest.raises(ValidationError, match="exceeds maximum allowed size"):
        atomic_save(wb_oversized, target, max_file_size=10)
    wb_oversized.close()

    leftovers = [p.name for p in tmp_path.iterdir() if p.name.startswith(".tmp_")]
    assert leftovers == []

    reloaded = openpyxl.load_workbook(target)
    try:
        assert reloaded.active is not None
        assert reloaded.active["A1"].value == "original"
    finally:
        reloaded.close()
