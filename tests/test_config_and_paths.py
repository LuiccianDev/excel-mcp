"""Tests for side-effect-free FileConfig validation and path security helpers."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

from excel_mcp.config import (
    ALLOWED_USER_CONFIG_KEYS,
    ConfigurationError,
    ConfigurationManager,
    FileConfig,
    MCPExcelConfig,
    _default_documents_directory,
    config_manager,
    get_config,
    get_directory,
    get_max_file_size,
    reload_configuration,
)
from excel_mcp.core._io import atomic_save
from excel_mcp.exceptions import ValidationError
from excel_mcp.server import create_server
from excel_mcp.utils.paths import (
    is_path_allowed,
    resolve_allowed_directories,
    resolve_and_check_path,
    resolve_max_file_size,
    resolve_target_path,
    validate_and_resolve_path,
    validate_file_constraints,
    validate_path_safety,
)


def test_file_config_validation_does_not_create_directory(tmp_path: Path) -> None:
    non_existent = tmp_path / "should_not_exist_yet"
    cfg = FileConfig(directory=str(non_existent))
    assert cfg.directory == str(non_existent.resolve())
    assert not non_existent.exists()


def test_file_config_rejects_file_as_directory(tmp_path: Path) -> None:
    existing_file = tmp_path / "regular_file.txt"
    existing_file.write_text("hello", encoding="utf-8")
    with pytest.raises(ValueError, match="Path is not a directory"):
        FileConfig(directory=str(existing_file))


def test_file_config_rejects_empty_dir_and_bad_extensions(tmp_path: Path) -> None:
    with pytest.raises(ValueError, match="Directory cannot be empty"):
        FileConfig(directory="   ")
    with pytest.raises(ValueError, match="File extension must start with"):
        FileConfig(directory=str(tmp_path), allowed_extensions=["xlsx"])


def test_mcp_config_placeholder_and_user_config_resolution(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    docs_dir = tmp_path / "Documents"
    docs_dir.mkdir()
    monkeypatch.setattr(Path, "home", staticmethod(lambda: tmp_path))
    monkeypatch.setenv("DIRECTORY", "${workspaceFolder}")

    with pytest.raises(ConfigurationError, match="unexpanded placeholder"):
        MCPExcelConfig()

    monkeypatch.setenv("DIRECTORY", "${user_config:directory}")
    with pytest.raises(ConfigurationError, match="unexpanded placeholder"):
        MCPExcelConfig()

    monkeypatch.setenv("DIRECTORY", "${user_config.directory}")
    with pytest.raises(ConfigurationError, match="unexpanded placeholder"):
        MCPExcelConfig()

    # Non-whitelisted key must be rejected without consulting arbitrary os.environ entries.
    secret_dir = tmp_path / "secret_dir"
    secret_dir.mkdir()
    monkeypatch.setenv("MY_DIR", str(secret_dir))
    monkeypatch.delenv("DIRECTORY", raising=False)
    with pytest.raises(ConfigurationError, match="Disallowed user_config key"):
        MCPExcelConfig(directory="${user_config.my_dir}")

    # Unresolved whitelisted directory must fail closed without falling back to os.getcwd().
    fallback_cwd = tmp_path / "cwd_fallback"
    fallback_cwd.mkdir()
    monkeypatch.chdir(fallback_cwd)
    monkeypatch.delenv("DIRECTORY", raising=False)
    with pytest.raises(ConfigurationError, match="failed closed"):
        MCPExcelConfig(directory="${user_config.directory}")

    # Unresolved or non-whitelisted log_level must fail closed.
    monkeypatch.setenv("MISSING_LEVEL", "DEBUG")
    with pytest.raises(ConfigurationError, match="Disallowed user_config key"):
        MCPExcelConfig(log_level="${user_config.missing_level}")

    monkeypatch.delenv("LOG_LEVEL", raising=False)
    with pytest.raises(ConfigurationError, match="failed closed"):
        MCPExcelConfig(log_level="${user_config.log_level}")

    # Whitelisted keys resolve when their mapped environment variables are set.
    assert ALLOWED_USER_CONFIG_KEYS == frozenset(
        {"directory", "log_level", "max_file_size"}
    )
    allowed_dir = tmp_path / "allowed"
    allowed_dir.mkdir()
    monkeypatch.setenv("DIRECTORY", str(allowed_dir))
    monkeypatch.setenv("LOG_LEVEL", "WARNING")
    monkeypatch.setenv("MAX_FILE_SIZE", "4096")
    resolved_cfg = MCPExcelConfig(
        directory="${user_config.directory}",
        log_level="${user_config.log_level}",
        max_file_size="${user_config.max_file_size}",
    )
    assert resolved_cfg.directory == str(allowed_dir)
    assert resolved_cfg.log_level == "WARNING"
    assert resolved_cfg.max_file_size == 4096
    assert resolved_cfg.file_config.max_file_size == 4096


def test_resolve_allowed_directories_fails_closed_on_empty_or_unexpanded_env(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    docs_dir = tmp_path / "Documents"
    docs_dir.mkdir()
    monkeypatch.setattr(Path, "home", staticmethod(lambda: tmp_path))
    monkeypatch.delenv("DIRECTORY", raising=False)

    for bad_value in (
        "${user_config:directory}",
        "${user_config.directory}",
        "${workspaceFolder}",
        "",
        "   , ,  ",
    ):
        monkeypatch.setenv("EXCEL_MCP_DIRS", bad_value)
        with pytest.raises(ConfigurationError):
            resolve_allowed_directories()
        with pytest.raises(ConfigurationError):
            create_server()
        allowed, err = is_path_allowed("report.xlsx")
        assert allowed is False
        assert err is not None
        resolved, payload = resolve_and_check_path("report.xlsx")
        assert resolved is None
        assert payload is not None and payload["status"] == "error"

    # Even if DIRECTORY is valid, an invalid EXCEL_MCP_DIRS must fail closed.
    valid_dir = tmp_path / "valid"
    valid_dir.mkdir()
    monkeypatch.setenv("DIRECTORY", str(valid_dir))
    monkeypatch.setenv("EXCEL_MCP_DIRS", "${user_config.directory}")
    with pytest.raises(ConfigurationError):
        resolve_allowed_directories()

    # If EXCEL_MCP_DIRS is unset and DIRECTORY has only placeholders or is empty, fail closed.
    monkeypatch.delenv("EXCEL_MCP_DIRS", raising=False)
    for bad_value in ("${user_config.directory}", "${user_config:directory}", "", "  "):
        monkeypatch.setenv("DIRECTORY", bad_value)
        with pytest.raises(ConfigurationError):
            resolve_allowed_directories()


@pytest.mark.parametrize(
    "drive_relative",
    [
        "C:report.xlsx",
        "c:report.xlsx",
        "C:",
        "D:subdir/report.xlsx",
        "d:..\\secret.xlsx",
        "  C:report.xlsx",
    ],
)
def test_windows_drive_relative_paths_are_rejected(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, drive_relative: str
) -> None:
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    monkeypatch.delenv("DIRECTORY", raising=False)

    hazard = validate_path_safety(drive_relative)
    assert hazard is not None
    assert "drive-relative" in hazard.lower()

    with pytest.raises(ValueError, match="Drive-relative Windows paths"):
        resolve_target_path(drive_relative)

    allowed, err = is_path_allowed(drive_relative)
    assert allowed is False
    assert err is not None

    resolved, payload = resolve_and_check_path(drive_relative)
    assert resolved is None
    assert payload is not None and payload["status"] == "error"


def test_windows_absolute_drive_paths_pass_safety_check() -> None:
    assert validate_path_safety(r"C:\Users\Alice\report.xlsx") is None
    assert validate_path_safety("D:/Reports/summary.xlsx") is None
    assert validate_path_safety(r"C:\Users\Alice\report.xlsx:ads") is not None


def test_file_config_max_file_size_is_enforced_across_validators(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    monkeypatch.delenv("DIRECTORY", raising=False)
    monkeypatch.delenv("MAX_FILE_SIZE", raising=False)
    monkeypatch.delenv("EXCEL_MCP_MAX_FILE_SIZE", raising=False)

    workbook = tmp_path / "oversized.xlsx"
    workbook.write_bytes(b"0" * 2048)

    manager = ConfigurationManager()
    original_config = manager._config
    try:
        reload_configuration(directory=str(tmp_path), max_file_size=1024)
        assert get_max_file_size() == 1024
        assert resolve_max_file_size() == 1024

        err = validate_file_constraints(workbook)
        assert err is not None and "exceeds maximum allowed size" in err

        resolved, val_err = validate_and_resolve_path(workbook)
        assert resolved is None
        assert val_err is not None and "exceeds maximum allowed size" in val_err

        checked, payload = resolve_and_check_path(workbook)
        assert checked is None
        assert payload is not None and payload["status"] == "error"

        # atomic_save also enforces configured max_file_size when not explicitly overridden.
        wb = openpyxl.Workbook()
        with pytest.raises(ValidationError, match="exceeds maximum allowed size"):
            atomic_save(wb, tmp_path / "saved.xlsx")
        wb.close()

        # Raising the configured limit allows validation to succeed.
        reload_configuration(directory=str(tmp_path), max_file_size=4096)
        assert validate_file_constraints(workbook) is None
        resolved_ok, val_err_ok = validate_and_resolve_path(workbook)
        assert val_err_ok is None
        assert resolved_ok == workbook.resolve()
    finally:
        manager._config = original_config

    # Environment variable override (MAX_FILE_SIZE and EXCEL_MCP_MAX_FILE_SIZE).
    monkeypatch.setenv("MAX_FILE_SIZE", "1024")
    assert resolve_max_file_size() == 1024
    assert validate_file_constraints(workbook) is not None

    monkeypatch.setenv("EXCEL_MCP_MAX_FILE_SIZE", "4096")
    assert resolve_max_file_size() == 4096
    assert validate_file_constraints(workbook) is None

    # Invalid or unexpanded env values fail closed.
    for bad_size in ("", "0", "-10", "not-an-int", "${user_config.max_file_size}"):
        monkeypatch.setenv("EXCEL_MCP_MAX_FILE_SIZE", bad_size)
        with pytest.raises(ConfigurationError):
            resolve_max_file_size()
        assert validate_file_constraints(workbook) is not None


def test_default_documents_directory_fallbacks(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    missing_home = tmp_path / "no_home"
    monkeypatch.setattr(Path, "home", staticmethod(lambda: missing_home))
    monkeypatch.delenv("WINDIR", raising=False)
    assert _default_documents_directory() == "./documents"

    win_dir = tmp_path / "Windows"
    win_dir.mkdir()
    monkeypatch.chdir(win_dir)
    monkeypatch.setenv("WINDIR", str(win_dir))
    assert _default_documents_directory() == str(missing_home / "Documents")


def test_configuration_manager_helpers_and_error_translation(tmp_path: Path) -> None:
    manager = ConfigurationManager()
    original_config = manager._config
    try:
        reload_configuration(directory=str(tmp_path), log_level="DEBUG")
        assert get_config().directory == str(tmp_path)
        assert get_directory() == str(tmp_path)
        assert manager.get_log_level() == "DEBUG"
        summary = manager.get_configuration_summary()
        assert str(tmp_path) in summary
        assert "DEBUG" in summary

        with pytest.raises(ConfigurationError, match="Configuration loading failed"):
            reload_configuration(directory="")
    finally:
        manager._config = original_config


def test_resolve_and_check_path_missing_target_returns_error() -> None:
    resolved, err = resolve_and_check_path(None, None)
    assert resolved is None
    assert err is not None
    assert err["status"] == "error"


def test_configuration_manager_loads_lazily_on_first_access(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    original_config = config_manager._config
    try:
        config_manager._config = None
        monkeypatch.setenv("DIRECTORY", str(tmp_path))

        manager = ConfigurationManager()
        assert manager is config_manager
        assert manager._config is None

        loaded = manager.config
        assert manager._config is loaded
        assert loaded.directory == str(tmp_path)
        assert get_directory() == str(tmp_path)
    finally:
        config_manager._config = original_config


@pytest.mark.parametrize(
    ("raw_level", "expected"),
    [
        ("debug", "DEBUG"),
        ("  warning ", "WARNING"),
        ("Error", "ERROR"),
        ("critical", "CRITICAL"),
        ("INVALID", "INFO"),
        ("", "INFO"),
    ],
)
def test_mcp_config_normalizes_log_level(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, raw_level: str, expected: str
) -> None:
    monkeypatch.setenv("DIRECTORY", str(tmp_path))
    monkeypatch.setenv("LOG_LEVEL", raw_level)
    cfg = MCPExcelConfig()
    assert cfg.log_level == expected


def test_mcp_config_normalizes_non_string_log_level(tmp_path: Path) -> None:
    cfg = MCPExcelConfig(directory=str(tmp_path), log_level=None)  # type: ignore[arg-type]
    assert cfg.log_level == "INFO"


def test_resolve_allowed_directories_prioritizes_excel_mcp_dirs_and_ignores_placeholders(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    allowed_dir = tmp_path / "allowed"
    allowed_dir.mkdir()
    ambient_file = tmp_path / "ambient_file.txt"
    ambient_file.write_text("not a dir", encoding="utf-8")

    monkeypatch.setenv("DIRECTORY", str(ambient_file))
    monkeypatch.setenv("EXCEL_MCP_DIRS", f"${{user_config:directory}}, {allowed_dir}")

    assert resolve_allowed_directories() == [str(allowed_dir.resolve())]


@pytest.mark.parametrize(
    ("log_level", "expected_level"),
    [
        ("debug", "DEBUG"),
        ("INVALID", "INFO"),
    ],
)
def test_subprocess_import_and_startup_isolated_from_ambient_directory_and_log_level(
    tmp_path: Path, log_level: str, expected_level: str
) -> None:
    ambient_file = tmp_path / "regular_file.txt"
    ambient_file.write_text("not a directory", encoding="utf-8")
    valid_dir = tmp_path / "spreadsheets"
    valid_dir.mkdir()

    env = os.environ.copy()
    env["DIRECTORY"] = str(ambient_file)
    env["EXCEL_MCP_DIRS"] = str(valid_dir)
    env["LOG_LEVEL"] = log_level

    script = (
        "import json\n"
        "from excel_mcp.config import config_manager, get_config\n"
        "assert config_manager._config is None, 'config loaded eagerly at import'\n"
        "from excel_mcp.__main__ import validate_and_apply_configuration\n"
        "validate_and_apply_configuration()\n"
        "cfg = get_config()\n"
        "print(json.dumps({'directory': cfg.directory, 'log_level': cfg.log_level}))\n"
    )
    proc = subprocess.run(
        [sys.executable, "-c", script],
        env=env,
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, proc.stderr
    payload = json.loads(proc.stdout)
    assert payload["directory"] == str(valid_dir.resolve())
    assert payload["log_level"] == expected_level
