"""Tests for the unified allowed-directory resolver."""

from __future__ import annotations

import os

import openpyxl

from excel_mcp.utils.paths import is_path_allowed, resolve_allowed_directories


def test_mcp_allowed_directories_takes_precedence(monkeypatch, tmp_path):
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    monkeypatch.setenv("DIRECTORY", str(tmp_path / "legacy"))
    assert resolve_allowed_directories() == [str(tmp_path.resolve())]


def test_directory_env_is_used_as_fallback(monkeypatch, tmp_path):
    monkeypatch.delenv("EXCEL_MCP_DIRS", raising=False)
    monkeypatch.setenv("DIRECTORY", str(tmp_path))
    assert resolve_allowed_directories() == [str(tmp_path.resolve())]


def test_multiple_roots_and_trailing_separator(monkeypatch, tmp_path):
    first, second = tmp_path / "a", tmp_path / "b"
    first.mkdir()
    second.mkdir()
    monkeypatch.setenv("EXCEL_MCP_DIRS", f"{first}{os.sep}, {second}")
    assert resolve_allowed_directories() == [
        str(first.resolve()),
        str(second.resolve()),
    ]


def test_traversal_outside_root_is_rejected(monkeypatch, tmp_path):
    root = tmp_path / "root"
    root.mkdir()
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(root))
    allowed, _ = is_path_allowed(str(root / ".." / "escape.xlsx"))
    assert allowed is False


def test_list_documents_finds_files_under_mcp_allowed_directories(
    monkeypatch, tmp_path
):
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    monkeypatch.delenv("DIRECTORY", raising=False)
    workbook = tmp_path / "book.xlsx"
    openpyxl.Workbook().save(workbook)

    from excel_mcp.tools.excel_tools import list_excel_documents

    result = list_excel_documents()
    assert result["status"] == "success"
    assert result["count"] == 1
    assert result["files"][0]["filename"] == "book.xlsx"


def test_read_tool_accepts_path_under_mcp_allowed_directories(monkeypatch, tmp_path):
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(tmp_path))
    monkeypatch.delenv("DIRECTORY", raising=False)
    workbook = tmp_path / "book.xlsx"
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.save(workbook)

    from excel_mcp.tools.content_tools import read_data_from_excel

    result = read_data_from_excel(filename=str(workbook), sheet_name="Sheet")
    assert result["status"] == "success"


def test_path_errors_do_not_leak_host_roots_or_allowed_dirs(monkeypatch, tmp_path):
    from unittest.mock import patch

    import pytest

    from excel_mcp.core._io import workbook_session
    from excel_mcp.utils.paths import resolve_and_check_path, validate_file_constraints

    root = tmp_path / "secret_root"
    root.mkdir()
    monkeypatch.setenv("EXCEL_MCP_DIRS", str(root))

    outside = tmp_path / "outside_dir" / "escape.xlsx"
    allowed, err = is_path_allowed(str(outside))
    assert allowed is False
    assert err is not None
    assert str(root) not in err
    assert str(tmp_path) not in err

    resolved, check_err = resolve_and_check_path(str(outside))
    assert resolved is None
    assert check_err is not None
    assert str(root) not in check_err["message"]
    assert str(tmp_path) not in check_err["message"]

    nested = root / "new_sub" / "book.xlsx"
    with patch("os.makedirs", side_effect=PermissionError(13, "Permission denied")):
        resolved_dir, mkdir_err = resolve_and_check_path(str(nested), create_dirs=True)
    assert resolved_dir is None
    assert mkdir_err is not None
    assert str(root) not in mkdir_err["message"]
    assert str(tmp_path) not in mkdir_err["message"]

    sample = root / "broken.xlsx"
    sample.write_text("x", encoding="utf-8")
    with patch("pathlib.Path.stat", side_effect=OSError(13, "Permission denied")):
        stat_err = validate_file_constraints(sample)
    assert stat_err is not None
    assert "broken.xlsx" in stat_err
    assert str(root) not in stat_err

    missing = root / "missing.xlsx"
    with pytest.raises(FileNotFoundError) as exc_info:
        with workbook_session(missing, mode="read"):
            pass
    assert "missing.xlsx" in str(exc_info.value)
    assert str(root) not in str(exc_info.value)
