"""Tests for excel_mcp.utils.file_utils module."""

import os
from pathlib import Path
from unittest.mock import patch

import pytest

from excel_mcp.config import ConfigurationError
from excel_mcp.utils.file_utils import (
    _check_file_writeable,
    ensure_xlsx_extension,
    list_excel_files_in_directory,
    resolve_safe_path,
)
from excel_mcp.utils.guards import tool_guard
from excel_mcp.utils.paths import (
    is_path_allowed as _is_path_in_allowed_directories,
    resolve_allowed_directories as _get_allowed_directories,
)


class TestGetAllowedDirectories:
    """Tests for _get_allowed_directories function."""

    def test_get_allowed_directories_from_config(self, tmp_path: Path) -> None:
        """Test getting allowed directories from configuration."""
        with patch("excel_mcp.utils.paths.get_directory", return_value=str(tmp_path)):
            result = _get_allowed_directories()

        assert len(result) >= 1
        assert str(tmp_path.resolve()) in [str(Path(d).resolve()) for d in result]

    def test_get_allowed_directories_fallback_to_env(self, tmp_path: Path) -> None:
        """Test fallback to environment variable when config fails."""
        with patch(
            "excel_mcp.utils.paths.get_directory",
            side_effect=Exception("Config error"),
        ):
            with patch.dict(os.environ, {"DIRECTORY": str(tmp_path)}):
                result = _get_allowed_directories()

        assert str(tmp_path.resolve()) in [str(Path(d).resolve()) for d in result]


class TestIsPathInAllowedDirectories:
    """Tests for _is_path_in_allowed_directories function."""

    def test_path_in_allowed_directory(self, tmp_path: Path) -> None:
        """Test path within allowed directory."""
        test_file = tmp_path / "test.xlsx"

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(tmp_path)],
        ):
            is_allowed, error = _is_path_in_allowed_directories(str(test_file))

        assert is_allowed is True
        assert error is None

    def test_path_outside_allowed_directory(self, tmp_path: Path) -> None:
        """Test path outside allowed directory."""
        allowed_path = tmp_path / "allowed"
        outside_path = tmp_path / "outside" / "test.xlsx"

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(allowed_path)],
        ):
            is_allowed, error = _is_path_in_allowed_directories(str(outside_path))

        assert is_allowed is False
        assert error is not None
        assert "not in allowed directories" in error

    def test_path_with_symlink(self, tmp_path: Path) -> None:
        """Test path resolution with symlinks."""
        real_dir = tmp_path / "real"
        real_dir.mkdir()
        link_dir = tmp_path / "link"
        try:
            link_dir.symlink_to(real_dir)
        except (OSError, NotImplementedError):
            pytest.skip("Symlinks not supported on this platform")

        test_file = link_dir / "test.xlsx"

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(real_dir)],
        ):
            is_allowed, _ = _is_path_in_allowed_directories(str(test_file))

        # Should resolve symlink and check
        assert is_allowed is True


class TestCheckFileWriteable:
    """Tests for _check_file_writeable function."""

    def test_check_writeable_new_file_in_allowed_dir(self, tmp_path: Path) -> None:
        """Test checking write permission for new file."""
        test_file = tmp_path / "new_file.xlsx"

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(tmp_path)],
        ):
            is_writable, error = _check_file_writeable(str(test_file))

        assert is_writable is True
        assert error == ""

    def test_check_writeable_existing_file(self, tmp_path: Path) -> None:
        """Test checking write permission for existing file."""
        test_file = tmp_path / "existing.xlsx"
        test_file.write_text("test")

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(tmp_path)],
        ):
            is_writable, error = _check_file_writeable(str(test_file))

        assert is_writable is True

    def test_check_writeable_directory_not_writeable(self, tmp_path: Path) -> None:
        """Test checking write permission when directory is not writeable."""
        test_file = tmp_path / "subdir" / "test.xlsx"

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(tmp_path)],
        ):
            is_writable, error = _check_file_writeable(str(test_file))

        # Directory doesn't exist
        assert is_writable is False
        assert "Directory does not exist" in error

    def test_check_writeable_outside_allowed(self, tmp_path: Path) -> None:
        """Test checking write permission outside allowed directories."""
        allowed_dir = tmp_path / "allowed"
        test_file = tmp_path / "test.xlsx"

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(allowed_dir)],
        ):
            is_writable, error = _check_file_writeable(str(test_file))

        assert is_writable is False
        assert "not in allowed directories" in error


class TestResolveSafePath:
    """Tests for resolve_safe_path function."""

    def test_resolve_relative_path(self, tmp_path: Path) -> None:
        """Test resolving relative path."""
        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(tmp_path)],
        ):
            result = resolve_safe_path("test.xlsx")

        assert result == tmp_path / "test.xlsx"

    def test_resolve_absolute_path_in_allowed(self, tmp_path: Path) -> None:
        """Test resolving absolute path within allowed directory."""
        test_file = tmp_path / "test.xlsx"

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(tmp_path)],
        ):
            result = resolve_safe_path(test_file)

        assert result == test_file

    def test_resolve_absolute_path_outside_allowed_is_rejected(
        self, tmp_path: Path
    ) -> None:
        """Reject absolute paths outside the allowed directory."""
        allowed_dir = tmp_path / "allowed"
        outside_file = tmp_path / "outside" / "test.xlsx"

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(allowed_dir)],
        ):
            with pytest.raises(PermissionError, match="not in allowed directories"):
                resolve_safe_path(outside_file)

    def test_resolve_relative_traversal_is_rejected(self, tmp_path: Path) -> None:
        """Reject relative paths that escape the allowed directory."""
        allowed_dir = tmp_path / "allowed"
        allowed_dir.mkdir()

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(allowed_dir)],
        ):
            with pytest.raises(PermissionError, match="not in allowed directories"):
                resolve_safe_path("../escape.xlsx")

    def test_resolve_no_allowed_directories(self) -> None:
        """Test resolving when no allowed directories available."""
        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories", return_value=[]
        ):
            with pytest.raises(PermissionError) as exc_info:
                resolve_safe_path("test.xlsx")

            assert "No allowed directories" in str(exc_info.value)


class TestEnsureXlsxExtension:
    """Tests for ensure_xlsx_extension function."""

    def test_filename_with_extension(self) -> None:
        """Test filename that already has extension."""
        result = ensure_xlsx_extension("test.xlsx")
        assert result == "test.xlsx"

    def test_filename_without_extension(self) -> None:
        """Test filename without extension."""
        result = ensure_xlsx_extension("test")
        assert result == "test.xlsx"

    def test_filename_with_other_extension(self) -> None:
        """Test filename with different extension."""
        result = ensure_xlsx_extension("test.docx")
        assert result == "test.docx.xlsx"


class TestListExcelFilesInDirectory:
    """Tests for list_excel_files_in_directory function."""

    def test_list_excel_files(self, tmp_path: Path) -> None:
        """Test listing Excel files."""
        # Create some files
        (tmp_path / "file1.xlsx").write_text("content")
        (tmp_path / "file2.xlsx").write_text("content")
        (tmp_path / "other.txt").write_text("content")

        with patch("excel_mcp.utils.paths.get_directory", return_value=str(tmp_path)):
            result = list_excel_files_in_directory()

        assert len(result) == 2
        filenames = [f["filename"] for f in result]
        assert "file1.xlsx" in filenames
        assert "file2.xlsx" in filenames

    def test_list_excel_files_with_metadata(self, tmp_path: Path) -> None:
        """Test listing includes file metadata without leaking host paths."""
        test_file = tmp_path / "test.xlsx"
        test_file.write_text("content")

        with patch("excel_mcp.utils.paths.get_directory", return_value=str(tmp_path)):
            result = list_excel_files_in_directory()

        assert len(result) == 1
        file_info = result[0]
        assert file_info["filename"] == "test.xlsx"
        assert "size_kb" in file_info
        assert "modified" in file_info
        assert file_info["path"] == "test.xlsx"
        assert str(tmp_path) not in file_info["path"]

    def test_list_excel_files_multi_root_distinguishes_duplicate_names(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """Same filename in two EXCEL_MCP_DIRS roots stays distinguishable without host prefixes."""
        dir_a = tmp_path / "team_a"
        dir_b = tmp_path / "team_b"
        dir_a.mkdir()
        dir_b.mkdir()
        (dir_a / "shared.xlsx").write_text("a")
        (dir_b / "shared.xlsx").write_text("b")

        monkeypatch.setenv("EXCEL_MCP_DIRS", f"{dir_a}, {dir_b}")
        result = list_excel_files_in_directory()

        assert len(result) == 2
        assert [item["filename"] for item in result] == ["shared.xlsx", "shared.xlsx"]
        paths_returned = [item["path"] for item in result]
        assert paths_returned == ["team_a/shared.xlsx", "team_b/shared.xlsx"]
        assert all(str(tmp_path) not in p for p in paths_returned)

    def test_list_excel_files_multi_root_same_basename_roots(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """Two roots with identical basenames still produce distinct relative paths."""
        dir_a = tmp_path / "first" / "data"
        dir_b = tmp_path / "second" / "data"
        dir_a.mkdir(parents=True)
        dir_b.mkdir(parents=True)
        (dir_a / "report.xlsx").write_text("a")
        (dir_b / "report.xlsx").write_text("b")

        monkeypatch.setenv("EXCEL_MCP_DIRS", f"{dir_a}, {dir_b}")
        result = list_excel_files_in_directory()

        assert len(result) == 2
        paths_returned = [item["path"] for item in result]
        assert len(set(paths_returned)) == 2
        assert all(str(tmp_path) not in p for p in paths_returned)

    def test_list_excel_files_empty_directory(self, tmp_path: Path) -> None:
        """Test listing in empty directory."""
        with patch("excel_mcp.utils.paths.get_directory", return_value=str(tmp_path)):
            result = list_excel_files_in_directory()

        assert result == []

    def test_list_excel_files_directory_not_found(self, tmp_path: Path) -> None:
        """Test listing when directory doesn't exist omits host paths."""
        nonexistent = tmp_path / "nonexistent"

        with patch(
            "excel_mcp.utils.paths.get_directory", return_value=str(nonexistent)
        ):
            with pytest.raises((FileNotFoundError, OSError)) as exc_info:
                list_excel_files_in_directory()

            assert "not found" in str(exc_info.value).lower()
            assert str(tmp_path) not in str(exc_info.value)

    def test_list_excel_files_oserror_omits_host_paths(self, tmp_path: Path) -> None:
        """Test listing OSError omits host directory paths."""
        with patch("excel_mcp.utils.paths.get_directory", return_value=str(tmp_path)):
            with patch(
                "os.scandir",
                side_effect=PermissionError(13, "Permission denied", str(tmp_path)),
            ):
                with pytest.raises(OSError) as exc_info:
                    list_excel_files_in_directory()

        assert str(tmp_path) not in str(exc_info.value)

    def test_list_excel_files_config_error(self) -> None:
        """Test listing when configuration fails."""
        with patch(
            "excel_mcp.utils.paths.get_directory",
            side_effect=Exception("Config error"),
        ):
            with pytest.raises(ConfigurationError):
                list_excel_files_in_directory()


class TestValidateFileAccess:
    """Tests for tool_guard path validation decorator."""

    def test_validate_sync_function_success(self, tmp_path: Path) -> None:
        """Test decorator on sync function with valid access."""
        test_file = tmp_path / "test.xlsx"

        @tool_guard(path_param="filename")
        def test_func(filename: str) -> dict:
            return {"status": "success", "filename": filename}

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(tmp_path)],
        ):
            result = test_func(str(test_file))

        assert result["status"] == "success"

    def test_validate_async_function_success(self, tmp_path: Path) -> None:
        """Test decorator on async function with valid access."""
        test_file = tmp_path / "test.xlsx"

        @tool_guard(path_param="filename")
        async def test_async_func(filename: str) -> dict:
            return {"status": "success", "filename": filename}

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(tmp_path)],
        ):
            import asyncio

            result = asyncio.run(test_async_func(str(test_file)))

        assert result["status"] == "success"

    def test_validate_access_denied(self, tmp_path: Path) -> None:
        """Test decorator when access is denied."""
        allowed_dir = tmp_path / "allowed"
        test_file = tmp_path / "outside" / "test.xlsx"

        @tool_guard(path_param="filename")
        def test_func(filename: str) -> dict:
            return {"status": "success"}

        with patch(
            "excel_mcp.utils.paths.resolve_allowed_directories",
            return_value=[str(allowed_dir)],
        ):
            result = test_func(str(test_file))

        assert result["status"] == "error"
        assert "Access denied" in result["message"]

    def test_validate_missing_param(self) -> None:
        """Test decorator when parameter is missing."""

        @tool_guard(path_param="filename")
        def test_func(other_param: str) -> dict:
            return {"status": "success"}

        result = test_func("value")

        assert result["status"] == "error"
        assert "parameter not found" in result["message"]
