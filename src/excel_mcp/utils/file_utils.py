"""File utility functions for MCP Excel Office Server."""

from __future__ import annotations

import os
from pathlib import Path

from excel_mcp.config import ConfigurationError
from excel_mcp.utils import paths


def resolve_safe_path(filename: str | Path) -> Path:
    """Resolve file path to an allowed directory.

    Raises:
        PermissionError: If no allowed directories are available or path escapes sandbox.
    """
    allowed_dirs = paths.resolve_allowed_directories()
    if not allowed_dirs:
        raise PermissionError("No allowed directories available for file operations")

    allowed, error = paths.is_path_allowed(filename)
    if not allowed:
        raise PermissionError(error or "Path is not in allowed directories.")
    return paths.resolve_target_path(filename)


def _check_file_writeable(filename: str) -> tuple[bool, str | None]:
    """Check if a file can be written to, including directory permissions."""
    try:
        is_allowed, error = paths.is_path_allowed(filename)
        if not is_allowed:
            return False, error

        resolved_path = paths.resolve_target_path(filename)
        parent_dir = resolved_path.parent
        display_name = resolved_path.name or "target"

        if resolved_path.exists():
            if resolved_path.is_dir():
                return False, f"Path is a directory: {display_name}"
            if not os.access(resolved_path, os.W_OK):
                return False, f"Permission denied: {display_name}"
        else:
            if not parent_dir.exists():
                return False, "Directory does not exist."
            if not os.access(parent_dir, os.W_OK):
                return False, "Directory not writeable."

        return True, ""

    except Exception as e:
        return False, f"Error checking file write permissions: {type(e).__name__}"


def ensure_xlsx_extension(filename: str) -> str:
    """Ensure filename has .xlsx extension."""
    if not filename.lower().endswith(".xlsx"):
        return filename + ".xlsx"
    return filename


def _build_root_labels(directories: list[str]) -> list[str]:
    """Build non-host-leaking relative root labels for multi-directory listings."""
    base_names = [Path(directory).name or "root" for directory in directories]
    counts: dict[str, int] = {}
    for name in base_names:
        counts[name] = counts.get(name, 0) + 1
    labels: list[str] = []
    seen_counts: dict[str, int] = {}
    for name in base_names:
        if counts[name] == 1:
            labels.append(name)
        else:
            seen_counts[name] = seen_counts.get(name, 0) + 1
            labels.append(f"{name}_{seen_counts[name]}")
    return labels


def list_excel_files_in_directory() -> list[dict]:
    """Retrieve metadata for all Excel (.xlsx) files in allowed directories."""
    try:
        directories = paths.resolve_allowed_directories()
    except Exception as e:
        raise ConfigurationError("Failed to get configured directory.") from e

    existing = [directory for directory in directories if os.path.isdir(directory)]
    if not existing:
        raise FileNotFoundError("Configured directory not found.")

    excel_files: list[dict] = []
    seen: set[str] = set()
    multi_root = len(existing) > 1
    root_labels = _build_root_labels(existing) if multi_root else []

    try:
        for idx, directory in enumerate(existing):
            root_path = Path(directory)
            with os.scandir(directory) as entries:
                for entry in entries:
                    try:
                        if entry.is_symlink():
                            continue
                        if entry.is_file(
                            follow_symlinks=False
                        ) and entry.name.lower().endswith(".xlsx"):
                            dedup_key = os.path.realpath(entry.path)
                            if dedup_key in seen:
                                continue
                            seen.add(dedup_key)
                            stat = entry.stat(follow_symlinks=False)
                            try:
                                rel_path = (
                                    Path(entry.path).relative_to(root_path).as_posix()
                                )
                            except ValueError:
                                rel_path = entry.name
                            display_path = (
                                f"{root_labels[idx]}/{rel_path}"
                                if multi_root
                                else rel_path
                            )
                            excel_files.append(
                                {
                                    "filename": entry.name,
                                    "size_bytes": stat.st_size,
                                    "size_kb": round(stat.st_size / 1024, 2),
                                    "modified": stat.st_mtime,
                                    "path": display_path,
                                }
                            )
                    except (OSError, PermissionError):
                        continue

        return sorted(
            excel_files, key=lambda x: (x["filename"].lower(), x["path"].lower())
        )

    except OSError as e:
        reason = e.strerror or type(e).__name__
        raise OSError(f"Error accessing configured directory: {reason}") from e
