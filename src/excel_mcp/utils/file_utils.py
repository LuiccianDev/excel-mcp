"""File utility functions for MCP Excel Office Server."""

from __future__ import annotations

import fnmatch
import os
from pathlib import Path
from typing import Any, Literal, overload

from excel_mcp.config import ConfigurationError
from excel_mcp.models.response_models import PaginatedListResult, PaginationMetadata
from excel_mcp.utils import paths
from excel_mcp.utils.pagination import (
    DEFAULT_LIST_LIMIT,
    MAX_LIST_LIMIT,
    validate_limit,
    validate_offset,
)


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


def _matches_filename_pattern(filename: str, pattern: str | None) -> bool:
    """Return True if filename matches an optional glob or substring pattern (case-insensitive)."""
    if pattern is None:
        return True
    cleaned = pattern.strip()
    if not cleaned:
        return True
    name_lower = filename.lower()
    pat_lower = cleaned.lower()
    if any(ch in pat_lower for ch in ("*", "?", "[")):
        return fnmatch.fnmatch(name_lower, pat_lower)
    return pat_lower in name_lower


@overload
def list_excel_files_in_directory(
    pattern: str | None = None,
    offset: int = 0,
    limit: int | None = None,
    *,
    return_metadata: Literal[False] = False,
) -> list[dict[str, Any]]: ...


@overload
def list_excel_files_in_directory(
    pattern: str | None = None,
    offset: int = 0,
    limit: int | None = None,
    *,
    return_metadata: Literal[True],
) -> PaginatedListResult: ...


def list_excel_files_in_directory(
    pattern: str | None = None,
    offset: int = 0,
    limit: int | None = None,
    *,
    return_metadata: bool = False,
) -> list[dict[str, Any]] | PaginatedListResult:
    """Retrieve metadata for Excel (.xlsx) files in allowed directories with optional filtering and pagination."""
    validated_offset = validate_offset(offset)
    validated_limit: int | None = None
    if limit is not None or return_metadata:
        validated_limit = validate_limit(
            limit, default=DEFAULT_LIST_LIMIT, maximum=MAX_LIST_LIMIT
        )
    try:
        directories = paths.resolve_allowed_directories()
    except Exception as e:
        raise ConfigurationError("Failed to get configured directory.") from e

    existing = [directory for directory in directories if os.path.isdir(directory)]
    if not existing:
        raise FileNotFoundError("Configured directory not found.")

    excel_files: list[dict[str, Any]] = []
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
                            if not _matches_filename_pattern(entry.name, pattern):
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

        sorted_files = sorted(
            excel_files, key=lambda x: (x["filename"].lower(), x["path"].lower())
        )
        total_count = len(sorted_files)
        if validated_limit is not None:
            page = sorted_files[validated_offset : validated_offset + validated_limit]
        else:
            page = sorted_files[validated_offset:]

        if not return_metadata:
            return page

        effective_limit = validated_limit or DEFAULT_LIST_LIMIT
        has_more = (validated_offset + len(page)) < total_count
        next_offset = (validated_offset + len(page)) if has_more else None
        pagination = PaginationMetadata(
            offset=validated_offset,
            limit=effective_limit,
            returned=len(page),
            total=total_count,
            has_more=has_more,
            truncated=has_more,
            next_offset=next_offset,
            next_cursor=None,
        )
        return PaginatedListResult(
            count=len(page),
            total_count=total_count,
            files=page,
            has_more=has_more,
            truncated=has_more,
            next_offset=next_offset,
            pagination=pagination,
        )

    except OSError as e:
        reason = e.strerror or type(e).__name__
        raise OSError(f"Error accessing configured directory: {reason}") from e
