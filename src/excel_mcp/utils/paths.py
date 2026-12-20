"""Single source of truth for filesystem sandboxing.

Every tool that reads or writes a workbook resolves its permitted roots here,
so the documented ``EXCEL_MCP_DIRS`` variable can never be honoured by
one module and ignored by another.
"""

from __future__ import annotations

import logging
import os
import re
import stat
from pathlib import Path
from typing import Any

from excel_mcp.config import (
    DEFAULT_MAX_FILE_SIZE as DEFAULT_MAX_FILE_SIZE,
    ConfigurationError,
    get_config,
    get_directory,
)

logger = logging.getLogger(__name__)

_WINDOWS_RESERVED_NAMES = frozenset(
    {"CON", "PRN", "AUX", "NUL"}
    | {f"COM{i}" for i in range(1, 10)}
    | {f"LPT{i}" for i in range(1, 10)}
)
_DRIVE_PREFIX_RE = re.compile(r"^[A-Za-z]:")
_WINDOWS_ABS_DRIVE_RE = re.compile(r"^[A-Za-z]:[\\/]")
_UNEXPANDED_PLACEHOLDER_RE = re.compile(r"\$\{[^}]+\}")


def _is_drive_relative_path(raw: str) -> bool:
    """Return True if raw starts with a Windows drive prefix without a root separator."""
    stripped = raw.lstrip()
    return bool(_DRIVE_PREFIX_RE.match(stripped)) and not bool(
        _WINDOWS_ABS_DRIVE_RE.match(stripped)
    )


def _parse_dir_entries(value: str, *, env_var: str | None = None) -> list[str]:
    items: list[str] = []
    skipped_placeholders = 0
    for item in value.split(","):
        stripped = item.strip()
        if not stripped:
            continue
        if _UNEXPANDED_PLACEHOLDER_RE.search(stripped):
            skipped_placeholders += 1
            logger.warning(
                "Ignoring unexpanded directory placeholder in %s.",
                env_var or "directory configuration",
            )
            continue
        items.append(stripped)
    if env_var is not None and not items:
        if skipped_placeholders > 0:
            raise ConfigurationError(
                f"{env_var} is set but contains only unexpanded placeholder entries."
            )
        raise ConfigurationError(
            f"{env_var} is set but contains no valid directory paths."
        )
    return items


def resolve_allowed_directories() -> list[str]:
    """Return the resolved, de-duplicated list of allowed directories.

    Precedence is ``EXCEL_MCP_DIRS``, then the legacy ``DIRECTORY``
    variable, then the configured local default directory when neither
    environment variable is set. If ``EXCEL_MCP_DIRS`` or ``DIRECTORY``
    is defined in the environment with only empty entries or unexpanded
    placeholders, this function fails closed with ``ConfigurationError``.
    """
    if "EXCEL_MCP_DIRS" in os.environ:
        candidates = _parse_dir_entries(
            os.environ["EXCEL_MCP_DIRS"], env_var="EXCEL_MCP_DIRS"
        )
    elif "DIRECTORY" in os.environ:
        candidates = _parse_dir_entries(os.environ["DIRECTORY"], env_var="DIRECTORY")
    else:
        candidates = [get_directory()]

    resolved: list[str] = []
    for candidate in candidates:
        path = str(Path(candidate).resolve())
        if path not in resolved:
            resolved.append(path)
    return resolved


def resolve_max_file_size() -> int:
    """Resolve effective max file size in bytes from env vars or FileConfig."""
    for env_name in ("EXCEL_MCP_MAX_FILE_SIZE", "MAX_FILE_SIZE"):
        if env_name in os.environ:
            raw = os.environ[env_name].strip()
            if not raw or _UNEXPANDED_PLACEHOLDER_RE.search(raw):
                raise ConfigurationError(
                    f"{env_name} is set but contains an empty or unexpanded value."
                )
            try:
                parsed = int(raw)
            except ValueError as exc:
                raise ConfigurationError(
                    f"{env_name} must be a positive integer."
                ) from exc
            if parsed <= 0:
                raise ConfigurationError(f"{env_name} must be greater than 0.")
            return parsed
    return get_config().max_file_size


def validate_path_safety(path: str | Path) -> str | None:
    """Return an error message if ``path`` contains OS-level path hazards, else None."""
    raw = str(path)
    if not raw.strip():
        return "Path cannot be empty."
    if "\x00" in raw:
        return "Path contains null byte."
    normalized_prefix = raw.lstrip()
    if (
        len(normalized_prefix) >= 2
        and normalized_prefix[0] in "\\/"
        and normalized_prefix[1] in "\\/"
    ):
        return "UNC network paths are not permitted."

    if _is_drive_relative_path(raw):
        return (
            "Drive-relative Windows paths are not permitted "
            f"(a root separator is required after the drive letter): '{path}'"
        )

    remainder = _WINDOWS_ABS_DRIVE_RE.sub("", raw, count=1)
    if ":" in remainder:
        return "Alternate data streams or invalid ':' in path are not permitted."

    for part in Path(raw).parts:
        stem = part.split(".", 1)[0].rstrip(". ").upper()
        if stem in _WINDOWS_RESERVED_NAMES:
            return f"Reserved Windows device name '{part}' is not permitted."
    return None


def validate_file_constraints(
    target: Path, max_file_size: int | None = None
) -> str | None:
    """Enforce allowed .xlsx extension, regular file type, and maximum size."""
    if target.suffix.lower() != ".xlsx":
        return f"Disallowed file extension '{target.suffix}': only '.xlsx' files are permitted."
    try:
        effective_limit = (
            resolve_max_file_size() if max_file_size is None else max_file_size
        )
    except ConfigurationError as exc:
        return str(exc)
    if effective_limit <= 0:
        return "Configured maximum file size must be greater than 0."
    try:
        st = os.lstat(target)
    except FileNotFoundError:
        return None
    except OSError as exc:
        reason = exc.strerror or type(exc).__name__
        return f"Cannot stat file '{target.name}': {reason}"

    if stat.S_ISDIR(st.st_mode):
        return f"Path '{target.name}' is a directory."
    if stat.S_ISLNK(st.st_mode):
        return f"Symbolic links are not permitted: '{target.name}'."
    if not stat.S_ISREG(st.st_mode):
        return f"Path '{target.name}' is not a regular file."

    size = st.st_size
    if size > effective_limit:
        return (
            f"File '{target.name}' ({size} bytes) exceeds maximum allowed size "
            f"({effective_limit} bytes)."
        )
    return None


def find_containing_allowed_root(target: Path) -> Path | None:
    """Return the most specific allowed root directory containing ``target``, or None."""
    matches: list[Path] = []
    for root_str in resolve_allowed_directories():
        root_path = Path(root_str)
        if target == root_path or target.is_relative_to(root_path):
            matches.append(root_path)
    if not matches:
        return None
    return max(matches, key=lambda p: len(p.parts))


def resolve_target_path(path: str | Path) -> Path:
    """Resolve an input path, anchoring relative paths to the primary allowed root."""
    raw = str(path)
    if _is_drive_relative_path(raw):
        raise ValueError(
            "Drive-relative Windows paths are not permitted "
            f"(a root separator is required after the drive letter): '{path}'"
        )
    candidate = Path(path)
    if candidate.is_absolute():
        return candidate.resolve()
    allowed = resolve_allowed_directories()
    return (Path(allowed[0]) / candidate).resolve()


def is_path_allowed(path: str | Path) -> tuple[bool, str | None]:
    """Return whether ``path`` is hazard-free and inside an allowed root."""
    hazard_error = validate_path_safety(path)
    if hazard_error:
        return False, hazard_error

    try:
        target = resolve_target_path(path)
        allowed = resolve_allowed_directories()
    except (ConfigurationError, ValueError) as exc:
        return False, str(exc)

    for root in allowed:
        root_path = Path(root)
        if target == root_path or target.is_relative_to(root_path):
            return True, None
    return False, "Path is not in allowed directories."


def normalize_xlsx_candidate(path: str | Path) -> str:
    """Append .xlsx when path has no suffix and is not blank or a hidden dotfile."""
    raw = str(path)
    if not raw.strip():
        return raw
    candidate = Path(raw)
    if not candidate.suffix and not candidate.name.startswith("."):
        return f"{raw}.xlsx"
    return raw


def validate_and_resolve_path(
    path: str | Path,
    *,
    auto_extension: bool = False,
) -> tuple[Path | None, str | None]:
    """Validate sandbox access and file constraints, returning (resolved_path, error_msg)."""
    raw_str = normalize_xlsx_candidate(path) if auto_extension else str(path)
    is_allowed, dir_error = is_path_allowed(raw_str)
    if not is_allowed:
        return None, dir_error
    resolved = resolve_target_path(raw_str)
    constraint_error = validate_file_constraints(resolved)
    if constraint_error:
        return None, constraint_error
    return resolved, None


def resolve_and_check_path(
    filename: str | Path | None,
    file_path: str | Path | None = None,
    *,
    auto_extension: bool = False,
    create_dirs: bool = False,
) -> tuple[str | None, dict[str, Any] | None]:
    """Resolve target path and enforce allowed directory and file-type security."""
    if (
        filename is not None
        and file_path is not None
        and str(filename) != str(file_path)
    ):
        return None, {
            "status": "error",
            "message": "Conflicting 'filename' and 'file_path' values provided.",
        }
    target = filename if filename is not None else file_path
    if not isinstance(target, str | Path) or not str(target).strip():
        return None, {
            "status": "error",
            "message": "Missing required parameter 'filename' (or 'file_path').",
        }

    resolved_path, error_msg = validate_and_resolve_path(
        target, auto_extension=auto_extension
    )
    if error_msg or resolved_path is None:
        return None, {
            "status": "error",
            "message": f"Access denied: {error_msg}",
        }

    resolved_target = str(resolved_path)
    if create_dirs:
        directory = os.path.dirname(resolved_target)
        if directory and not os.path.exists(directory):
            try:
                os.makedirs(directory, exist_ok=True)
            except OSError as exc:
                reason = exc.strerror or type(exc).__name__
                return None, {
                    "status": "error",
                    "message": f"Cannot create target directory: {reason}",
                }

    return resolved_target, None
