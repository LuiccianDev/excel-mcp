"""Descriptor-anchored, symlink-safe filesystem I/O primitives for sandboxed access."""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import contextmanager
from contextvars import ContextVar
import errno
import os
from pathlib import Path
import stat
import sys
from typing import BinaryIO

from excel_mcp.utils import paths

_GUARD_CREATE_DIRS: ContextVar[bool | None] = ContextVar(
    "excel_mcp_guard_create_dirs", default=None
)
_GUARD_ALLOWED_ROOT: ContextVar[Path | None] = ContextVar(
    "excel_mcp_guard_allowed_root", default=None
)

_O_NOFOLLOW: int = getattr(os, "O_NOFOLLOW", 0)
_O_DIRECTORY: int = getattr(os, "O_DIRECTORY", 0)
_O_NONBLOCK: int = getattr(os, "O_NONBLOCK", 0)
_O_CLOEXEC: int = getattr(os, "O_CLOEXEC", 0)

_SUPPORTS_DIR_FD: bool = (
    os.open in os.supports_dir_fd
    and os.stat in os.supports_dir_fd
    and os.rename in os.supports_dir_fd
    and os.unlink in os.supports_dir_fd
    and os.mkdir in os.supports_dir_fd
    and hasattr(os, "O_NOFOLLOW")
)


def get_guard_create_dirs() -> bool | None:
    """Return the active ``create_dirs`` flag propagated by ``tool_guard``, if any."""
    return _GUARD_CREATE_DIRS.get()


def get_guard_allowed_root() -> Path | None:
    """Return the active sandbox root propagated by ``tool_guard``, if any."""
    return _GUARD_ALLOWED_ROOT.get()


@contextmanager
def guard_io_context(*, allowed_root: Path | None, create_dirs: bool) -> Iterator[None]:
    """Propagate ``tool_guard`` sandbox root and ``create_dirs`` to core I/O."""
    root_token = _GUARD_ALLOWED_ROOT.set(allowed_root)
    dirs_token = _GUARD_CREATE_DIRS.set(create_dirs)
    try:
        yield
    finally:
        _GUARD_CREATE_DIRS.reset(dirs_token)
        _GUARD_ALLOWED_ROOT.reset(root_token)


def _resolve_anchor_and_parts(
    target_path: str | Path,
) -> tuple[Path, tuple[str, ...]]:
    """Split ``target_path`` into an anchor root and lexical relative components.

    This intentionally avoids calling ``Path.resolve()`` on ``target_path`` so
    any component replaced with a symbolic link is detected during component-by-
    component traversal rather than silently followed.
    """
    raw = Path(target_path)
    if ".." in raw.parts:
        raise PermissionError(
            f"Access denied: Path traversal segment '..' not permitted: '{target_path}'"
        )

    if not raw.is_absolute():
        raw = Path(os.path.abspath(raw))

    guard_root = get_guard_allowed_root()
    if guard_root is not None:
        if not raw.is_relative_to(guard_root) or raw == guard_root:
            raise PermissionError(
                f"Access denied: Path '{raw}' is outside allowed root '{guard_root}'."
            )
        return guard_root, raw.relative_to(guard_root).parts

    matched_root = paths.find_containing_allowed_root(raw)
    if matched_root is not None:
        if raw == matched_root:
            raise PermissionError(
                f"Access denied: Path '{raw}' points to sandbox root directory."
            )
        return matched_root, raw.relative_to(matched_root).parts

    # Handle OS-level root aliases (e.g. macOS /var -> /private/var or Windows 8.3 short names)
    # without resolving any components inside the sandbox root itself.
    raw_entries: list[str] = []
    for env_name in ("EXCEL_MCP_DIRS", "DIRECTORY"):
        val = os.environ.get(env_name, "")
        if val.strip():
            raw_entries.extend(item.strip() for item in val.split(",") if item.strip())
    if not raw_entries:
        try:
            raw_entries.append(paths.get_directory())
        except Exception:
            pass
    for entry in sorted(raw_entries, key=len, reverse=True):
        entry_path = Path(entry)
        if not entry_path.is_absolute():
            entry_path = Path(os.path.abspath(entry_path))
        if raw == entry_path:
            raise PermissionError(
                f"Access denied: Path '{raw}' points to sandbox root directory."
            )
        if raw.is_relative_to(entry_path):
            resolved_root = entry_path.resolve()
            return resolved_root, raw.relative_to(entry_path).parts

    anchor = Path(raw.anchor)
    if raw == anchor:
        raise PermissionError(
            f"Access denied: Target path '{target_path}' has no file name."
        )
    rel_parts = raw.relative_to(anchor).parts
    # On macOS, /var, /tmp, and /etc are immutable OS symlinks to /private/*.
    # Re-anchor directly at /private/<name> so O_NOFOLLOW still guards every path component beneath it.
    if sys.platform == "darwin" and rel_parts and rel_parts[0] in ("var", "tmp", "etc"):
        os_real = Path("/private", rel_parts[0])
        if os_real.is_dir() and Path("/", rel_parts[0]).resolve() == os_real:
            return os_real, rel_parts[1:]
    return anchor, rel_parts


def _open_dir_component_posix(
    parent_fd: int,
    part: str,
    *,
    step_flags: int,
    create_dirs: bool,
    target_path: str | Path,
) -> int:
    try:
        try:
            return os.open(part, step_flags, dir_fd=parent_fd)
        except FileNotFoundError:
            if not create_dirs:
                raise
            try:
                os.mkdir(part, mode=0o755, dir_fd=parent_fd)
            except FileExistsError:
                pass
            return os.open(part, step_flags, dir_fd=parent_fd)
    except OSError as exc:
        if exc.errno in (errno.ELOOP, errno.ENOTDIR):
            raise PermissionError(
                f"Access denied: Symbolic link or non-directory component '{part}' "
                f"in path '{target_path}'."
            ) from exc
        raise


def _walk_parent_windows(
    anchor_root: Path,
    dir_parts: tuple[str, ...],
    *,
    create_dirs: bool,
    target_path: str | Path,
) -> Path:
    current = anchor_root
    for part in dir_parts:
        current = current / part
        try:
            st = os.lstat(current)
        except FileNotFoundError:
            if not create_dirs:
                raise FileNotFoundError(
                    f"Parent directory not found: '{current}'"
                ) from None
            current.mkdir(exist_ok=True)
            st = os.lstat(current)
        if stat.S_ISLNK(st.st_mode) or not stat.S_ISDIR(st.st_mode):
            raise PermissionError(
                f"Access denied: Symbolic link or non-directory component '{part}' "
                f"in path '{target_path}'."
            )

    if anchor_root != Path(anchor_root.anchor):
        resolved_anchor = anchor_root.resolve()
        resolved_parent = current.resolve()
        if resolved_parent != resolved_anchor and not resolved_parent.is_relative_to(
            resolved_anchor
        ):
            raise PermissionError(
                f"Access denied: Directory '{current}' escapes sandbox root '{anchor_root}'."
            )
    return current


@contextmanager
def open_parent_dir_fd(
    target_path: str | Path, *, create_dirs: bool = False
) -> Iterator[tuple[int | None, str, Path]]:
    """Open the parent directory of ``target_path`` anchored to its sandbox root.

    Yields ``(dir_fd, filename, normalized_path)``. On POSIX systems supporting
    ``dir_fd`` and ``O_NOFOLLOW``, ``dir_fd`` is an open directory descriptor
    deterministically closed on exit. On platforms without ``dir_fd`` support
    (such as Windows), ``dir_fd`` is ``None`` after ``os.lstat`` and sandbox
    revalidation checks succeed.
    """
    anchor_root, rel_parts = _resolve_anchor_and_parts(target_path)
    if not rel_parts:
        raise PermissionError(
            f"Access denied: Target path '{target_path}' has no file name."
        )

    dir_parts = rel_parts[:-1]
    filename = rel_parts[-1]
    normalized_path = anchor_root.joinpath(*rel_parts)

    if not _SUPPORTS_DIR_FD:
        _walk_parent_windows(
            anchor_root, dir_parts, create_dirs=create_dirs, target_path=target_path
        )
        yield None, filename, normalized_path
        return

    base_flags = os.O_RDONLY | _O_DIRECTORY | _O_CLOEXEC
    step_flags = base_flags | _O_NOFOLLOW
    current_fd: int | None = None
    try:
        current_fd = os.open(anchor_root, base_flags)
        for part in dir_parts:
            next_fd = _open_dir_component_posix(
                current_fd,
                part,
                step_flags=step_flags,
                create_dirs=create_dirs,
                target_path=target_path,
            )
            os.close(current_fd)
            current_fd = next_fd
        yield current_fd, filename, normalized_path
    finally:
        if current_fd is not None:
            os.close(current_fd)


def ensure_regular_or_missing(
    dir_fd: int | None, filename: str, normalized_path: Path
) -> None:
    """Reject existing destinations that are symlinks or non-regular files."""
    try:
        if dir_fd is not None:
            st = os.stat(filename, dir_fd=dir_fd, follow_symlinks=False)
        else:
            st = os.lstat(normalized_path)
    except FileNotFoundError:
        return

    if stat.S_ISLNK(st.st_mode):
        raise PermissionError(
            f"Access denied: Refusing to overwrite symbolic link: '{normalized_path}'."
        )
    if not stat.S_ISREG(st.st_mode):
        raise PermissionError(
            f"Access denied: Refusing to overwrite non-regular file: '{normalized_path}'."
        )


@contextmanager
def open_regular_file_for_read(
    target_path: str | Path,
) -> Iterator[tuple[BinaryIO, os.stat_result, Path]]:
    """Open a regular file once without following symlinks or blocking on FIFOs.

    Yields ``(stream, stat_result, normalized_path)`` and always closes the
    underlying file descriptor deterministically.
    """
    with open_parent_dir_fd(target_path, create_dirs=False) as (
        dir_fd,
        filename,
        normalized_path,
    ):
        if dir_fd is not None:
            read_flags = os.O_RDONLY | _O_NOFOLLOW | _O_NONBLOCK | _O_CLOEXEC
            try:
                fd = os.open(filename, read_flags, dir_fd=dir_fd)
            except FileNotFoundError:
                raise FileNotFoundError(
                    f"Workbook not found: {normalized_path.name}"
                ) from None
            except OSError as exc:
                if exc.errno == errno.ELOOP:
                    raise PermissionError(
                        f"Access denied: Symbolic link not permitted: '{normalized_path}'."
                    ) from exc
                if exc.errno == errno.ENXIO:
                    raise PermissionError(
                        f"Access denied: Non-regular file not permitted: '{normalized_path}'."
                    ) from exc
                raise

            stream: BinaryIO | None = None
            try:
                st = os.fstat(fd)
                if not stat.S_ISREG(st.st_mode):
                    raise PermissionError(
                        f"Access denied: Path '{normalized_path}' is not a regular file."
                    )
                stream = os.fdopen(fd, "rb")
                fd = -1
                yield stream, st, normalized_path
            finally:
                if stream is not None:
                    stream.close()
                elif fd >= 0:
                    os.close(fd)
            return

        # Windows / non-dir_fd fallback: validate via lstat then fstat on open handle
        try:
            lst = os.lstat(normalized_path)
        except FileNotFoundError:
            raise FileNotFoundError(
                f"Workbook not found: {normalized_path.name}"
            ) from None
        if stat.S_ISLNK(lst.st_mode):
            raise PermissionError(
                f"Access denied: Symbolic link not permitted: '{normalized_path}'."
            )
        if not stat.S_ISREG(lst.st_mode):
            raise PermissionError(
                f"Access denied: Path '{normalized_path}' is not a regular file."
            )

        with open(normalized_path, "rb") as win_stream:
            st = os.fstat(win_stream.fileno())
            if not stat.S_ISREG(st.st_mode):
                raise PermissionError(
                    f"Access denied: Path '{normalized_path}' is not a regular file."
                )
            yield win_stream, st, normalized_path
