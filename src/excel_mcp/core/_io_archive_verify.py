"""Post-save OOXML archive integrity verification in O(64 KiB) streaming chunks."""

from __future__ import annotations

from collections import OrderedDict
from collections.abc import Callable
from pathlib import Path
import threading
import xml.parsers.expat
import xml.sax
import zipfile
from typing import BinaryIO, Final

import defusedxml.expatreader
from defusedxml.common import DefusedXmlException

from excel_mcp.exceptions import ValidationError

_ZIP_READ_CHUNK_SIZE: Final[int] = 64 * 1024
_VALIDATION_CACHE_MAX_ENTRIES: Final[int] = 128
_ArchiveStatKey = tuple[str, int, int, int]
_ValidationCacheMode = str
_CacheEntryKey = tuple[str, int, int, int, _ValidationCacheMode]
_validation_cache_lock = threading.Lock()
_validation_cache: OrderedDict[_CacheEntryKey, None] = OrderedDict()
_invalidator_hooks: list[Callable[[Path], None]] = []


def register_cache_invalidator(hook: Callable[[Path], None]) -> None:
    """Register a callback invoked whenever an archive validation cache entry is invalidated."""
    with _validation_cache_lock:
        if hook not in _invalidator_hooks:
            _invalidator_hooks.append(hook)


def _resolve_cache_mode(
    *, streaming_read: bool, rust_fast_worksheet_scan: bool
) -> _ValidationCacheMode:
    if not streaming_read:
        return "strict"
    return "stream_rs" if rust_fast_worksheet_scan else "stream_py"


def _archive_stat_key(path: Path) -> _ArchiveStatKey | None:
    resolved = path.resolve()
    try:
        st = resolved.stat()
    except OSError:
        return None
    return (str(resolved), st.st_mtime_ns, st.st_size, st.st_ino)


def _is_archive_validated(
    key: _ArchiveStatKey,
    *,
    streaming_read: bool = False,
    rust_fast_worksheet_scan: bool = False,
) -> bool:
    mode = _resolve_cache_mode(
        streaming_read=streaming_read,
        rust_fast_worksheet_scan=rust_fast_worksheet_scan,
    )
    with _validation_cache_lock:
        for candidate in (
            ("strict",)
            if mode == "strict"
            else ("strict", "stream_py")
            if mode == "stream_py"
            else ("strict", "stream_py", "stream_rs")
        ):
            entry_key: _CacheEntryKey = (*key, candidate)
            if entry_key in _validation_cache:
                _validation_cache.move_to_end(entry_key)
                return True
        return False


def _mark_archive_validated(
    key: _ArchiveStatKey,
    *,
    streaming_read: bool = False,
    rust_fast_worksheet_scan: bool = False,
) -> None:
    mode = _resolve_cache_mode(
        streaming_read=streaming_read,
        rust_fast_worksheet_scan=rust_fast_worksheet_scan,
    )
    entry_key: _CacheEntryKey = (*key, mode)
    with _validation_cache_lock:
        _validation_cache[entry_key] = None
        _validation_cache.move_to_end(entry_key)
        while len(_validation_cache) > _VALIDATION_CACHE_MAX_ENTRIES:
            _validation_cache.popitem(last=False)


def _invalidate_validation_cache(path: Path) -> None:
    resolved_str = str(path.resolve())
    with _validation_cache_lock:
        stale_keys = [key for key in _validation_cache if key[0] == resolved_str]
        for key in stale_keys:
            del _validation_cache[key]
        hooks = list(_invalidator_hooks)
    for hook in hooks:
        hook(path)


_REQUIRED_OOXML_PARTS: Final[frozenset[str]] = frozenset(
    {
        "[Content_Types].xml",
        "_rels/.rels",
        "xl/workbook.xml",
        "xl/_rels/workbook.xml.rels",
    }
)


def _stream_verify_xml_well_formed(
    zf: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    archive_name: str,
) -> None:
    """Verify ZIP CRC-32 and XML well-formedness in O(64 KiB) memory using defusedxml SAX."""
    parser = defusedxml.expatreader.create_parser(
        forbid_dtd=True,
        forbid_entities=True,
        forbid_external=True,
    )
    parser.setContentHandler(xml.sax.ContentHandler())
    try:
        with zf.open(info, "r") as member:
            while chunk := member.read(_ZIP_READ_CHUNK_SIZE):
                parser.feed(chunk)
        parser.close()
    except (
        xml.sax.SAXParseException,
        xml.parsers.expat.ExpatError,
        DefusedXmlException,
    ) as exc:
        raise ValidationError(
            f"Saved workbook '{archive_name}' contains malformed XML in '{info.filename}': {exc}"
        ) from exc
    except zipfile.BadZipFile as exc:
        if "crc" in str(exc).lower():
            raise ValidationError(
                f"Saved workbook '{archive_name}' failed ZIP CRC check for member '{info.filename}'."
            ) from exc
        raise


def _stream_verify_member_crc(
    zf: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    archive_name: str,
) -> None:
    """Stream a non-XML ZIP member in 64 KiB chunks to verify its CRC-32."""
    try:
        with zf.open(info, "r") as member:
            while member.read(_ZIP_READ_CHUNK_SIZE):
                pass
    except zipfile.BadZipFile as exc:
        if "crc" in str(exc).lower():
            raise ValidationError(
                f"Saved workbook '{archive_name}' failed ZIP CRC check for member '{info.filename}'."
            ) from exc
        raise


def _verify_saved_xlsx_archive(source: Path | BinaryIO, archive_name: str) -> None:
    """Verify ZIP integrity, required OOXML parts, and XML well-formedness before replacing target."""
    if not isinstance(source, Path):
        source.seek(0)
    try:
        with zipfile.ZipFile(source, "r") as zf:
            infos = zf.infolist()
            member_names = {info.filename.lstrip("/") for info in infos}
            missing_parts = sorted(_REQUIRED_OOXML_PARTS - member_names)
            if missing_parts:
                raise ValidationError(
                    f"Saved workbook '{archive_name}' is missing required OOXML parts: {', '.join(missing_parts)}."
                )
            for info in infos:
                if info.is_dir():
                    continue
                lower_name = info.filename.lstrip("/").lower()
                if lower_name.endswith((".xml", ".rels")):
                    _stream_verify_xml_well_formed(zf, info, archive_name)
                else:
                    _stream_verify_member_crc(zf, info, archive_name)
    except (zipfile.BadZipFile, OSError) as exc:
        raise ValidationError(
            f"Saved workbook '{archive_name}' is not a valid ZIP archive: {exc}"
        ) from exc
