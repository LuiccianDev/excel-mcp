"""Streaming O(64 KiB) XML scanners for Excel dynamic array formula detection."""

from __future__ import annotations

from collections.abc import Callable
from typing import Any, Final
import xml.sax
import xml.sax.handler
import zipfile

import defusedxml.expatreader

SCAN_CHUNK_SIZE: Final[int] = 64 * 1024
SPREADSHEETML_NS: Final[str] = (
    "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
)


class _DynamicArrayFound(Exception):
    """Internal control-flow signal to short-circuit SAX scanning on first match."""


class _DynamicArrayScanHandler(xml.sax.ContentHandler):
    """SAX handler that inspects only ``<f>`` element text for matching formulas."""

    def __init__(self, predicate: Callable[[str], bool]) -> None:
        super().__init__()
        self._predicate = predicate
        self._in_formula = False
        self._chunks: list[str] = []

    def startElementNS(
        self,
        name: tuple[str | None, str],
        qname: str | None,
        attrs: Any,
    ) -> None:
        uri, localname = name
        if localname == "f" and uri in (SPREADSHEETML_NS, None):
            self._in_formula = True
            self._chunks = []

    def characters(self, content: str) -> None:
        if self._in_formula:
            self._chunks.append(content)

    def endElementNS(
        self,
        name: tuple[str | None, str],
        qname: str | None,
    ) -> None:
        if not self._in_formula:
            return
        uri, localname = name
        if localname == "f" and uri in (SPREADSHEETML_NS, None):
            self._in_formula = False
            formula_text = "".join(self._chunks)
            self._chunks = []
            if self._predicate(formula_text):
                raise _DynamicArrayFound()


def zip_member_contains_formula_tag(
    zf: zipfile.ZipFile,
    info: zipfile.ZipInfo,
) -> bool:
    """Stream-scan a worksheet ZIP member in 64 KiB chunks for ``<f`` or ``:f`` tags."""
    tail = b""
    with zf.open(info, "r") as fh:
        while chunk := fh.read(SCAN_CHUNK_SIZE):
            window = tail + chunk
            if b"<f" in window or b":f" in window:
                return True
            tail = chunk[-2:] if len(chunk) >= 2 else window[-2:]
    return False


def worksheet_has_dynamic_arrays_stream(
    zf: zipfile.ZipFile,
    info: zipfile.ZipInfo,
    predicate: Callable[[str], bool],
) -> bool:
    """Stream-parse a worksheet ZIP member and return True on first matching formula."""
    handler = _DynamicArrayScanHandler(predicate)
    parser = defusedxml.expatreader.create_parser(
        forbid_dtd=True,
        forbid_entities=True,
        forbid_external=True,
    )
    parser.setFeature(xml.sax.handler.feature_namespaces, True)
    parser.setContentHandler(handler)
    try:
        with zf.open(info, "r") as fh:
            while chunk := fh.read(SCAN_CHUNK_SIZE):
                parser.feed(chunk)
        parser.close()
    except _DynamicArrayFound:
        return True
    return False
