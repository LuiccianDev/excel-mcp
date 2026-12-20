"""Shared OOXML formula serializer and dynamic array metadata writer.

Normalizes post-2007 Excel functions to their required ``_xlfn.`` or
``_xlfn._xlws.`` OOXML prefixes via formula tokenization, and emits
``xl/metadata.xml`` (``XLDAPR``) plus worksheet ``cm`` attributes during
workbook serialization so modern formulas and dynamic array spills open
cleanly in Microsoft Excel.
"""

from __future__ import annotations

from io import BytesIO
import os
from pathlib import Path
import re
import threading
from typing import Any, Final
import uuid
import xml.etree.ElementTree as ET
import zipfile

from excel_mcp.core._ooxml_formula_scan import (
    SCAN_CHUNK_SIZE as _SCAN_CHUNK_SIZE,
    SPREADSHEETML_NS as _SPREADSHEETML_NS,
    worksheet_has_dynamic_arrays_stream as _worksheet_has_dynamic_arrays_stream,
    zip_member_contains_formula_tag as _zip_member_contains_formula_tag,
)
from excel_mcp.core._ooxml_function_sets import (
    DYNAMIC_ARRAY_FUNCTIONS as DYNAMIC_ARRAY_FUNCTIONS,
    XLFN_FUTURE_FUNCTIONS as XLFN_FUTURE_FUNCTIONS,
    XLWS_FUTURE_FUNCTIONS as XLWS_FUTURE_FUNCTIONS,
)

_CONTENT_TYPES_NS: Final[str] = (
    "http://schemas.openxmlformats.org/package/2006/content-types"
)
_RELS_NS: Final[str] = "http://schemas.openxmlformats.org/package/2006/relationships"
_DYNAMIC_ARRAY_NS: Final[str] = (
    "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"
)
_METADATA_CONTENT_TYPE: Final[str] = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"
)
_METADATA_REL_TYPE: Final[str] = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata"
)
_METADATA_PART_NAME: Final[str] = "/xl/metadata.xml"
_METADATA_ZIP_PATH: Final[str] = "xl/metadata.xml"
_XLDAPR_URI: Final[str] = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"

_CANONICAL_XLDAPR_METADATA_XML: Final[bytes] = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<metadata xmlns="{_SPREADSHEETML_NS}" xmlns:xda="{_DYNAMIC_ARRAY_NS}">'
    '<metadataTypes count="1">'
    '<metadataType name="XLDAPR" minSupportedVersion="120000" '
    'copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" '
    'rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>'
    "</metadataTypes>"
    '<futureMetadata name="XLDAPR" count="1">'
    "<bk><extLst>"
    f'<ext uri="{_XLDAPR_URI}">'
    '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>'
    "</ext>"
    "</extLst></bk>"
    "</futureMetadata>"
    '<cellMetadata count="1">'
    '<bk><rc t="1" v="0"/></bk>'
    "</cellMetadata>"
    "</metadata>"
).encode()

_ALREADY_PREFIXED_RE: Final[re.Pattern[str]] = re.compile(
    r"^(?:_?(?:XLFN|XLWS|XLPM|XLETA|XLL|XLUDF)\.)+",
    re.IGNORECASE,
)
_STRIP_XLFN_XLWS_RE: Final[re.Pattern[str]] = re.compile(
    r"^(?:_?XLFN\.|_?XLWS\.)+",
    re.IGNORECASE,
)
_RID_NUM_RE: Final[re.Pattern[str]] = re.compile(r"^rId(\d+)$")
_XML_SERIALIZE_LOCK = threading.Lock()


def _is_ident_start(ch: str) -> bool:
    return ch.isalpha() or ch == "_"


def _is_ident_char(ch: str) -> bool:
    return ch.isalnum() or ch in ("_", ".")


def _tokenize_formula(formula: str) -> list[tuple[str, str]]:
    """Tokenize an Excel formula into ``(kind, text)`` pairs preserving exact text.

    Kinds:
        - ``"STRING"``: double-quoted string literal (``""`` escapes supported)
        - ``"QUOTED_SHEET"``: single-quoted sheet name (``''`` escapes supported)
        - ``"BRACKET"``: structured table or external workbook reference ``[...]``
        - ``"FUNC"``: function-call identifier immediately followed by ``(``
        - ``"OTHER"``: all other characters, operators, whitespace, or identifiers
    """
    tokens: list[tuple[str, str]] = []
    idx = 0
    length = len(formula)

    while idx < length:
        ch = formula[idx]

        if ch == '"':
            start = idx
            idx += 1
            while idx < length:
                if formula[idx] == '"':
                    if idx + 1 < length and formula[idx + 1] == '"':
                        idx += 2
                        continue
                    idx += 1
                    break
                idx += 1
            tokens.append(("STRING", formula[start:idx]))
            continue

        if ch == "'":
            start = idx
            idx += 1
            while idx < length:
                if formula[idx] == "'":
                    if idx + 1 < length and formula[idx + 1] == "'":
                        idx += 2
                        continue
                    idx += 1
                    break
                idx += 1
            tokens.append(("QUOTED_SHEET", formula[start:idx]))
            continue

        if ch == "[":
            start = idx
            depth = 1
            idx += 1
            while idx < length and depth > 0:
                if formula[idx] == "[":
                    depth += 1
                elif formula[idx] == "]":
                    depth -= 1
                idx += 1
            tokens.append(("BRACKET", formula[start:idx]))
            continue

        if _is_ident_start(ch):
            start = idx
            prev_ch = formula[start - 1] if start > 0 else ""
            idx += 1
            while idx < length and _is_ident_char(formula[idx]):
                idx += 1
            ident = formula[start:idx]

            # Look ahead past optional whitespace to detect function invocation `(`.
            look = idx
            while look < length and formula[look].isspace():
                look += 1
            if look < length and formula[look] == "(" and prev_ch != "!":
                tokens.append(("FUNC", ident))
            else:
                tokens.append(("OTHER", ident))
            continue

        tokens.append(("OTHER", ch))
        idx += 1

    return tokens


def _ooxml_prefixed_function_name(func_name: str) -> str:
    """Return the OOXML-prefixed function name if required, else unchanged."""
    if _ALREADY_PREFIXED_RE.match(func_name):
        return func_name
    upper = func_name.upper()
    if upper in XLWS_FUTURE_FUNCTIONS:
        return f"_xlfn._xlws.{upper}"
    if upper in XLFN_FUTURE_FUNCTIONS:
        return f"_xlfn.{upper}"
    return func_name


def serialize_formula_for_ooxml(formula: str) -> str:
    """Normalize modern Excel function names in a formula to OOXML prefixes.

    Leaves quoted string literals, sheet names, structured references,
    already-prefixed calls, and legacy Excel 2007 functions unchanged.
    """
    if not formula or not formula.startswith("="):
        return formula

    parts: list[str] = []
    for kind, text in _tokenize_formula(formula):
        if kind == "FUNC":
            parts.append(_ooxml_prefixed_function_name(text))
        else:
            parts.append(text)
    return "".join(parts)


def serialize_cell_value_for_ooxml(value: Any) -> Any:
    """Serialize a cell value for OOXML if it is a formula string, else return as-is."""
    if isinstance(value, str) and value.startswith("="):
        return serialize_formula_for_ooxml(value)
    return value


def formula_uses_dynamic_arrays(formula: str | None) -> bool:
    """Return True if a formula (with or without leading '=') calls a dynamic array function."""
    if not formula:
        return False
    for kind, text in _tokenize_formula(formula):
        if kind == "FUNC":
            base_name = _STRIP_XLFN_XLWS_RE.sub("", text).upper()
            if base_name in DYNAMIC_ARRAY_FUNCTIONS:
                return True
    return False


def extract_existing_metadata_xml(path: Path) -> bytes | None:
    """Extract raw ``xl/metadata.xml`` bytes from an existing ``.xlsx`` archive, if present."""
    if not path.exists() or not zipfile.is_zipfile(path):
        return None
    try:
        with zipfile.ZipFile(path, "r") as zf:
            for name in zf.namelist():
                if name.lstrip("/").lower() == _METADATA_ZIP_PATH:
                    data = zf.read(name)
                    if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
                        return None
                    return data
    except (OSError, zipfile.BadZipFile, KeyError):
        return None
    return None


def _collect_namespaces(xml_bytes: bytes) -> list[tuple[str, str]]:
    namespaces: list[tuple[str, str]] = []
    for _event, item in ET.iterparse(  # noqa: S314
        BytesIO(xml_bytes), events=("start-ns",)
    ):
        prefix, uri = item
        namespaces.append((str(prefix), str(uri)))
    return namespaces


def _serialize_xml(
    root: ET.Element,
    default_ns: str,
    extra_namespaces: list[tuple[str, str]] | None = None,
) -> bytes:
    with _XML_SERIALIZE_LOCK:
        ET.register_namespace("", default_ns)
        if extra_namespaces:
            for prefix, uri in extra_namespaces:
                if prefix:
                    ET.register_namespace(prefix, uri)
        result: bytes = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        return result


def _prepare_metadata_xml(
    existing_metadata_xml: bytes | None,
    *,
    needs_xldapr: bool,
) -> tuple[bytes, str]:
    """Return ``(metadata_xml_bytes, xldapr_cm_index)`` preserving existing metadata."""
    if existing_metadata_xml is None:
        return _CANONICAL_XLDAPR_METADATA_XML, "1"

    if not needs_xldapr:
        return existing_metadata_xml, "1"

    try:
        extra_ns = _collect_namespaces(existing_metadata_xml)
        root = ET.fromstring(existing_metadata_xml)  # noqa: S314
    except ET.ParseError:
        return _CANONICAL_XLDAPR_METADATA_XML, "1"

    ns = _SPREADSHEETML_NS
    md_types = root.find(f"{{{ns}}}metadataTypes")
    if md_types is None:
        md_types = ET.Element(f"{{{ns}}}metadataTypes", {"count": "0"})
        root.insert(0, md_types)

    xldapr_type_idx: int | None = None
    type_elems = md_types.findall(f"{{{ns}}}metadataType")
    for idx, elem in enumerate(type_elems, start=1):
        if elem.get("name") == "XLDAPR":
            xldapr_type_idx = idx
            break

    cell_md = root.find(f"{{{ns}}}cellMetadata")
    if xldapr_type_idx is not None and cell_md is not None:
        for bk_idx, bk in enumerate(cell_md.findall(f"{{{ns}}}bk"), start=1):
            for rc in bk.findall(f"{{{ns}}}rc"):
                if rc.get("t") == str(xldapr_type_idx):
                    # Existing metadata already defines XLDAPR cellMetadata; preserve verbatim.
                    return existing_metadata_xml, str(bk_idx)

    # Merge XLDAPR into existing metadata without disturbing existing entries.
    if xldapr_type_idx is None:
        ET.SubElement(
            md_types,
            f"{{{ns}}}metadataType",
            {
                "name": "XLDAPR",
                "minSupportedVersion": "120000",
                "copy": "1",
                "pasteAll": "1",
                "pasteValues": "1",
                "merge": "1",
                "splitFirst": "1",
                "rowColShift": "1",
                "clearFormats": "1",
                "clearComments": "1",
                "assign": "1",
                "coerce": "1",
            },
        )
        type_elems = md_types.findall(f"{{{ns}}}metadataType")
        xldapr_type_idx = len(type_elems)
        md_types.set("count", str(xldapr_type_idx))

    xldapr_future: ET.Element | None = None
    for fm in root.findall(f"{{{ns}}}futureMetadata"):
        if fm.get("name") == "XLDAPR":
            xldapr_future = fm
            break

    if xldapr_future is None:
        xldapr_future = ET.Element(
            f"{{{ns}}}futureMetadata", {"name": "XLDAPR", "count": "1"}
        )
        bk = ET.SubElement(xldapr_future, f"{{{ns}}}bk")
        ext_lst = ET.SubElement(bk, f"{{{ns}}}extLst")
        ext = ET.SubElement(ext_lst, f"{{{ns}}}ext", {"uri": _XLDAPR_URI})
        ET.SubElement(
            ext,
            f"{{{_DYNAMIC_ARRAY_NS}}}dynamicArrayProperties",
            {"fDynamic": "1", "fCollapsed": "0"},
        )
        # Insert futureMetadata before cellMetadata/valueMetadata if present.
        insert_pos = len(list(root))
        for pos, child in enumerate(root):
            if child.tag in (f"{{{ns}}}cellMetadata", f"{{{ns}}}valueMetadata"):
                insert_pos = pos
                break
        root.insert(insert_pos, xldapr_future)
        v_index = "0"
    else:
        existing_bks = xldapr_future.findall(f"{{{ns}}}bk")
        if not existing_bks:
            bk = ET.SubElement(xldapr_future, f"{{{ns}}}bk")
            ext_lst = ET.SubElement(bk, f"{{{ns}}}extLst")
            ext = ET.SubElement(ext_lst, f"{{{ns}}}ext", {"uri": _XLDAPR_URI})
            ET.SubElement(
                ext,
                f"{{{_DYNAMIC_ARRAY_NS}}}dynamicArrayProperties",
                {"fDynamic": "1", "fCollapsed": "0"},
            )
            xldapr_future.set("count", "1")
        v_index = "0"

    if cell_md is None:
        cell_md = ET.SubElement(root, f"{{{ns}}}cellMetadata", {"count": "0"})

    new_bk = ET.SubElement(cell_md, f"{{{ns}}}bk")
    ET.SubElement(new_bk, f"{{{ns}}}rc", {"t": str(xldapr_type_idx), "v": v_index})
    cm_count = len(cell_md.findall(f"{{{ns}}}bk"))
    cell_md.set("count", str(cm_count))

    extra_ns_with_xda = [*extra_ns, ("xda", _DYNAMIC_ARRAY_NS)]
    return _serialize_xml(root, ns, extra_ns_with_xda), str(cm_count)


def _patch_worksheet_xml(ws_bytes: bytes, cm_index: str) -> bytes | None:
    """Attach ``cm`` and dynamic array ``<f>`` attributes to dynamic array cells.

    Returns updated XML bytes if any cell was modified, otherwise ``None``.
    """
    if b"<f" not in ws_bytes:
        return None

    extra_ns = _collect_namespaces(ws_bytes)
    root = ET.fromstring(ws_bytes)  # noqa: S314
    ns = _SPREADSHEETML_NS
    modified = False

    for c_elem in root.iter(f"{{{ns}}}c"):
        f_elem = c_elem.find(f"{{{ns}}}f")
        if f_elem is None or not formula_uses_dynamic_arrays(f_elem.text):
            continue
        c_elem.set("cm", cm_index)
        if f_elem.get("t") is None:
            f_elem.set("t", "array")
            cell_ref = c_elem.get("r")
            if cell_ref:
                f_elem.set("ref", cell_ref)
        modified = True

    if not modified:
        return None
    return _serialize_xml(root, ns, extra_ns)


def _ensure_content_types_metadata(ct_bytes: bytes) -> bytes:
    """Ensure ``[Content_Types].xml`` declares the ``/xl/metadata.xml`` override."""
    extra_ns = _collect_namespaces(ct_bytes)
    root = ET.fromstring(ct_bytes)  # noqa: S314
    ns = _CONTENT_TYPES_NS

    for override in root.findall(f"{{{ns}}}Override"):
        if (override.get("PartName") or "").lower() == _METADATA_PART_NAME.lower():
            return ct_bytes

    ET.SubElement(
        root,
        f"{{{ns}}}Override",
        {"PartName": _METADATA_PART_NAME, "ContentType": _METADATA_CONTENT_TYPE},
    )
    return _serialize_xml(root, ns, extra_ns)


def _ensure_workbook_rels_metadata(rels_bytes: bytes) -> bytes:
    """Ensure ``xl/_rels/workbook.xml.rels`` links to ``metadata.xml``."""
    extra_ns = _collect_namespaces(rels_bytes)
    root = ET.fromstring(rels_bytes)  # noqa: S314
    ns = _RELS_NS

    max_rid = 0
    for rel in root.findall(f"{{{ns}}}Relationship"):
        if rel.get("Type") == _METADATA_REL_TYPE:
            return rels_bytes
        rid = rel.get("Id") or ""
        match = _RID_NUM_RE.match(rid)
        if match:
            max_rid = max(max_rid, int(match.group(1)))

    ET.SubElement(
        root,
        f"{{{ns}}}Relationship",
        {
            "Id": f"rId{max_rid + 1}",
            "Type": _METADATA_REL_TYPE,
            "Target": "metadata.xml",
        },
    )
    return _serialize_xml(root, ns, extra_ns)


def apply_dynamic_array_metadata(
    xlsx_path: Path,
    *,
    existing_metadata_xml: bytes | None = None,
) -> bool:
    """Inject ``xl/metadata.xml`` and worksheet ``cm`` attributes into a saved ``.xlsx``.

    Uses two-stage O(64 KiB) streaming detection (byte scan for formula tags, then
    defusedxml SAX scan of ``<f>`` elements) so workbooks without dynamic arrays never
    materialize full worksheet XML DOMs.

    Returns ``True`` if the archive was updated, ``False`` if no changes were needed.
    """
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        infos = zin.infolist()
        formula_sheet_names: list[str] = []
        has_dynamic_arrays = False
        for info in infos:
            lower = info.filename.lstrip("/").lower()
            if not (lower.startswith("xl/worksheets/") and lower.endswith(".xml")):
                continue
            if not _zip_member_contains_formula_tag(zin, info):
                continue
            formula_sheet_names.append(info.filename)
            if not has_dynamic_arrays and _worksheet_has_dynamic_arrays_stream(
                zin, info, formula_uses_dynamic_arrays
            ):
                has_dynamic_arrays = True

        if not has_dynamic_arrays and existing_metadata_xml is None:
            return False

        metadata_bytes, cm_index = _prepare_metadata_xml(
            existing_metadata_xml, needs_xldapr=has_dynamic_arrays
        )

        patched_members: dict[str, bytes] = {}
        if has_dynamic_arrays:
            for member_name in formula_sheet_names:
                raw = zin.read(member_name)
                patched = _patch_worksheet_xml(raw, cm_index)
                if patched is not None:
                    patched_members[member_name] = patched

        rewrite_path = xlsx_path.parent / f".tmp_da_{uuid.uuid4().hex}_{xlsx_path.name}"
        try:
            has_metadata_entry = False
            with zipfile.ZipFile(
                rewrite_path, "w", compression=zipfile.ZIP_DEFLATED
            ) as zout:
                for info in infos:
                    lower = info.filename.lstrip("/").lower()
                    if info.filename in patched_members:
                        zout.writestr(info.filename, patched_members[info.filename])
                    elif lower == "[content_types].xml":
                        zout.writestr(
                            info.filename,
                            _ensure_content_types_metadata(zin.read(info.filename)),
                        )
                    elif lower == "xl/_rels/workbook.xml.rels":
                        zout.writestr(
                            info.filename,
                            _ensure_workbook_rels_metadata(zin.read(info.filename)),
                        )
                    elif lower == _METADATA_ZIP_PATH:
                        zout.writestr(info.filename, metadata_bytes)
                        has_metadata_entry = True
                    else:
                        with (
                            zin.open(info.filename, "r") as src_fh,
                            zout.open(info.filename, "w") as dst_fh,
                        ):
                            while chunk := src_fh.read(_SCAN_CHUNK_SIZE):
                                dst_fh.write(chunk)
                if not has_metadata_entry:
                    zout.writestr(_METADATA_ZIP_PATH, metadata_bytes)
        except Exception:
            if rewrite_path.exists():
                try:
                    rewrite_path.unlink()
                except OSError:
                    pass
            raise

    try:
        os.replace(rewrite_path, xlsx_path)
    finally:
        if rewrite_path.exists():
            try:
                rewrite_path.unlink()
            except OSError:
                pass

    return True
