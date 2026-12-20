"""Regression tests for streaming ZIP validation and defusedxml XML bounds."""

from __future__ import annotations

from pathlib import Path
import struct
import zipfile

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
import openpyxl.xml
import pytest

from excel_mcp.core import _io_archive as io_module
from excel_mcp.core._io import _range_area_from_ref, workbook_session
from excel_mcp.exceptions import ValidationError


def _make_base_workbook(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws["A1"] = "Hello"
    wb.save(path)
    wb.close()
    return path


def _replace_zip_member(
    path: Path,
    member_name: str,
    new_data: bytes,
    *,
    compression: int = zipfile.ZIP_DEFLATED,
) -> None:
    if not path.exists():
        _make_base_workbook(path)
    with zipfile.ZipFile(path, "r") as zin:
        items = [(info.filename, zin.read(info.filename)) for info in zin.infolist()]
    replaced = False
    with zipfile.ZipFile(path, "w", compression=compression) as zout:
        for name, data in items:
            if name == member_name:
                zout.writestr(name, new_data)
                replaced = True
            else:
                zout.writestr(name, data)
        if not replaced:
            zout.writestr(member_name, new_data)


def _inject_sheet_snippet(
    path: Path,
    snippet: bytes,
    *,
    encoding: str | None = None,
) -> None:
    _make_base_workbook(path)
    with zipfile.ZipFile(path, "r") as zin:
        items = [(info.filename, zin.read(info.filename)) for info in zin.infolist()]
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in items:
            if name == "xl/worksheets/sheet1.xml":
                updated = data.replace(b"</worksheet>", snippet + b"</worksheet>")
                if encoding is not None:
                    text = updated.decode("utf-8")
                    decl = f'<?xml version="1.0" encoding="{encoding}"?>'
                    updated = (decl + text).encode(encoding)
                zout.writestr(name, updated)
            else:
                zout.writestr(name, data)


def _forge_central_directory_sizes(
    zip_path: Path,
    *,
    target_filename: bytes,
    forged_compress_size: int | None = None,
    forged_file_size: int | None = None,
) -> None:
    """Rewrite compress_size and/or file_size in a ZIP central directory entry."""
    raw = bytearray(zip_path.read_bytes())
    sig = b"PK\x01\x02"
    pos = 0
    patched = False
    while True:
        idx = raw.find(sig, pos)
        if idx == -1:
            break
        name_len = struct.unpack_from("<H", raw, idx + 28)[0]
        entry_name = bytes(raw[idx + 46 : idx + 46 + name_len])
        if entry_name == target_filename:
            if forged_compress_size is not None:
                struct.pack_into("<I", raw, idx + 20, forged_compress_size)
            if forged_file_size is not None:
                struct.pack_into("<I", raw, idx + 24, forged_file_size)
            patched = True
            break
        pos = idx + 4
    assert patched, f"Central directory entry {target_filename!r} not found"
    zip_path.write_bytes(bytes(raw))


def test_defusedxml_enabled_and_enforced_before_load_workbook(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    assert openpyxl.xml.DEFUSEDXML is True

    target = _make_base_workbook(tmp_path / "valid.xlsx")
    called = False

    def _fail_if_called(*args: object, **kwargs: object) -> object:
        nonlocal called
        called = True
        raise AssertionError("openpyxl.load_workbook should not be called")

    monkeypatch.setattr(openpyxl.xml, "DEFUSEDXML", False)
    monkeypatch.setattr(openpyxl, "load_workbook", _fail_if_called)

    with pytest.raises(ValidationError, match="DEFUSEDXML"):
        with workbook_session(target, mode="read"):
            pass
    assert called is False


def test_dtd_and_entity_declarations_rejected_in_xml_and_rels(tmp_path: Path) -> None:
    dtd_sheet = tmp_path / "dtd_sheet.xlsx"
    _replace_zip_member(
        dtd_sheet,
        "xl/worksheets/sheet1.xml",
        (
            b'<?xml version="1.0" encoding="UTF-8"?>'
            b'<!DOCTYPE worksheet [<!ENTITY xxe "boom">]>'
            b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            b"<sheetData/></worksheet>"
        ),
    )
    with pytest.raises(ValidationError, match="forbidden XML construct") as exc_info:
        with workbook_session(dtd_sheet, mode="read"):
            pass
    assert str(tmp_path) not in str(exc_info.value)

    dtd_rels = tmp_path / "dtd_rels.xlsx"
    _replace_zip_member(
        dtd_rels,
        "_rels/.rels",
        (
            b'<?xml version="1.0" encoding="UTF-8"?>'
            b"<!DOCTYPE Relationships>"
            b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
        ),
    )
    with pytest.raises(ValidationError, match="forbidden XML construct"):
        with workbook_session(dtd_rels, mode="read"):
            pass

    dtd_utf16 = tmp_path / "dtd_utf16.xlsx"
    _replace_zip_member(
        dtd_utf16,
        "xl/workbook.xml",
        (
            '<?xml version="1.0" encoding="utf-16"?>'
            "<!DOCTYPE workbook>"
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'
        ).encode("utf-16"),
    )
    with pytest.raises(ValidationError, match="forbidden XML construct"):
        with workbook_session(dtd_utf16, mode="read"):
            pass


def test_spoofed_zip_central_directory_headers_rejected_by_streaming(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    # 1. Forged file_size under-reporting a 2 MiB ratio bomb (1.2 MiB claimed < 2 MiB actual)
    forged_ratio = tmp_path / "forged_ratio.xlsx"
    with zipfile.ZipFile(forged_ratio, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/media/blob.bin", b"A" * (2 * 1024 * 1024))
    _forge_central_directory_sizes(
        forged_ratio,
        target_filename=b"xl/media/blob.bin",
        forged_file_size=1_200_000,
    )
    with zipfile.ZipFile(forged_ratio, "r") as zf:
        info = zf.getinfo("xl/media/blob.bin")
        assert info.file_size == 1_200_000

    with pytest.raises(ValidationError, match="compression ratio"):
        with workbook_session(forged_ratio, mode="read"):
            pass

    # 2. Forged compress_size (huge) and tiny file_size rejected as tampered ZIP
    forged_compress = tmp_path / "forged_compress.xlsx"
    with zipfile.ZipFile(forged_compress, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/media/blob.bin", b"A" * (2 * 1024 * 1024))
    _forge_central_directory_sizes(
        forged_compress,
        target_filename=b"xl/media/blob.bin",
        forged_compress_size=10_000_000,
        forged_file_size=10,
    )
    with pytest.raises(ValidationError, match="tampered ZIP"):
        with workbook_session(forged_compress, mode="read"):
            pass

    # 3. Forged file_size (under MAX_XLSX_UNCOMPRESSED_BYTES) hiding a larger stream
    forged_size = tmp_path / "forged_size.xlsx"
    payload = bytes(range(256)) * 800  # ~200 KiB incompressible
    with zipfile.ZipFile(forged_size, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/media/payload.bin", payload)
    _forge_central_directory_sizes(
        forged_size,
        target_filename=b"xl/media/payload.bin",
        forged_file_size=100 * 1024,
    )
    monkeypatch.setattr(io_module, "MAX_XLSX_UNCOMPRESSED_BYTES", 150 * 1024)
    with pytest.raises(ValidationError, match="decompressed|tampered ZIP"):
        with workbook_session(forged_size, mode="read"):
            pass


def test_non_xml_members_rels_and_media_enforced_by_streaming(tmp_path: Path) -> None:
    rels_bomb = tmp_path / "rels_bomb.xlsx"
    _replace_zip_member(rels_bomb, "_rels/.rels", b"A" * (2 * 1024 * 1024))
    with pytest.raises(ValidationError, match="compression ratio"):
        with workbook_session(rels_bomb, mode="read"):
            pass

    media_bomb = tmp_path / "media_bomb.xlsx"
    _replace_zip_member(media_bomb, "xl/media/image1.png", b"\x00" * (2 * 1024 * 1024))
    with pytest.raises(ValidationError, match="compression ratio"):
        with workbook_session(media_bomb, mode="read"):
            pass


def test_global_uncompressed_byte_budget_across_multiple_xml_members(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(io_module, "MAX_WORKSHEET_XML_BYTES", 100 * 1024)
    monkeypatch.setattr(io_module, "MAX_XLSX_UNCOMPRESSED_BYTES", 160 * 1024)

    multi_xml = tmp_path / "multi_xml.xlsx"
    body = b"<root>" + (b"x" * (90 * 1024)) + b"</root>"
    with zipfile.ZipFile(multi_xml, "w", compression=zipfile.ZIP_STORED) as zf:
        zf.writestr("xl/worksheets/sheet1.xml", body)
        zf.writestr("xl/worksheets/sheet2.xml", body)

    with pytest.raises(ValidationError, match="decompressed size exceeds"):
        with workbook_session(multi_xml, mode="read"):
            pass


def test_utf16_and_character_reference_xml_bounds_enforced(tmp_path: Path) -> None:
    utf16_le = tmp_path / "utf16le_merge.xlsx"
    _inject_sheet_snippet(
        utf16_le,
        b'<mergeCells count="1"><mergeCell ref="A1:XFD1048576"/></mergeCells>',
        encoding="utf-16",
    )
    with pytest.raises(ValidationError, match="mergeCell area limit"):
        with workbook_session(utf16_le, mode="read"):
            pass

    utf16_be = tmp_path / "utf16be_hyperlink.xlsx"
    _make_base_workbook(utf16_be)
    with zipfile.ZipFile(utf16_be, "r") as zin:
        base_sheet = zin.read("xl/worksheets/sheet1.xml").decode("utf-8")
    updated_be = base_sheet.replace(
        "</worksheet>",
        '<hyperlinks><hyperlink ref="A1:XFD1048576" r:id="rId1"/></hyperlinks></worksheet>',
    )
    utf16_be_bytes = b"\xfe\xff" + (
        '<?xml version="1.0" encoding="utf-16"?>' + updated_be
    ).encode("utf-16-be")
    _replace_zip_member(utf16_be, "xl/worksheets/sheet1.xml", utf16_be_bytes)
    with pytest.raises(ValidationError, match="hyperlink area limit"):
        with workbook_session(utf16_be, mode="read"):
            pass

    charref_merge = tmp_path / "charref_merge.xlsx"
    _inject_sheet_snippet(
        charref_merge,
        b'<mergeCells count="1"><mergeCell ref="&#65;1:&#88;FD1048576"/></mergeCells>',
    )
    with pytest.raises(ValidationError, match="mergeCell area limit"):
        with workbook_session(charref_merge, mode="read"):
            pass


def test_range_area_from_ref_fails_closed_on_invalid_references(tmp_path: Path) -> None:
    assert _range_area_from_ref("A1") == 1
    assert _range_area_from_ref("$A$1:$B$3") == 6
    assert _range_area_from_ref("B3:A1") == 6

    for bad_ref in ("", "   ", "INVALID", "A1:INVALID", "A1:B2:C3", "A0", "XFE1"):
        with pytest.raises(ValidationError):
            _range_area_from_ref(bad_ref)

    bad_merge = tmp_path / "bad_merge_ref.xlsx"
    _inject_sheet_snippet(
        bad_merge,
        b'<mergeCells count="1"><mergeCell ref="NOT_A_REF"/></mergeCells>',
    )
    with pytest.raises(ValidationError, match="Invalid cell range reference"):
        with workbook_session(bad_merge, mode="read"):
            pass

    missing_merge_ref = tmp_path / "missing_merge_ref.xlsx"
    _inject_sheet_snippet(
        missing_merge_ref,
        b'<mergeCells count="1"><mergeCell/></mergeCells>',
    )
    with pytest.raises(ValidationError, match="without a 'ref' attribute"):
        with workbook_session(missing_merge_ref, mode="read"):
            pass

    bad_hyperlink = tmp_path / "bad_hyperlink_ref.xlsx"
    _inject_sheet_snippet(
        bad_hyperlink,
        b'<hyperlinks><hyperlink ref="A1:B2:C3" r:id="rId1"/></hyperlinks>',
    )
    with pytest.raises(ValidationError, match="Invalid cell range reference"):
        with workbook_session(bad_hyperlink, mode="read"):
            pass


def test_xml_element_count_bounds_all_categories(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    # <c> limit
    monkeypatch.setattr(io_module, "MAX_XLSX_CELLS", 5)
    cells_wb = tmp_path / "many_cells.xlsx"
    _inject_sheet_snippet(
        cells_wb,
        b'<sheetData><row r="1">'
        + b"".join(f'<c r="A{i}"/>'.encode("ascii") for i in range(1, 7))
        + b"</row></sheetData>",
    )
    with pytest.raises(ValidationError, match="<c> element limit"):
        with workbook_session(cells_wb, mode="read"):
            pass
    monkeypatch.undo()

    # <row> limit
    monkeypatch.setattr(io_module, "MAX_XLSX_ROWS", 5)
    rows_wb = tmp_path / "many_rows.xlsx"
    _inject_sheet_snippet(
        rows_wb,
        b"<sheetData>"
        + b"".join(f'<row r="{i}"/>'.encode("ascii") for i in range(1, 7))
        + b"</sheetData>",
    )
    with pytest.raises(ValidationError, match="<row> element limit"):
        with workbook_session(rows_wb, mode="read"):
            pass
    monkeypatch.undo()

    # sharedStrings (<si>) limit
    monkeypatch.setattr(io_module, "MAX_XLSX_SHARED_STRINGS", 5)
    sst_wb = tmp_path / "many_sst.xlsx"
    _replace_zip_member(
        sst_wb,
        "xl/sharedStrings.xml",
        b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        + (b"<si><t>x</t></si>" * 6)
        + b"</sst>",
    )
    with pytest.raises(ValidationError, match="sharedStrings limit"):
        with workbook_session(sst_wb, mode="read"):
            pass
    monkeypatch.undo()

    # styles.xml element limit
    monkeypatch.setattr(io_module, "MAX_XLSX_STYLE_ELEMENTS", 10)
    styles_wb = tmp_path / "many_styles.xlsx"
    _replace_zip_member(
        styles_wb,
        "xl/styles.xml",
        b'<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b"<fonts>" + (b"<font/>" * 12) + b"</fonts></styleSheet>",
    )
    with pytest.raises(ValidationError, match=r"styles\.xml element limit"):
        with workbook_session(styles_wb, mode="read"):
            pass
    monkeypatch.undo()

    # conditionalFormatting & cfRule limit
    monkeypatch.setattr(io_module, "MAX_XLSX_CONDITIONAL_FORMATTINGS", 3)
    cf_wb = tmp_path / "many_cf.xlsx"
    _inject_sheet_snippet(
        cf_wb,
        b'<conditionalFormatting sqref="A1">'
        + (b'<cfRule type="cellIs" priority="1"/>' * 4)
        + b"</conditionalFormatting>",
    )
    with pytest.raises(ValidationError, match="conditionalFormatting"):
        with workbook_session(cf_wb, mode="read"):
            pass
    monkeypatch.undo()

    # dataValidations limit
    monkeypatch.setattr(io_module, "MAX_XLSX_DATA_VALIDATIONS", 3)
    dv_wb = tmp_path / "many_dv.xlsx"
    _inject_sheet_snippet(
        dv_wb,
        b"<dataValidations>"
        + (b'<dataValidation sqref="A1"/>' * 4)
        + b"</dataValidations>",
    )
    with pytest.raises(ValidationError, match="dataValidations limit"):
        with workbook_session(dv_wb, mode="read"):
            pass
    monkeypatch.undo()

    # definedNames limit
    monkeypatch.setattr(io_module, "MAX_XLSX_DEFINED_NAMES", 3)
    dn_wb = tmp_path / "many_dn.xlsx"
    _make_base_workbook(dn_wb)
    with zipfile.ZipFile(dn_wb, "r") as zin:
        wb_xml = zin.read("xl/workbook.xml")
    injected_dn = (
        b"<definedNames>"
        + b"".join(
            f'<definedName name="N{i}">Sheet!$A$1</definedName>'.encode("ascii")
            for i in range(4)
        )
        + b"</definedNames>"
    )
    _replace_zip_member(
        dn_wb,
        "xl/workbook.xml",
        wb_xml.replace(b"</workbook>", injected_dn + b"</workbook>"),
    )
    with pytest.raises(ValidationError, match="definedNames limit"):
        with workbook_session(dn_wb, mode="read"):
            pass
    monkeypatch.undo()

    # XML nesting depth limit
    monkeypatch.setattr(io_module, "MAX_XLSX_XML_DEPTH", 5)
    deep_wb = tmp_path / "deep_xml.xlsx"
    _inject_sheet_snippet(deep_wb, b"<a><b><c><d><e><f/></e></d></c></b></a>")
    with pytest.raises(ValidationError, match="XML nesting depth limit"):
        with workbook_session(deep_wb, mode="read"):
            pass


def test_legitimate_rich_workbook_opens_cleanly(tmp_path: Path) -> None:
    target = tmp_path / "rich.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Summary"
    ws["A1"] = "Title"
    ws["A1"].font = Font(bold=True, color="FFFFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="FF1F4E79")
    ws.merge_cells("A1:C1")
    ws["A2"] = "Docs"
    ws["A2"].hyperlink = "https://example.com"
    ws["B2"] = 42

    ws.conditional_formatting.add(
        "B2:B10",
        CellIsRule(operator="greaterThan", formula=["10"]),
    )
    dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("C2:C10")

    wb.defined_names.add(DefinedName("TotalCell", attr_text="Summary!$B$2"))
    wb.save(target)
    wb.close()

    with workbook_session(target, mode="read") as loaded:
        assert loaded.sheetnames == ["Summary"]
        assert loaded["Summary"]["A1"].value == "Title"
        assert loaded["Summary"]["B2"].value == 42

    with workbook_session(target, mode="edit") as editable:
        editable["Summary"]["B3"] = 99

    with workbook_session(target, mode="read") as reloaded:
        assert reloaded["Summary"]["B3"].value == 99
