"""Unit and OOXML XML-inspection tests for formula serialization and dynamic arrays."""

from __future__ import annotations

from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
import pytest

from excel_mcp.core._io import atomic_save, workbook_session
from excel_mcp.core.builder import build_single_pass_workbook
from excel_mcp.core.calculations import apply_formula, apply_formula_secure
from excel_mcp.core.data import batch_write_matrix, write_data
from excel_mcp.core.ooxml_formulas import (
    formula_uses_dynamic_arrays,
    serialize_cell_value_for_ooxml,
    serialize_formula_for_ooxml,
)
from excel_mcp.core.structure import append_rows_to_sheet
from excel_mcp.exceptions.exception_core import ValidationError
from excel_mcp.utils.validation_utils import validate_formula_secure

_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_XDA_NS = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"


def _create_empty_workbook(tmp_path: Path, name: str = "book.xlsx") -> Path:
    path = tmp_path / name
    wb = openpyxl.Workbook()
    assert wb.active is not None
    wb.active.title = "Sheet1"
    wb.save(path)
    wb.close()
    return path


def _read_sheet_xml(xlsx_path: Path, member: str = "xl/worksheets/sheet1.xml") -> str:
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        return zf.read(member).decode("utf-8")


def _find_cell_element(
    xlsx_path: Path, cell_ref: str, member: str = "xl/worksheets/sheet1.xml"
) -> ET.Element:
    root = ET.fromstring(_read_sheet_xml(xlsx_path, member))  # noqa: S314
    for c_elem in root.iter(f"{{{_MAIN_NS}}}c"):
        if c_elem.get("r") == cell_ref:
            return c_elem
    raise AssertionError(f"Cell {cell_ref} not found in {member}")


def _assert_valid_xldapr_archive(xlsx_path: Path, expected_cm_cells: set[str]) -> None:
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        names = set(zf.namelist())
        assert "xl/metadata.xml" in names

        md_root = ET.fromstring(zf.read("xl/metadata.xml"))  # noqa: S314
        md_types = md_root.findall(
            f"{{{_MAIN_NS}}}metadataTypes/{{{_MAIN_NS}}}metadataType"
        )
        assert any(el.get("name") == "XLDAPR" for el in md_types)

        xda_props = list(md_root.iter(f"{{{_XDA_NS}}}dynamicArrayProperties"))
        assert len(xda_props) >= 1
        assert xda_props[0].get("fDynamic") == "1"

        cell_md_bks = md_root.findall(f"{{{_MAIN_NS}}}cellMetadata/{{{_MAIN_NS}}}bk")
        assert len(cell_md_bks) >= 1

        ct_root = ET.fromstring(zf.read("[Content_Types].xml"))  # noqa: S314
        overrides = [
            el.get("PartName") for el in ct_root.findall(f"{{{_CT_NS}}}Override")
        ]
        assert "/xl/metadata.xml" in overrides

        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))  # noqa: S314
        rel_types = {
            el.get("Type"): el.get("Target")
            for el in rels_root.findall(f"{{{_RELS_NS}}}Relationship")
        }
        assert (
            rel_types.get(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata"
            )
            == "metadata.xml"
        )

    for cell_ref in expected_cm_cells:
        c_elem = _find_cell_element(xlsx_path, cell_ref)
        assert c_elem.get("cm") is not None
        f_elem = c_elem.find(f"{{{_MAIN_NS}}}f")
        assert f_elem is not None
        assert f_elem.get("t") == "array"
        assert f_elem.get("ref") == cell_ref


# ---------------------------------------------------------------------------
# Unit tests: tokenizer & formula serializer
# ---------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ('=XLOOKUP("A",A1:A3,B1:B3)', '=_xlfn.XLOOKUP("A",A1:A3,B1:B3)'),
        ('=xlookup("A",A1:A3,B1:B3)', '=_xlfn.XLOOKUP("A",A1:A3,B1:B3)'),
        ('=IFS(A1>10,"High",TRUE,"Low")', '=_xlfn.IFS(A1>10,"High",TRUE,"Low")'),
        ('=TEXTJOIN(",",TRUE,A1:A3)', '=_xlfn.TEXTJOIN(",",TRUE,A1:A3)'),
        ('=MAXIFS(B1:B5,A1:A5,">0")', '=_xlfn.MAXIFS(B1:B5,A1:A5,">0")'),
        ("=LET(x,1,x+1)", "=_xlfn.LET(x,1,x+1)"),
        ("=UNIQUE(A1:A3)", "=_xlfn.UNIQUE(A1:A3)"),
        ('=FILTER(A1:A3,A1:A3<>"")', '=_xlfn._xlws.FILTER(A1:A3,A1:A3<>"")'),
        ("=SORT(A1:A10)", "=_xlfn._xlws.SORT(A1:A10)"),
        ("=SORT(UNIQUE(A1:A10))", "=_xlfn._xlws.SORT(_xlfn.UNIQUE(A1:A10))"),
        ("=SORTBY(A1:B5,B1:B5,-1)", "=_xlfn.SORTBY(A1:B5,B1:B5,-1)"),
        ("=SEQUENCE(5,1,1,1)", "=_xlfn.SEQUENCE(5,1,1,1)"),
        ("=VSTACK(A1:A3,B1:B3)", "=_xlfn.VSTACK(A1:A3,B1:B3)"),
        (
            "=IFNA(VLOOKUP(A1,B1:C5,2,FALSE),0)",
            "=_xlfn.IFNA(VLOOKUP(A1,B1:C5,2,FALSE),0)",
        ),
        ("=RANK.EQ(A1,A1:A10)", "=_xlfn.RANK.EQ(A1,A1:A10)"),
    ],
)
def test_serialize_modern_excel_functions(raw: str, expected: str) -> None:
    assert serialize_formula_for_ooxml(raw) == expected


@pytest.mark.parametrize(
    "legacy",
    [
        "=SUM(A1:A10)",
        '=IF(A1>0,"Yes","No")',
        "=VLOOKUP(A1,B1:D10,2,FALSE)",
        "=INDEX(B1:B10,MATCH(A1,A1:A10,0))",
        '=SUMIFS(C1:C10,A1:A10,"East",B1:B10,">5")',
        "=IFERROR(A1/B1,0)",
    ],
)
def test_legacy_excel_2007_functions_unchanged(legacy: str) -> None:
    assert serialize_formula_for_ooxml(legacy) == legacy


def test_quoted_strings_sheet_names_and_brackets_untouched() -> None:
    formula = (
        '=IFS(A1>1,"XLOOKUP(1) and FILTER(a,b) ""UNIQUE(1)""",'
        "TRUE,XLOOKUP(A1,'FILTER(1)'!A1:A3,Table1[SORT(val)]))"
    )
    expected = (
        '=_xlfn.IFS(A1>1,"XLOOKUP(1) and FILTER(a,b) ""UNIQUE(1)""",'
        "TRUE,_xlfn.XLOOKUP(A1,'FILTER(1)'!A1:A3,Table1[SORT(val)]))"
    )
    assert serialize_formula_for_ooxml(formula) == expected


def test_already_prefixed_formulas_not_double_prefixed() -> None:
    for formula in (
        '=_xlfn.XLOOKUP("A",A1:A3,B1:B3)',
        "=_xlfn._xlws.FILTER(A1:B5,B1:B5>0)",
        "=_xlfn._xlws.SORT(_xlfn.UNIQUE(A1:A5))",
        "=_xlfn.unique(A1:A3)",
    ):
        assert serialize_formula_for_ooxml(formula) == formula


def test_spill_and_implicit_intersection_operators_supported() -> None:
    assert (
        serialize_formula_for_ooxml("=SUM(A1#)+UNIQUE(B1:B5)")
        == "=SUM(A1#)+_xlfn.UNIQUE(B1:B5)"
    )
    assert serialize_formula_for_ooxml("=@UNIQUE(A1:A3)") == "=@_xlfn.UNIQUE(A1:A3)"


def test_non_formula_cell_values_untouched() -> None:
    for val in (
        "XLOOKUP(1,A1:A3,B1:B3)",
        " =XLOOKUP(1,A1:A3,B1:B3)",
        "plain text",
        "",
        42,
        3.14,
        True,
        None,
    ):
        assert serialize_cell_value_for_ooxml(val) == val


def test_formula_uses_dynamic_arrays_detection() -> None:
    assert formula_uses_dynamic_arrays("=UNIQUE(A1:A3)") is True
    assert formula_uses_dynamic_arrays("_xlfn.UNIQUE(A1:A3)") is True
    assert formula_uses_dynamic_arrays('_xlfn._xlws.FILTER(A1:A3,A1:A3<>"")') is True
    assert formula_uses_dynamic_arrays("=_xlfn._xlws.SORT(A1:A5)") is True
    assert formula_uses_dynamic_arrays("=SEQUENCE(5)") is True
    assert formula_uses_dynamic_arrays('=XLOOKUP("A",A1:A3,B1:B3)') is False
    assert (
        formula_uses_dynamic_arrays('=IFS(A1>1,"UNIQUE(1)",TRUE,"FILTER(2)")') is False
    )
    assert formula_uses_dynamic_arrays("=SUM(A1:A10)") is False
    assert formula_uses_dynamic_arrays(None) is False


def test_compatibility_with_security_validation() -> None:
    for formula in (
        '=XLOOKUP("A",A1:A3,B1:B3)',
        '=IFS(A1>1,"Yes",TRUE,"No")',
        "=UNIQUE(A1:A3)",
        '=FILTER(A1:A3,A1:A3<>"")',
    ):
        serialized = serialize_formula_for_ooxml(formula)
        ok_raw, _ = validate_formula_secure(formula)
        ok_ser, _ = validate_formula_secure(serialized)
        assert ok_raw is True
        assert ok_ser is True

    # Blocked future functions remain blocked even after serialization.
    blocked_ser = serialize_formula_for_ooxml('=WEBSERVICE("http://example.com")')
    ok_blocked, _ = validate_formula_secure(blocked_ser)
    assert ok_blocked is False


# ---------------------------------------------------------------------------
# End-to-end XML inspection tests across all 4 write paths
# ---------------------------------------------------------------------------


def test_apply_formula_xlookup_writes_xlfn_without_metadata(tmp_path: Path) -> None:
    path = _create_empty_workbook(tmp_path, "xlookup.xlsx")
    res = apply_formula(str(path), "Sheet1", "C1", '=XLOOKUP("A",A1:A3,B1:B3)')
    assert res["status"] == "success"

    sheet_xml = _read_sheet_xml(path)
    assert '<f>_xlfn.XLOOKUP("A",A1:A3,B1:B3)</f>' in sheet_xml
    with zipfile.ZipFile(path, "r") as zf:
        assert "xl/metadata.xml" not in zf.namelist()


def test_apply_formula_secure_and_dynamic_array_unique_and_filter(
    tmp_path: Path,
) -> None:
    path = _create_empty_workbook(tmp_path, "dynamic.xlsx")
    res1 = apply_formula(str(path), "Sheet1", "B1", "=UNIQUE(A1:A3)")
    assert res1["status"] == "success"
    res2 = apply_formula_secure(str(path), "Sheet1", "C1", '=FILTER(A1:A3,A1:A3<>"")')
    assert res2["status"] == "success"

    c_b1 = _find_cell_element(path, "B1")
    f_b1 = c_b1.find(f"{{{_MAIN_NS}}}f")
    assert f_b1 is not None and f_b1.text == "_xlfn.UNIQUE(A1:A3)"

    c_c1 = _find_cell_element(path, "C1")
    f_c1 = c_c1.find(f"{{{_MAIN_NS}}}f")
    assert f_c1 is not None and f_c1.text == '_xlfn._xlws.FILTER(A1:A3,A1:A3<>"")'

    _assert_valid_xldapr_archive(path, {"B1", "C1"})


def test_batch_write_matrix_and_write_data_normalize_modern_formulas(
    tmp_path: Path,
) -> None:
    path = _create_empty_workbook(tmp_path, "batch.xlsx")
    batch_write_matrix(
        str(path),
        "Sheet1",
        "A1",
        [
            ["Item", "Label", "Joined", "Sorted"],
            [
                10,
                '=IFS(A2>5,"High",TRUE,"Low")',
                '=TEXTJOIN("-",TRUE,A2:B2)',
                "=SORT(A2:A2)",
            ],
        ],
    )

    f_b2 = _find_cell_element(path, "B2").find(f"{{{_MAIN_NS}}}f")
    f_c2 = _find_cell_element(path, "C2").find(f"{{{_MAIN_NS}}}f")
    f_d2 = _find_cell_element(path, "D2").find(f"{{{_MAIN_NS}}}f")
    assert f_b2 is not None and f_b2.text == '_xlfn.IFS(A2>5,"High",TRUE,"Low")'
    assert f_c2 is not None and f_c2.text == '_xlfn.TEXTJOIN("-",TRUE,A2:B2)'
    assert f_d2 is not None and f_d2.text == "_xlfn._xlws.SORT(A2:A2)"
    assert _find_cell_element(path, "B2").get("cm") is None
    _assert_valid_xldapr_archive(path, {"D2"})

    # Also verify write_data (shares _write_data_to_worksheet)
    path2 = tmp_path / "write_data.xlsx"
    write_data(
        str(path2),
        "Sheet1",
        [['=IFS(A1>0,"OK",TRUE,"NO")', '=TEXTJOIN(",",TRUE,A1:A2)']],
    )
    f_a1 = _find_cell_element(path2, "A1").find(f"{{{_MAIN_NS}}}f")
    f_b1 = _find_cell_element(path2, "B1").find(f"{{{_MAIN_NS}}}f")
    assert f_a1 is not None and f_a1.text == '_xlfn.IFS(A1>0,"OK",TRUE,"NO")'
    assert f_b1 is not None and f_b1.text == '_xlfn.TEXTJOIN(",",TRUE,A1:A2)'


def test_append_rows_to_sheet_normalizes_modern_and_dynamic_formulas(
    tmp_path: Path,
) -> None:
    path = _create_empty_workbook(tmp_path, "append.xlsx")
    append_rows_to_sheet(
        str(path),
        rows=[
            ["A", 1, '=IFS(B1>0,"Pos",TRUE,"Zero")', '=TEXTJOIN(":",TRUE,A1:B1)'],
            ["B", 2, "=UNIQUE(A1:A2)", "plain TEXTJOIN(1)"],
        ],
        sheet_name="Sheet1",
    )

    f_c1 = _find_cell_element(path, "C1").find(f"{{{_MAIN_NS}}}f")
    f_d1 = _find_cell_element(path, "D1").find(f"{{{_MAIN_NS}}}f")
    f_c2 = _find_cell_element(path, "C2").find(f"{{{_MAIN_NS}}}f")
    assert f_c1 is not None and f_c1.text == '_xlfn.IFS(B1>0,"Pos",TRUE,"Zero")'
    assert f_d1 is not None and f_d1.text == '_xlfn.TEXTJOIN(":",TRUE,A1:B1)'
    assert f_c2 is not None and f_c2.text == "_xlfn.UNIQUE(A1:A2)"
    assert "plain TEXTJOIN(1)" in _read_sheet_xml(path)
    _assert_valid_xldapr_archive(path, {"C2"})


def test_build_single_pass_workbook_normalizes_modern_and_dynamic_formulas(
    tmp_path: Path,
) -> None:
    path = tmp_path / "builder.xlsx"
    build_single_pass_workbook(
        filename=str(path),
        sheets=[
            {
                "name": "Summary",
                "headers": ["Key", "Value", "Tier", "Combined", "Filtered"],
                "rows": [
                    [
                        "A",
                        100,
                        '=IFS(B2>=100,"Top",TRUE,"Std")',
                        '=TEXTJOIN(" ",TRUE,A2,C2)',
                        "=FILTER(A2:A2,B2:B2>50)",
                    ]
                ],
            }
        ],
    )

    f_c2 = _find_cell_element(path, "C2").find(f"{{{_MAIN_NS}}}f")
    f_d2 = _find_cell_element(path, "D2").find(f"{{{_MAIN_NS}}}f")
    f_e2 = _find_cell_element(path, "E2").find(f"{{{_MAIN_NS}}}f")
    assert f_c2 is not None and f_c2.text == '_xlfn.IFS(B2>=100,"Top",TRUE,"Std")'
    assert f_d2 is not None and f_d2.text == '_xlfn.TEXTJOIN(" ",TRUE,A2,C2)'
    assert f_e2 is not None and f_e2.text == "_xlfn._xlws.FILTER(A2:A2,B2:B2>50)"
    _assert_valid_xldapr_archive(path, {"E2"})


# ---------------------------------------------------------------------------
# Metadata preservation & atomic save guardrails
# ---------------------------------------------------------------------------


def test_preserves_existing_metadata_xml_on_edit_and_merges_xldapr(
    tmp_path: Path,
) -> None:
    path = _create_empty_workbook(tmp_path, "existing_meta.xlsx")
    custom_metadata = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<metadata xmlns="{_MAIN_NS}">'
        '<metadataTypes count="1">'
        '<metadataType name="XLRICHVALUE" minSupportedVersion="120000"/>'
        "</metadataTypes>"
        '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>'
        "</metadata>"
    ).encode()

    # Inject existing xl/metadata.xml into the archive.
    with zipfile.ZipFile(path, "r") as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}
    entries["xl/metadata.xml"] = custom_metadata
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    # 1) Edit a non-dynamic cell: existing XLRICHVALUE metadata must remain intact.
    apply_formula(str(path), "Sheet1", "A1", "=SUM(B1:B2)")
    with zipfile.ZipFile(path, "r") as zf:
        assert "xl/metadata.xml" in zf.namelist()
        assert b"XLRICHVALUE" in zf.read("xl/metadata.xml")

    # 2) Add a dynamic array formula: XLRICHVALUE is preserved AND XLDAPR is merged at cm="2".
    apply_formula(str(path), "Sheet1", "C1", "=UNIQUE(A1:A3)")
    with zipfile.ZipFile(path, "r") as zf:
        md_bytes = zf.read("xl/metadata.xml")
        assert b"XLRICHVALUE" in md_bytes
        assert b"XLDAPR" in md_bytes
    assert _find_cell_element(path, "C1").get("cm") == "2"

    # 3) Round-trip edit preserves existing XLDAPR metadata verbatim without duplicating it.
    with workbook_session(path, mode="edit") as wb:
        wb["Sheet1"]["D1"] = "edited"
    with zipfile.ZipFile(path, "r") as zf:
        md_root = ET.fromstring(zf.read("xl/metadata.xml"))  # noqa: S314
        xldapr_types = [
            el
            for el in md_root.findall(
                f"{{{_MAIN_NS}}}metadataTypes/{{{_MAIN_NS}}}metadataType"
            )
            if el.get("name") == "XLDAPR"
        ]
        assert len(xldapr_types) == 1
    assert _find_cell_element(path, "C1").get("cm") == "2"


def test_atomic_save_enforces_max_file_size_after_metadata_injection(
    tmp_path: Path,
) -> None:
    target = tmp_path / "size_limit.xlsx"
    wb = openpyxl.Workbook()
    assert wb.active is not None
    wb.active["A1"] = "=_xlfn.UNIQUE(B1:B5)"

    with pytest.raises(ValidationError, match="exceeds maximum allowed size"):
        atomic_save(wb, target, max_file_size=100)
    wb.close()

    assert not target.exists()
    assert list(tmp_path.glob(".tmp_*")) == []


def test_apply_dynamic_array_metadata_detects_formula_across_chunk_boundary(
    tmp_path: Path,
) -> None:
    """Detect a dynamic array ``<f>`` tag even when it spans the 64 KiB read boundary."""
    from excel_mcp.core.ooxml_formulas import apply_dynamic_array_metadata

    path = _create_empty_workbook(tmp_path, "boundary.xlsx")
    prefix = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{_MAIN_NS}"><sheetData>'
    ).encode()
    row_open = b'<row r="1"><c r="A1" t="inlineStr"><is><t>'
    row_close = b"</t></is></c>"
    # Place `<f>` so `<` lands at byte 65535 and `f` lands at byte 65536.
    pad_len = 65535 - len(prefix) - len(row_open) - len(row_close) - len(b'<c r="B1">')
    assert pad_len > 0
    sheet_xml = (
        prefix
        + row_open
        + (b"x" * pad_len)
        + row_close
        + b'<c r="B1"><f>_xlfn.UNIQUE(A1:A3)</f></c></row></sheetData></worksheet>'
    )
    assert sheet_xml[65535:65537] == b"<f"

    with zipfile.ZipFile(path, "r") as zin:
        entries = {info.filename: zin.read(info.filename) for info in zin.infolist()}
    entries["xl/worksheets/sheet1.xml"] = sheet_xml
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    updated = apply_dynamic_array_metadata(path)
    assert updated is True
    _assert_valid_xldapr_archive(path, {"B1"})


def test_build_2000x15_memory_ceiling_streaming(tmp_path: Path) -> None:
    """Ensure streaming write-only build + verification stay well under 5 MiB peak RAM."""
    import gc
    import tracemalloc

    from excel_mcp.core.builder import build_single_pass_workbook

    headers = [f"Col{i}" for i in range(15)]
    rows = [
        [f"Cat{r % 10}", f"Sub{r % 5}", r * 1.5, r, f"item_{r}"]
        + [f"v{r}_{c}" for c in range(10)]
        for r in range(2000)
    ]

    for label, auto_totals in (("plain", False), ("totals", True)):
        target = tmp_path / f"mem_{label}.xlsx"
        sheets = [
            {
                "name": "Data",
                "headers": headers,
                "rows": rows,
                "auto_filter": True,
                "freeze_panes": "A2",
                "auto_totals": auto_totals,
            }
        ]
        gc.collect()
        tracemalloc.start()
        try:
            build_single_pass_workbook(str(target), sheets)
            _, peak_bytes = tracemalloc.get_traced_memory()
        finally:
            tracemalloc.stop()
        peak_mib = peak_bytes / (1024 * 1024)
        assert peak_mib < 5.0, (
            f"build_2000x15 ({label}) peak RAM {peak_mib:.2f} MiB exceeded 5.0 MiB ceiling"
        )
