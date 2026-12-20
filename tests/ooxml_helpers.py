"""Shared OOXML XML inspection helpers for verifying serialized .xlsx packages."""

from __future__ import annotations

from pathlib import Path
import xml.etree.ElementTree as ET
import zipfile


OOXML_NS: dict[str, str] = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}


class OoxmlPackage:
    """Inspect serialized OOXML XML parts inside an .xlsx archive."""

    def __init__(self, path: str | Path) -> None:
        self.path = Path(path)

    def namelist(self) -> list[str]:
        """Return normalized archive member names."""
        with zipfile.ZipFile(self.path, "r") as zf:
            return [name.lstrip("/") for name in zf.namelist()]

    def has_part(self, member: str) -> bool:
        """Return True if the archive contains ``member``."""
        target = member.lstrip("/")
        return target in self.namelist()

    def read_xml(self, member: str) -> ET.Element:
        """Read and parse an XML member from the .xlsx ZIP package."""
        target = member.lstrip("/")
        with zipfile.ZipFile(self.path, "r") as zf:
            data = zf.read(target)
        return ET.fromstring(data)  # noqa: S314

    def assert_well_formed(self) -> None:
        """Assert ZIP integrity and XML well-formedness across all XML/rels members."""
        with zipfile.ZipFile(self.path, "r") as zf:
            assert zf.testzip() is None
            for name in zf.namelist():
                lower = name.lstrip("/").lower()
                if lower.endswith(".xml") or lower.endswith(".rels"):
                    ET.fromstring(zf.read(name))  # noqa: S314

    def content_types_xml(self) -> ET.Element:
        """Parse ``[Content_Types].xml``."""
        return self.read_xml("[Content_Types].xml")

    def workbook_xml(self) -> ET.Element:
        """Parse ``xl/workbook.xml``."""
        return self.read_xml("xl/workbook.xml")

    def styles_xml(self) -> ET.Element:
        """Parse ``xl/styles.xml``."""
        return self.read_xml("xl/styles.xml")

    def defined_names(self) -> dict[str, str]:
        """Return a mapping of workbook definedName names to their formula text."""
        wb_xml = self.workbook_xml()
        result: dict[str, str] = {}
        for elem in wb_xml.findall("main:definedNames/main:definedName", OOXML_NS):
            name = elem.attrib.get("name", "")
            result[name] = (elem.text or "").strip()
        return result

    def worksheet_part(self, sheet: int | str = 1) -> str:
        """Resolve a 1-based sheet index or sheet name to its archive member path."""
        if isinstance(sheet, int):
            return f"xl/worksheets/sheet{sheet}.xml"

        wb_xml = self.workbook_xml()
        rel_id: str | None = None
        rel_attr = f"{{{OOXML_NS['r']}}}id"
        for elem in wb_xml.findall("main:sheets/main:sheet", OOXML_NS):
            if elem.attrib.get("name") == sheet:
                rel_id = elem.attrib.get(rel_attr)
                break
        if rel_id is None:
            raise KeyError(f"Worksheet '{sheet}' not found in xl/workbook.xml")

        rels_xml = self.read_xml("xl/_rels/workbook.xml.rels")
        for rel in rels_xml.findall("rel:Relationship", OOXML_NS):
            if rel.attrib.get("Id") == rel_id:
                target = rel.attrib["Target"].lstrip("/")
                if not target.startswith("xl/"):
                    target = f"xl/{target}"
                return target
        raise KeyError(f"Relationship '{rel_id}' for sheet '{sheet}' not found")

    def worksheet_xml(self, sheet: int | str = 1) -> ET.Element:
        """Parse the worksheet XML for a 1-based sheet index or sheet name."""
        return self.read_xml(self.worksheet_part(sheet))

    def chart_parts(self) -> list[str]:
        """Return sorted chart XML part paths (``xl/charts/chart*.xml``)."""
        return sorted(
            name
            for name in self.namelist()
            if name.startswith("xl/charts/chart") and name.endswith(".xml")
        )

    def chart_xml(self, index: int = 0) -> ET.Element:
        """Parse the chart XML at ``index``."""
        parts = self.chart_parts()
        if not parts:
            raise KeyError(f"No chart XML parts found in {self.path}")
        return self.read_xml(parts[index])

    def table_parts(self) -> list[str]:
        """Return sorted table XML part paths (``xl/tables/table*.xml``)."""
        return sorted(
            name
            for name in self.namelist()
            if name.startswith("xl/tables/table") and name.endswith(".xml")
        )

    def table_xml(self, index: int = 0) -> ET.Element:
        """Parse the table XML at ``index``."""
        parts = self.table_parts()
        if not parts:
            raise KeyError(f"No table XML parts found in {self.path}")
        return self.read_xml(parts[index])

    @staticmethod
    def find(elem: ET.Element, path: str) -> ET.Element | None:
        """Find first matching descendant using standard OOXML namespaces."""
        return elem.find(path, OOXML_NS)

    @staticmethod
    def findall(elem: ET.Element, path: str) -> list[ET.Element]:
        """Find all matching descendants using standard OOXML namespaces."""
        return elem.findall(path, OOXML_NS)
