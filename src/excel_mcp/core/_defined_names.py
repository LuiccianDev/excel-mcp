"""Helpers for inspecting and synchronizing Excel defined names (named ranges)."""

from __future__ import annotations

import re
from typing import TYPE_CHECKING

from excel_mcp.utils.cell_utils import validate_cell_reference

if TYPE_CHECKING:
    from openpyxl import Workbook

_SIMPLE_SHEET_NAME_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_.]*$")
_R1C1_LIKE_RE = re.compile(r"^(?:[Rr][0-9]*[Cc][0-9]*|[RrCc])$")
_RESERVED_SHEET_LITERALS = frozenset({"true", "false"})

# Single-pass tokenizer for Excel formula references:
# 1. Double-quoted string literals (preserved verbatim)
# 2. Quoted sheet references: 'Sheet Name'! or 'Sheet 1:Sheet 2'! (excluding external [Book] refs)
# 3. Unquoted 3D sheet references: Sheet1:Sheet2!
# 4. Unquoted single sheet references: Sheet1!
_FORMULA_SHEET_TOKEN_RE = re.compile(
    r'(?P<string>"(?:[^"]|"")*")'
    r"|(?P<quoted>(?<!\])'(?P<qname>(?:[^']|'')*)'!)"
    r"|(?P<unquoted3d>(?<![A-Za-z0-9_.\]'\"])(?P<u3left>[A-Za-z0-9_.]+):(?P<u3right>[A-Za-z0-9_.]+)!)"
    r"|(?P<unquoted>(?<![A-Za-z0-9_.\]'\"])(?P<uname>[A-Za-z0-9_.]+)!)"
)


def _needs_quoting(sheet_name: str) -> bool:
    """Return True when Excel requires single quotes around a sheet name in formulas."""
    if not _SIMPLE_SHEET_NAME_RE.match(sheet_name):
        return True
    if sheet_name.casefold() in _RESERVED_SHEET_LITERALS:
        return True
    if _R1C1_LIKE_RE.match(sheet_name):
        return True
    return validate_cell_reference(sheet_name)


def format_sheet_ref(sheet_name: str) -> str:
    """Format a worksheet name for use before '!' in an Excel formula."""
    if _needs_quoting(sheet_name):
        escaped = sheet_name.replace("'", "''")
        return f"'{escaped}'"
    return sheet_name


def _format_3d_sheet_ref(left: str, right: str) -> str:
    """Format a 3D worksheet range (Left:Right) for use before '!' in an Excel formula."""
    if _needs_quoting(left) or _needs_quoting(right):
        escaped_left = left.replace("'", "''")
        escaped_right = right.replace("'", "''")
        return f"'{escaped_left}:{escaped_right}'"
    return f"{left}:{right}"


def _is_builtin_defined_name(name: str) -> bool:
    """Return True for built-in Excel defined names such as _xlnm.Print_Area."""
    return name.casefold().startswith("_xlnm.")


def list_defined_names(wb: Workbook) -> list[dict[str, str]]:
    """Collect workbook-scoped and sheet-scoped defined names from an open workbook."""
    entries: list[dict[str, str]] = []
    seen: set[tuple[str, str]] = set()
    sheetnames = wb.sheetnames

    for dn in wb.defined_names.values():
        local_id = dn.localSheetId
        if local_id is not None and 0 <= local_id < len(sheetnames):
            scope = sheetnames[local_id]
        else:
            scope = "workbook"
        key = (dn.name, scope)
        if key in seen:
            continue
        seen.add(key)
        entries.append(
            {
                "name": dn.name,
                "scope": scope,
                "formula": dn.attr_text or "",
            }
        )

    for sheet_name in sheetnames:
        ws = wb[sheet_name]
        ws_names = getattr(ws, "defined_names", None)
        if not ws_names:
            continue
        for dn in ws_names.values():
            key = (dn.name, sheet_name)
            if key in seen:
                continue
            seen.add(key)
            entries.append(
                {
                    "name": dn.name,
                    "scope": sheet_name,
                    "formula": dn.attr_text or "",
                }
            )

    return entries


def get_defined_name_set(wb: Workbook) -> set[str]:
    """Return all workbook-scoped and sheet-scoped defined names (casefolded)."""
    names: set[str] = {
        dn.name.casefold() for dn in wb.defined_names.values() if dn.name
    }
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        ws_names = getattr(ws, "defined_names", None)
        if ws_names:
            names.update(dn.name.casefold() for dn in ws_names.values() if dn.name)
    return names


def rewrite_sheet_references_in_formula(
    formula: str, old_name: str, new_name: str
) -> str:
    """Rewrite sheet-qualified references to old_name within an Excel formula string."""
    target = old_name.casefold()

    def _replace(match: re.Match[str]) -> str:
        if match.group("string") is not None:
            return match.group(0)

        qname = match.group("qname")
        if qname is not None:
            unescaped = qname.replace("''", "'")
            # Skip external workbook references like '[Book.xlsx]Sheet1'!
            if unescaped.startswith("["):
                return match.group(0)
            if unescaped.casefold() == target:
                return f"{format_sheet_ref(new_name)}!"
            if ":" in unescaped:
                left, right = unescaped.split(":", 1)
                new_left = new_name if left.casefold() == target else left
                new_right = new_name if right.casefold() == target else right
                if new_left != left or new_right != right:
                    return f"{_format_3d_sheet_ref(new_left, new_right)}!"
            return match.group(0)

        u3left = match.group("u3left")
        u3right = match.group("u3right")
        if u3left is not None and u3right is not None:
            new_left = new_name if u3left.casefold() == target else u3left
            new_right = new_name if u3right.casefold() == target else u3right
            if new_left != u3left or new_right != u3right:
                return f"{_format_3d_sheet_ref(new_left, new_right)}!"
            return match.group(0)

        uname = match.group("uname")
        if uname is not None and uname.casefold() == target:
            return f"{format_sheet_ref(new_name)}!"

        return match.group(0)

    return _FORMULA_SHEET_TOKEN_RE.sub(_replace, formula)


def formula_references_sheet(formula: str, sheet_name: str) -> bool:
    """Return True if an Excel formula contains a reference to sheet_name."""
    target = sheet_name.casefold()

    for match in _FORMULA_SHEET_TOKEN_RE.finditer(formula):
        if match.group("string") is not None:
            continue

        qname = match.group("qname")
        if qname is not None:
            unescaped = qname.replace("''", "'")
            if unescaped.startswith("["):
                continue
            if unescaped.casefold() == target:
                return True
            if ":" in unescaped:
                left, right = unescaped.split(":", 1)
                if left.casefold() == target or right.casefold() == target:
                    return True
            continue

        u3left = match.group("u3left")
        u3right = match.group("u3right")
        if u3left is not None and u3right is not None:
            if u3left.casefold() == target or u3right.casefold() == target:
                return True
            continue

        uname = match.group("uname")
        if uname is not None and uname.casefold() == target:
            return True

    return False


def sync_defined_names_on_rename(wb: Workbook, old_name: str, new_name: str) -> None:
    """Rewrite references to old_name across workbook-scoped and sheet-scoped defined names."""
    for dn in wb.defined_names.values():
        if dn.attr_text:
            dn.attr_text = rewrite_sheet_references_in_formula(
                dn.attr_text, old_name, new_name
            )

    for ws in wb.worksheets:
        for dn in ws.defined_names.values():
            if dn.attr_text:
                dn.attr_text = rewrite_sheet_references_in_formula(
                    dn.attr_text, old_name, new_name
                )


def sync_defined_names_on_delete(
    wb: Workbook,
    deleted_sheet_name: str,
    deleted_idx: int,
    deleted_sheet_defined_names: list[str] | None = None,
) -> list[str]:
    """Synchronize defined names after a worksheet has been deleted from wb.

    - Records sheet-scoped names that belonged to the deleted worksheet.
    - Removes any legacy wb.defined_names entries whose localSheetId matched deleted_idx.
    - Shifts localSheetId for remaining sheet-scoped defined names.
    - Removes non-built-in defined names whose formula targets the deleted sheet.
    - Preserves built-in _xlnm.* defined names on remaining worksheets.
    """
    removed: list[str] = list(deleted_sheet_defined_names or [])

    for key, dn in list(wb.defined_names.items()):
        if dn.localSheetId is not None:
            if dn.localSheetId == deleted_idx:
                del wb.defined_names[key]
                if not _is_builtin_defined_name(dn.name):
                    removed.append(dn.name)
                continue
            if dn.localSheetId > deleted_idx:
                dn.localSheetId -= 1

        if (
            not _is_builtin_defined_name(dn.name)
            and dn.attr_text
            and formula_references_sheet(dn.attr_text, deleted_sheet_name)
        ):
            del wb.defined_names[key]
            removed.append(dn.name)

    for idx, ws in enumerate(wb.worksheets):
        for key, dn in list(ws.defined_names.items()):
            if (
                not _is_builtin_defined_name(dn.name)
                and dn.attr_text
                and formula_references_sheet(dn.attr_text, deleted_sheet_name)
            ):
                del ws.defined_names[key]
                removed.append(dn.name)
                continue
            dn.localSheetId = idx

    return removed
