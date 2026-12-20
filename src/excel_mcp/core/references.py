"""Unified formula and workbook metadata reference rewriter.

Centralizes sheet-prefix rewriting, relative formula translation, and
dimension-mutation shifting for formulas, defined names, tables, autofilters,
and merged cell ranges using openpyxl's Tokenizer and Translator.
"""

from __future__ import annotations

from collections.abc import Callable
import re
from typing import Any, Final, Literal

from openpyxl.formula.tokenizer import Token, Tokenizer, TokenizerError
from openpyxl.formula.translate import Translator, TranslatorError
from openpyxl.utils.cell import range_boundaries
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

from excel_mcp.utils.cell_utils import (
    MAX_EXCEL_COLS,
    MAX_EXCEL_ROWS,
    column_index_from_string,
    format_range_string,
    get_column_letter,
)

Dimension = Literal["row", "column"]
MutationAction = Literal["insert", "delete"]

_SIMPLE_SHEET_NAME_RE: Final[re.Pattern[str]] = re.compile(r"^[A-Za-z_][A-Za-z0-9_.]*$")
_A1_LIKE_NAME_RE: Final[re.Pattern[str]] = re.compile(r"^([A-Za-z]{1,3})([0-9]+)$")
_R1C1_LIKE_NAME_RE: Final[re.Pattern[str]] = re.compile(
    r"^[Rr][0-9]*[Cc][0-9]*$|^[RrCc]$"
)
_CELL_REF_RE: Final[re.Pattern[str]] = re.compile(
    r"^(\$?)([A-Za-z]{1,3})(\$?)([1-9][0-9]{0,6})$"
)
_ROW_RANGE_RE: Final[re.Pattern[str]] = re.compile(
    r"^(\$?)([1-9][0-9]{0,6}):(\$?)([1-9][0-9]{0,6})$"
)
_COL_RANGE_RE: Final[re.Pattern[str]] = re.compile(
    r"^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})$"
)
_REF_ERROR: Final[str] = "#REF!"


def _needs_quoting(name: str) -> bool:
    """Return True if an Excel worksheet name requires single-quote delimiters."""
    if not name or not _SIMPLE_SHEET_NAME_RE.fullmatch(name):
        return True
    if name.upper() in ("TRUE", "FALSE") or _R1C1_LIKE_NAME_RE.fullmatch(name):
        return True
    a1_match = _A1_LIKE_NAME_RE.fullmatch(name)
    if a1_match:
        col_str, row_str = a1_match.groups()
        if 1 <= int(row_str) <= MAX_EXCEL_ROWS:
            try:
                column_index_from_string(col_str)
                return True
            except ValueError:
                pass
    return False


def format_sheet_name(name: str) -> str:
    """Format a worksheet name for Excel formula syntax, quoting only when required."""
    if _needs_quoting(name):
        return f"'{name.replace(chr(39), chr(39) * 2)}'"
    return name


def unquote_sheet_name(raw: str) -> str:
    """Strip Excel single-quote delimiters and unescape doubled apostrophes."""
    if len(raw) >= 2 and raw[0] == "'" and raw[-1] == "'":
        return raw[1:-1].replace("''", "'")
    return raw


def _is_external_workbook_prefix(unquoted_prefix: str) -> bool:
    return "[" in unquoted_prefix and "]" in unquoted_prefix


def _rewrite_formula_tokens(formula: str, transform_range: Callable[[str], str]) -> str:
    """Apply transform_range to every OPERAND/RANGE token in an Excel formula."""
    if not formula.startswith("=") or len(formula) == 1:
        return formula
    try:
        tokens = Tokenizer(formula).items
    except TokenizerError:
        return formula
    if not tokens:
        return formula
    if tokens[0].type == Token.LITERAL:
        return str(tokens[0].value)

    out: list[str] = ["="]
    for token in tokens:
        val = str(token.value)
        if token.type == Token.OPERAND and token.subtype == Token.RANGE:
            out.append(transform_range(val))
        else:
            out.append(val)
    return "".join(out)


def _iter_defined_names(wb: Workbook) -> list[tuple[Any, str | None]]:
    items: list[tuple[Any, str | None]] = []
    for dn in wb.defined_names.values():
        local_id = getattr(dn, "localSheetId", None)
        scope = (
            wb.sheetnames[local_id]
            if isinstance(local_id, int) and 0 <= local_id < len(wb.sheetnames)
            else None
        )
        items.append((dn, scope))
    for ws in wb.worksheets:
        for dn in ws.defined_names.values():
            items.append((dn, ws.title))
    return items


def _rewrite_sheet_prefix(sheet_prefix: str, old_name: str, new_name: str) -> str:
    """Rewrite a single or 3D sheet prefix if it matches old_name (case-insensitive)."""
    unquoted = unquote_sheet_name(sheet_prefix)
    if _is_external_workbook_prefix(unquoted):
        return sheet_prefix

    old_lower = old_name.lower()
    if ":" in unquoted:
        s1, s2 = unquoted.split(":", 1)
        new_s1 = new_name if s1.lower() == old_lower else s1
        new_s2 = new_name if s2.lower() == old_lower else s2
        if new_s1 == s1 and new_s2 == s2:
            return sheet_prefix
        combined = f"{new_s1}:{new_s2}"
        if _needs_quoting(new_s1) or _needs_quoting(new_s2):
            return f"'{combined.replace(chr(39), chr(39) * 2)}'"
        return combined

    return (
        format_sheet_name(new_name) if unquoted.lower() == old_lower else sheet_prefix
    )


def rewrite_formula_sheet_rename(formula: str, old_name: str, new_name: str) -> str:
    """Rewrite worksheet references in an Excel formula without altering string literals."""

    def _transform(val: str) -> str:
        if "!" not in val:
            return val
        sheet_part, ref_part = val.rsplit("!", 1)
        return f"{_rewrite_sheet_prefix(sheet_part, old_name, new_name)}!{ref_part}"

    return _rewrite_formula_tokens(formula, _transform)


def rewrite_defined_name_sheet_rename(
    attr_text: str, old_name: str, new_name: str
) -> str:
    """Rewrite worksheet references in a DefinedName.attr_text expression."""
    if not attr_text:
        return attr_text
    has_eq = attr_text.startswith("=")
    rewritten = rewrite_formula_sheet_rename(
        attr_text if has_eq else f"={attr_text}", old_name, new_name
    )
    return rewritten if has_eq else rewritten[1:]


def rewrite_workbook_sheet_rename(wb: Workbook, old_name: str, new_name: str) -> None:
    """Rewrite all workbook formulas and defined names after renaming a worksheet."""
    for ws in wb.worksheets:
        for cell in ws._cells.values():
            val = cell.value
            if isinstance(val, str) and val.startswith("="):
                new_val = rewrite_formula_sheet_rename(val, old_name, new_name)
                if new_val != val:
                    cell.value = new_val
            elif isinstance(val, ArrayFormula) and isinstance(val.text, str):
                new_text = rewrite_formula_sheet_rename(val.text, old_name, new_name)
                if new_text != val.text:
                    val.text = new_text

    for dn, _scope in _iter_defined_names(wb):
        attr_text = getattr(dn, "attr_text", None)
        if isinstance(attr_text, str) and attr_text:
            new_attr = rewrite_defined_name_sheet_rename(attr_text, old_name, new_name)
            if new_attr != attr_text:
                dn.attr_text = new_attr


def _is_valid_translated_ref(bare_ref: str) -> bool:
    for part in bare_ref.split(":"):
        m = _CELL_REF_RE.fullmatch(part)
        if m:
            if not (1 <= int(m.group(4)) <= MAX_EXCEL_ROWS):
                return False
            try:
                column_index_from_string(m.group(2))
            except ValueError:
                return False
    rm = _ROW_RANGE_RE.fullmatch(bare_ref)
    if rm and not (
        1 <= int(rm.group(2)) <= MAX_EXCEL_ROWS
        and 1 <= int(rm.group(4)) <= MAX_EXCEL_ROWS
    ):
        return False
    cm = _COL_RANGE_RE.fullmatch(bare_ref)
    if cm:
        try:
            column_index_from_string(cm.group(2))
            column_index_from_string(cm.group(4))
        except ValueError:
            return False
    return True


def _translate_range_token(range_str: str, row_delta: int, col_delta: int) -> str:
    """Translate a single range operand using Translator with bounds and prefix safety."""
    _ws_part, bare_ref = Translator.strip_ws_name(range_str)
    if (
        ":" not in bare_ref
        and _CELL_REF_RE.fullmatch(bare_ref) is None
        and _ROW_RANGE_RE.fullmatch(bare_ref) is None
        and _COL_RANGE_RE.fullmatch(bare_ref) is None
    ):
        return range_str

    try:
        translated = str(Translator.translate_range(range_str, row_delta, col_delta))
    except (TranslatorError, ValueError):
        return _REF_ERROR

    _t_ws, t_bare = Translator.strip_ws_name(translated)
    return translated if _is_valid_translated_ref(t_bare) else _REF_ERROR


def translate_formula(
    formula: str, origin: str, row_delta: int = 0, col_delta: int = 0
) -> str:
    """Translate relative references in a formula by (row_delta, col_delta)."""
    if row_delta == 0 and col_delta == 0:
        return formula
    try:
        Translator(formula, origin=origin)
    except (TokenizerError, TranslatorError, ValueError):
        return formula
    return _rewrite_formula_tokens(
        formula, lambda val: _translate_range_token(val, row_delta, col_delta)
    )


def translate_cell_formula(
    value: Any, origin_row: int, origin_col: int, dest_row: int, dest_col: int
) -> Any:
    """Translate a cell value if it is a formula string or ArrayFormula."""
    row_delta = dest_row - origin_row
    col_delta = dest_col - origin_col
    if row_delta == 0 and col_delta == 0:
        return value
    origin = f"{get_column_letter(origin_col)}{origin_row}"
    if isinstance(value, str) and value.startswith("="):
        return translate_formula(
            value, origin=origin, row_delta=row_delta, col_delta=col_delta
        )
    if isinstance(value, ArrayFormula) and isinstance(value.text, str):
        new_text = translate_formula(
            value.text, origin=origin, row_delta=row_delta, col_delta=col_delta
        )
        new_ref = (
            f"{get_column_letter(dest_col)}{dest_row}"
            if isinstance(value.ref, str) and value.ref == origin
            else value.ref
        )
        return ArrayFormula(ref=new_ref, text=new_text)
    return value


def _shift_single_index(
    pos: int, idx: int, amount: int, action: MutationAction, max_limit: int
) -> int | None:
    if action == "insert":
        if pos >= idx:
            return pos + amount if pos + amount <= max_limit else None
        return pos
    del_end = idx + amount - 1
    if pos < idx:
        return pos
    return None if pos <= del_end else pos - amount


def _shift_interval(
    start: int,
    end: int,
    idx: int,
    amount: int,
    action: MutationAction,
    max_limit: int,
) -> tuple[int, int] | None:
    lo, hi = (start, end) if start <= end else (end, start)
    if action == "insert":
        if idx <= lo:
            new_lo, new_hi = lo + amount, hi + amount
        elif idx <= hi:
            new_lo, new_hi = lo, hi + amount
        else:
            new_lo, new_hi = lo, hi
        if new_lo > max_limit or new_hi > max_limit:
            return None
        return (new_lo, new_hi) if start <= end else (new_hi, new_lo)

    del_end = idx + amount - 1
    if del_end < lo:
        new_lo, new_hi = lo - amount, hi - amount
    elif idx > hi:
        new_lo, new_hi = lo, hi
    elif idx <= lo and del_end >= hi:
        return None
    else:
        new_lo = idx if lo >= idx else lo
        new_hi = (idx - 1) if hi <= del_end else (hi - amount)
        if new_lo > new_hi:
            return None
    return (new_lo, new_hi) if start <= end else (new_hi, new_lo)


def _sheet_prefix_matches(
    ws_part: str, target_sheet: str, current_sheet: str | None
) -> bool:
    if not ws_part:
        return (
            current_sheet is not None and current_sheet.lower() == target_sheet.lower()
        )
    unquoted = unquote_sheet_name(ws_part[:-1])
    if _is_external_workbook_prefix(unquoted):
        return False
    target_lower = target_sheet.lower()
    if ":" in unquoted:
        s1, s2 = unquoted.split(":", 1)
        return s1.lower() == target_lower or s2.lower() == target_lower
    return unquoted.lower() == target_lower


def _shift_range_token(
    token_value: str,
    target_sheet: str,
    current_sheet: str | None,
    dimension: Dimension,
    idx: int,
    amount: int,
    action: MutationAction,
) -> str:
    ws_part, bare = Translator.strip_ws_name(token_value)
    if not _sheet_prefix_matches(ws_part, target_sheet, current_sheet):
        return token_value

    row_range = _ROW_RANGE_RE.fullmatch(bare)
    if row_range:
        if dimension != "row":
            return token_value
        a1, r1, a2, r2 = row_range.groups()
        shifted = _shift_interval(int(r1), int(r2), idx, amount, action, MAX_EXCEL_ROWS)
        return (
            _REF_ERROR
            if shifted is None
            else f"{ws_part}{a1}{shifted[0]}:{a2}{shifted[1]}"
        )

    col_range = _COL_RANGE_RE.fullmatch(bare)
    if col_range:
        if dimension != "column":
            return token_value
        a1, c1_s, a2, c2_s = col_range.groups()
        try:
            c1, c2 = column_index_from_string(c1_s), column_index_from_string(c2_s)
        except ValueError:
            return token_value
        shifted = _shift_interval(c1, c2, idx, amount, action, MAX_EXCEL_COLS)
        if shifted is None:
            return _REF_ERROR
        return f"{ws_part}{a1}{get_column_letter(shifted[0])}:{a2}{get_column_letter(shifted[1])}"

    if ":" in bare:
        parts = bare.split(":")
        if len(parts) == 2:
            m1, m2 = _CELL_REF_RE.fullmatch(parts[0]), _CELL_REF_RE.fullmatch(parts[1])
            if m1 and m2:
                c1a, c1s, r1a, r1s = m1.groups()
                c2a, c2s, r2a, r2s = m2.groups()
                if dimension == "row":
                    shifted = _shift_interval(
                        int(r1s), int(r2s), idx, amount, action, MAX_EXCEL_ROWS
                    )
                    if shifted is None:
                        return _REF_ERROR
                    return f"{ws_part}{c1a}{c1s}{r1a}{shifted[0]}:{c2a}{c2s}{r2a}{shifted[1]}"
                try:
                    c1, c2 = (
                        column_index_from_string(c1s),
                        column_index_from_string(c2s),
                    )
                except ValueError:
                    return token_value
                shifted = _shift_interval(c1, c2, idx, amount, action, MAX_EXCEL_COLS)
                if shifted is None:
                    return _REF_ERROR
                return (
                    f"{ws_part}{c1a}{get_column_letter(shifted[0])}{r1a}{r1s}:"
                    f"{c2a}{get_column_letter(shifted[1])}{r2a}{r2s}"
                )
        return token_value

    cell_match = _CELL_REF_RE.fullmatch(bare)
    if not cell_match:
        return token_value
    ca, cs, ra, rs = cell_match.groups()
    if dimension == "row":
        nr = _shift_single_index(int(rs), idx, amount, action, MAX_EXCEL_ROWS)
        return _REF_ERROR if nr is None else f"{ws_part}{ca}{cs}{ra}{nr}"
    try:
        col_idx = column_index_from_string(cs)
    except ValueError:
        return token_value
    nc = _shift_single_index(col_idx, idx, amount, action, MAX_EXCEL_COLS)
    return _REF_ERROR if nc is None else f"{ws_part}{ca}{get_column_letter(nc)}{ra}{rs}"


def shift_formula_for_dimension(
    formula: str,
    target_sheet: str,
    current_sheet: str | None,
    dimension: Dimension,
    idx: int,
    amount: int,
    action: MutationAction,
) -> str:
    """Shift cell/range references in a formula after a row or column insert/delete."""
    return _rewrite_formula_tokens(
        formula,
        lambda val: _shift_range_token(
            val, target_sheet, current_sheet, dimension, idx, amount, action
        ),
    )


def _shift_bounds(
    min_row: int,
    min_col: int,
    max_row: int,
    max_col: int,
    dimension: Dimension,
    idx: int,
    amount: int,
    action: MutationAction,
) -> tuple[int, int, int, int] | None:
    if dimension == "row":
        shifted = _shift_interval(min_row, max_row, idx, amount, action, MAX_EXCEL_ROWS)
        return None if shifted is None else (shifted[0], min_col, shifted[1], max_col)
    shifted = _shift_interval(min_col, max_col, idx, amount, action, MAX_EXCEL_COLS)
    return None if shifted is None else (min_row, shifted[0], max_row, shifted[1])


def _shift_ref_string(
    ref: str, dimension: Dimension, idx: int, amount: int, action: MutationAction
) -> str | None:
    try:
        c1, r1, c2, r2 = range_boundaries(ref)
    except ValueError:
        return ref
    if c1 is None or r1 is None or c2 is None or r2 is None:
        return ref
    shifted = _shift_bounds(r1, c1, r2, c2, dimension, idx, amount, action)
    if shifted is None:
        return None
    nr1, nc1, nr2, nc2 = shifted
    if nr1 == nr2 and nc1 == nc2 and ":" not in ref:
        return f"{get_column_letter(nc1)}{nr1}"
    return format_range_string(nr1, nc1, nr2, nc2)


def capture_and_unmerge_cells(ws: Worksheet) -> list[tuple[int, int, int, int]]:
    """Capture merged cell bounds and unmerge them before openpyxl row/col mutations."""
    saved: list[tuple[int, int, int, int]] = [
        (rng.min_row, rng.min_col, rng.max_row, rng.max_col)
        for rng in list(ws.merged_cells.ranges)
    ]
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))
    return saved


def _shift_worksheet_tables(
    ws: Worksheet, dimension: Dimension, idx: int, amount: int, action: MutationAction
) -> None:
    for table in list(ws.tables.values()):
        if not table.ref:
            continue
        c1, r1, c2, r2 = range_boundaries(table.ref)
        if c1 is None or r1 is None or c2 is None or r2 is None:
            continue
        old_cols = c2 - c1 + 1
        shifted = _shift_bounds(r1, c1, r2, c2, dimension, idx, amount, action)
        if shifted is None:
            del ws.tables[table.name]
            continue
        nr1, nc1, nr2, nc2 = shifted
        new_ref = format_range_string(nr1, nc1, nr2, nc2)
        table.ref = new_ref
        if table.autoFilter is not None and table.autoFilter.ref:
            table.autoFilter.ref = new_ref
        if (nc2 - nc1 + 1) != old_cols:
            table.tableColumns = []


def shift_workbook_for_dimension_mutation(
    wb: Workbook,
    target_ws: Worksheet,
    dimension: Dimension,
    idx: int,
    amount: int,
    action: MutationAction,
    saved_merges: list[tuple[int, int, int, int]],
) -> None:
    """Shift workbook formulas, defined names, tables, autofilters, and merged cells."""
    target_title = target_ws.title

    for ws in wb.worksheets:
        for cell in ws._cells.values():
            val = cell.value
            if isinstance(val, str) and val.startswith("="):
                new_val = shift_formula_for_dimension(
                    val, target_title, ws.title, dimension, idx, amount, action
                )
                if new_val != val:
                    cell.value = new_val
            elif isinstance(val, ArrayFormula) and isinstance(val.text, str):
                new_text = shift_formula_for_dimension(
                    val.text, target_title, ws.title, dimension, idx, amount, action
                )
                if new_text != val.text:
                    val.text = new_text
                if ws is target_ws and isinstance(val.ref, str) and val.ref:
                    shifted_ref = _shift_ref_string(
                        val.ref, dimension, idx, amount, action
                    )
                    if shifted_ref is not None:
                        val.ref = shifted_ref

    for dn, scope_sheet in _iter_defined_names(wb):
        attr_text = getattr(dn, "attr_text", None)
        if isinstance(attr_text, str) and attr_text:
            has_eq = attr_text.startswith("=")
            shifted = shift_formula_for_dimension(
                attr_text if has_eq else f"={attr_text}",
                target_title,
                scope_sheet,
                dimension,
                idx,
                amount,
                action,
            )
            new_attr = shifted if has_eq else shifted[1:]
            if new_attr != attr_text:
                dn.attr_text = new_attr

    _shift_worksheet_tables(target_ws, dimension, idx, amount, action)

    if target_ws.auto_filter is not None and target_ws.auto_filter.ref:
        target_ws.auto_filter.ref = _shift_ref_string(
            target_ws.auto_filter.ref, dimension, idx, amount, action
        )

    for r1, c1, r2, c2 in saved_merges:
        shifted_merge = _shift_bounds(r1, c1, r2, c2, dimension, idx, amount, action)
        if shifted_merge is not None:
            nr1, nc1, nr2, nc2 = shifted_merge
            if nr2 > nr1 or nc2 > nc1:
                target_ws.merge_cells(
                    start_row=nr1, start_column=nc1, end_row=nr2, end_column=nc2
                )
