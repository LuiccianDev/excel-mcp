from dataclasses import dataclass
import re
from typing import Any, Final

FORMULA_PREFIX: Final[str] = "="
MAX_FORMULA_LENGTH: Final[int] = 8192  # Excel hard formula length limit

DANGEROUS_FUNCTIONS: Final[frozenset[str]] = frozenset(
    {
        "CALL",
        "EXEC",
        "RUN",
        "SYSTEM",
        "SHELL",
        "EVAL",
        "EVALUATE",
        "REGISTER.ID",
        "XLM.CALL",
        "XLM.EXEC",
        "XLM.RUN",
        "REGISTER",
        "CALL.LIBRARY",
        "VBA.CALL",
        "SQL.REQUEST",
        "PY",
        "FOPEN",
        "FWRITE",
        "FWRITELN",
        "FREAD",
        "FREADLN",
        "FCLOSE",
        "FDELETE",
        "FILES",
        "FILE.DELETE",
        "GET.WORKSPACE",
        "GET.DOCUMENT",
        "GET.WORKBOOK",
        "GET.CELL",
        "GET.NAME",
    }
)
_UNSAFE_FUNCTIONS: Final[frozenset[str]] = frozenset(
    {
        "INDIRECT",
        "HYPERLINK",
        "WEBSERVICE",
        "DGET",
        "RTD",
        "IMAGE",
        "IMPORTXML",
        "IMPORTDATA",
        "IMPORTFEED",
        "IMPORTHTML",
        "IMPORTRANGE",
        "FILTERXML",
        "COPILOT",
        "TRANSLATE",
        "DETECTLANGUAGE",
        "STOCKHISTORY",
        "INFO",
        "CELL",
        "EUROCONVERT",
        "CUBEKPIMEMBER",
        "CUBEMEMBER",
        "CUBEMEMBERPROPERTY",
        "CUBERANKEDMEMBER",
        "CUBESET",
        "CUBESETCOUNT",
        "CUBEVALUE",
    }
)
_DANGEROUS_OR_UNSAFE_FUNCTIONS: Final[frozenset[str]] = (
    DANGEROUS_FUNCTIONS | _UNSAFE_FUNCTIONS
)

_UNC_EXFILTRATION_PATTERNS: Final[tuple[str, ...]] = (
    r"\\\\[^\\\s]+",
    r"(?:^|['\"(\[\s,=+\-@])(?:\\/|/\\|//)[a-z0-9_.\-]+",
)
_URL_EXFILTRATION_PATTERNS: Final[tuple[str, ...]] = (
    r"\b(?:http|https|ftp|ftps|smb|dav|davs|ldap|ldaps)://",
    r"\bfile://",
    r"\b(?:ms-excel|ms-word|ms-powerpoint|ms-access|ms-visio|ms-outlook|mhtml|mailto):",
    *_UNC_EXFILTRATION_PATTERNS,
)
_SCRIPT_CODE_PATTERNS: Final[tuple[str, ...]] = (
    r"<script",
    r"document\.write",
    r"eval\s*\(",
    r"__import__",
    r"\bos\.",
    r"subprocess",
    r"sys\.exit",
    r"open\s*\(",
)
_DDE_PATTERNS: Final[tuple[str, ...]] = (
    r"\bcmd\|",
    r"\bpowershell\|",
    r"\|\s*['\"]",
    r"\|[^|]*!",
)
INJECTION_PATTERNS: Final[list[str]] = [
    *_URL_EXFILTRATION_PATTERNS,
    *_SCRIPT_CODE_PATTERNS,
    *_DDE_PATTERNS,
]
_COMPILED_INJECTION_PATTERNS: Final[tuple[re.Pattern[str], ...]] = tuple(
    re.compile(pattern) for pattern in INJECTION_PATTERNS
)
_COMPILED_URL_PATTERNS: Final[tuple[re.Pattern[str], ...]] = tuple(
    re.compile(pattern, re.IGNORECASE) for pattern in _URL_EXFILTRATION_PATTERNS
)
_EXTERNAL_WORKBOOK_REF_RE: Final[re.Pattern[str]] = re.compile(
    r"'(?:[^'\[\]\r\n]|'')*\[[^\[\]\r\n]+\](?:[^'\[\]\r\n]|'')*'!|\[[^\[\]\r\n]+\][A-Za-z0-9_.]*!"
)
_COMPILED_URL_EXFILTRATION_PATTERNS: Final[tuple[re.Pattern[str], ...]] = tuple(
    re.compile(pattern) for pattern in _URL_EXFILTRATION_PATTERNS
)
_COMPILED_NON_LITERAL_INJECTION_PATTERNS: Final[tuple[re.Pattern[str], ...]] = tuple(
    re.compile(pattern) for pattern in (*_SCRIPT_CODE_PATTERNS, *_DDE_PATTERNS)
)
_COMPILED_UNC_PATTERNS: Final[tuple[re.Pattern[str], ...]] = tuple(
    re.compile(pattern, re.IGNORECASE) for pattern in _UNC_EXFILTRATION_PATTERNS
)
_OOXML_FUNC_PREFIX_RE: Final[re.Pattern[str]] = re.compile(
    r"^(?:_?(?:XLFN|XLWS|XLPM|XLETA|XLL|XLUDF)\.)+"
)
_EXTERNAL_ADDIN_PREFIX_RE: Final[re.Pattern[str]] = re.compile(
    r"(?:^|\.)_?(?:XLL|XLUDF)\."
)
_FUNC_CALL_RE: Final[re.Pattern[str]] = re.compile(r"([A-Z_][A-Z0-9_.]*)\s*\(")
_STRICT_FUNC_CALL_RE: Final[re.Pattern[str]] = re.compile(
    r"(?<![A-Za-z0-9_])([A-Za-z_][A-Za-z0-9_.]*)\("
)
_OPERATOR_BOUND_FUNC_CALL_RE: Final[re.Pattern[str]] = re.compile(
    r"(?:^|[+\-*/^&=(,;<>@])\s*([A-Za-z_][A-Za-z0-9_.]*)\s*\("
)
_PREFIXED_FUNC_CALL_RE: Final[re.Pattern[str]] = re.compile(
    r"^[+\-@]\s*(?:[A-Za-z_][A-Za-z0-9_.]*\(|[0-9A-Za-z_.$:]+\s*[+\-*/^&<>]\s*[A-Za-z_][A-Za-z0-9_.]*\()"
)
_PREFIXED_DDE_RE: Final[re.Pattern[str]] = re.compile(
    r"^[+\-@](?:[^|]*\|[^!]*!|[^\r\n]*\|\s*['\"]|\s*(?:cmd|powershell|msexc)\s*\|)",
    re.IGNORECASE,
)


def _strip_ooxml_func_prefix(func_name: str) -> str:
    return _OOXML_FUNC_PREFIX_RE.sub("", func_name.upper())


def mask_formula_string_literals(expr: str) -> str:
    """Replace closed double-quoted Excel string literals with empty quotes ("").

    Handles escaped double quotes (``""``) inside string literals. Unterminated
    quoted tails are preserved unmasked so security patterns still inspect them.
    """
    if '"' not in expr:
        return expr

    result: list[str] = []
    idx = 0
    length = len(expr)

    while idx < length:
        ch = expr[idx]
        if ch != '"':
            result.append(ch)
            idx += 1
            continue

        scan = idx + 1
        closed = False
        while scan < length:
            if expr[scan] == '"':
                if scan + 1 < length and expr[scan + 1] == '"':
                    scan += 2
                    continue
                closed = True
                scan += 1
                break
            scan += 1

        if closed:
            result.append('""')
            idx = scan
        else:
            result.append(expr[idx:])
            break

    return "".join(result)


_strip_string_literals = mask_formula_string_literals


def _has_external_workbook_reference(expr: str) -> bool:
    return (
        _EXTERNAL_WORKBOOK_REF_RE.search(mask_formula_string_literals(expr)) is not None
    )


def _has_balanced_parentheses(expr: str) -> tuple[bool, str]:
    open_count = 0
    close_count = 0
    depth = 0
    went_negative = False
    in_string = False
    idx = 0
    length = len(expr)

    while idx < length:
        ch = expr[idx]
        if ch == '"':
            if in_string and idx + 1 < length and expr[idx + 1] == '"':
                idx += 2
                continue
            in_string = not in_string
        elif not in_string:
            if ch == "(":
                open_count += 1
                depth += 1
            elif ch == ")":
                close_count += 1
                depth -= 1
                if depth < 0:
                    went_negative = True
        idx += 1

    if in_string:
        return False, "Unclosed string literal in formula"
    if open_count != close_count:
        return False, f"Unbalanced parentheses: {open_count} open, {close_count} close"
    if went_negative:
        return False, "Unmatched closing parenthesis (unbalanced parentheses)"
    return True, ""


def validate_formula(formula: str) -> tuple[bool, str]:
    if not formula.startswith("="):
        return False, "Formula must start with '='"
    ok, msg = validate_formula_secure(formula)
    if not ok:
        return False, msg
    return True, "Formula is valid"


def validate_formula_secure(formula: str) -> tuple[bool, str]:
    """Comprehensive security validation for Excel formulas."""
    normalized = formula.strip()
    if not normalized:
        return False, "Formula cannot be empty"
    if not normalized.startswith("="):
        normalized = "=" + normalized
    if not normalized[1:].strip():
        return False, "Formula cannot be empty"

    unquoted = mask_formula_string_literals(normalized)

    raw_functions = set(_FUNC_CALL_RE.findall(unquoted.upper()))
    external_addins = sorted(
        name for name in raw_functions if _EXTERNAL_ADDIN_PREFIX_RE.search(name)
    )
    if external_addins:
        return (
            False,
            f"Dangerous external add-in/UDF function detected: {external_addins[0]}",
        )

    functions_found = raw_functions | {
        _strip_ooxml_func_prefix(name) for name in raw_functions
    }

    dangerous_found = functions_found.intersection(DANGEROUS_FUNCTIONS)
    if dangerous_found:
        return False, f"Dangerous functions detected: {dangerous_found}"

    unsafe_found = functions_found.intersection(_UNSAFE_FUNCTIONS) | {
        name for name in functions_found if name.startswith("CUBE")
    }
    if unsafe_found:
        return False, f"Unsafe function: {sorted(unsafe_found)[0]}"

    if _has_external_workbook_reference(normalized):
        return False, "External workbook reference detected"

    formula_lower = normalized.lower()
    for pattern in _COMPILED_URL_EXFILTRATION_PATTERNS:
        if pattern.search(formula_lower):
            return False, "Suspicious pattern detected (potential injection)"

    unquoted_lower = unquoted.lower()
    for pattern in _COMPILED_NON_LITERAL_INJECTION_PATTERNS:
        if pattern.search(unquoted_lower):
            return False, "Suspicious pattern detected (potential injection)"

    balanced, balance_msg = _has_balanced_parentheses(normalized)
    if not balanced:
        return False, balance_msg

    if len(normalized) > MAX_FORMULA_LENGTH:
        return (
            False,
            f"Formula exceeds maximum length of {MAX_FORMULA_LENGTH} characters",
        )

    return True, "Formula is valid and secure"


def _is_blocked_function_name(func_name: str) -> bool:
    upper = func_name.upper()
    if _EXTERNAL_ADDIN_PREFIX_RE.search(upper):
        return True
    stripped_name = _strip_ooxml_func_prefix(upper)
    return (
        upper in _DANGEROUS_OR_UNSAFE_FUNCTIONS
        or stripped_name in _DANGEROUS_OR_UNSAFE_FUNCTIONS
        or upper.startswith("CUBE")
        or stripped_name.startswith("CUBE")
    )


def _extract_prefixed_formula_candidate(stripped: str) -> str | None:
    body = stripped.lstrip("+-@ \t\r\n")
    if not body:
        return None
    candidate = body if body.startswith("=") else "=" + body

    if (
        _PREFIXED_DDE_RE.match(stripped)
        or body.startswith("=")
        or _PREFIXED_FUNC_CALL_RE.match(stripped)
        or _has_external_workbook_reference(candidate)
        or any(
            pattern.search(stripped) or pattern.search(candidate)
            for pattern in _COMPILED_URL_PATTERNS
        )
    ):
        return candidate

    for pattern in (_STRICT_FUNC_CALL_RE, _OPERATOR_BOUND_FUNC_CALL_RE):
        for match in pattern.finditer(body):
            if _is_blocked_function_name(match.group(1)):
                return candidate

    return None


def validate_cell_value_secure(value: Any) -> tuple[bool, str]:
    """Validate an arbitrary cell value against formula and DDE injection."""
    if not isinstance(value, str):
        return True, "Non-string value is safe"

    stripped = value.lstrip()
    if not stripped:
        return True, "Empty string is safe"

    if stripped.startswith("="):
        return validate_formula_secure(stripped)

    if stripped[0] in "+-@":
        candidate = _extract_prefixed_formula_candidate(stripped)
        if candidate is not None:
            return validate_formula_secure(candidate)

    return True, "String value is safe"


@dataclass
class _GroupFrame:
    has_quantifier: bool = False
    has_alt: bool = False


def _read_brace_quantifier_end(pattern: str, start: int) -> int | None:
    if start >= len(pattern) or pattern[start] != "{":
        return None
    end = pattern.find("}", start + 1)
    if end == -1:
        return None
    body = pattern[start + 1 : end]
    if re.fullmatch(r"\d+(?:,\d*)?", body):
        return end
    return None


def has_nested_quantifier(pattern: str) -> bool:
    """Detect nested quantifiers or repeated unbounded alternations prone to ReDoS."""
    stack: list[_GroupFrame] = []
    in_char_class = False
    escaped = False
    last_closed_risky = False
    prev_unbounded_quant = False
    pending_atom = False
    idx = 0
    length = len(pattern)

    while idx < length:
        ch = pattern[idx]
        if escaped:
            if pending_atom:
                prev_unbounded_quant = False
            pending_atom = True
            escaped = False
            last_closed_risky = False
            idx += 1
            continue
        if ch == "\\":
            escaped = True
            last_closed_risky = False
            idx += 1
            continue
        if in_char_class:
            if ch == "]":
                in_char_class = False
                pending_atom = True
            idx += 1
            continue
        if ch == "[":
            if pending_atom:
                prev_unbounded_quant = False
            in_char_class = True
            pending_atom = False
            last_closed_risky = False
            idx += 1
            continue
        if ch == "(":
            if pending_atom:
                prev_unbounded_quant = False
            stack.append(_GroupFrame())
            pending_atom = False
            last_closed_risky = False
            idx += 1
            continue
        if ch == ")":
            frame = stack.pop() if stack else _GroupFrame()
            last_closed_risky = frame.has_quantifier or frame.has_alt
            pending_atom = True
            if stack:
                if frame.has_quantifier:
                    stack[-1].has_quantifier = True
                if frame.has_alt:
                    stack[-1].has_alt = True
            idx += 1
            continue
        if ch == "|" and stack:
            stack[-1].has_alt = True
            last_closed_risky = False
            prev_unbounded_quant = False
            pending_atom = False
            idx += 1
            continue

        quant_end: int | None = None
        is_unbounded = False
        if ch in "+*":
            quant_end = idx
            is_unbounded = True
        elif ch == "{":
            quant_end = _read_brace_quantifier_end(pattern, idx)
            if quant_end is not None:
                is_unbounded = pattern[idx + 1 : quant_end].endswith(",")

        if quant_end is not None:
            if last_closed_risky or (is_unbounded and prev_unbounded_quant):
                return True
            for frame in stack:
                frame.has_quantifier = True
            last_closed_risky = False
            prev_unbounded_quant = is_unbounded
            pending_atom = False
            idx = quant_end + 1
            continue

        if ch == "?":
            pending_atom = False
        else:
            last_closed_risky = False
            if pending_atom:
                prev_unbounded_quant = False
            pending_atom = True
        idx += 1

    return False
