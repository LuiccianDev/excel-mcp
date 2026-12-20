"""Static ReDoS-resistance analysis helpers for user-supplied regex patterns."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Final

import regex

MAX_REGEX_LENGTH: Final[int] = 256
MAX_SEARCH_CELLS: Final[int] = 500_000
MAX_SEARCH_CELL_TEXT_LENGTH: Final[int] = 10_000
MAX_SEARCH_WALL_TIME_SECONDS: Final[float] = 5.0
PER_CELL_REGEX_TIMEOUT_SECONDS: Final[float] = 0.05
MAX_BOUNDED_QUANTIFIER_UPPER: Final[int] = 20
MAX_BOUNDED_QUANTIFIER_HARD_LIMIT: Final[int] = 100
MAX_OPTIONAL_QUANTIFIERS_PER_BRANCH: Final[int] = 10


@dataclass
class _GroupFrame:
    has_quantifier: bool = False
    has_alt: bool = False
    prev_unbounded_quant: bool = False
    branch_unbounded_count: int = 0
    has_wildcard_unbounded: bool = False
    branch_optional_count: int = 0

    def reset_branch(self) -> None:
        self.has_alt = True
        self.prev_unbounded_quant = False
        self.branch_unbounded_count = 0
        self.has_wildcard_unbounded = False
        self.branch_optional_count = 0


def _read_brace_quantifier(
    pattern: str, start: int
) -> tuple[int, int, int | None] | None:
    if start >= len(pattern) or pattern[start] != "{":
        return None
    end = pattern.find("}", start + 1)
    if end == -1:
        return None
    body = pattern[start + 1 : end]
    match = regex.fullmatch(r"(\d+)(?:,(\d*))?|,(\d+)", body)
    if not match:
        return None
    if match.group(3) is not None:
        return end, 0, int(match.group(3))
    min_count = int(match.group(1))
    if "," not in body:
        return end, min_count, min_count
    max_str = match.group(2)
    return end, min_count, (int(max_str) if max_str else None)


def _is_escaped_backref(pattern: str, idx: int) -> bool:
    if idx + 1 >= len(pattern):
        return False
    nxt = pattern[idx + 1]
    return nxt in "123456789" or (
        nxt in ("g", "k") and idx + 2 < len(pattern) and pattern[idx + 2] == "<"
    )


def _parse_group_open(pattern: str, idx: int) -> tuple[int, bool, bool]:
    """Parse '(' group header. Returns (next_idx, is_backref, pushes_frame)."""
    if idx + 1 >= len(pattern) or pattern[idx + 1] != "?":
        return idx + 1, False, True
    rest = pattern[idx + 2 :]
    if rest.startswith("P="):
        return idx + 2, True, False
    if rest.startswith("#"):
        end = pattern.find(")", idx + 3)
        return (end + 1 if end != -1 else len(pattern)), False, False
    if rest.startswith("P<"):
        gt = pattern.find(">", idx + 4)
        return (gt + 1 if gt != -1 else idx + 2), False, True
    if rest.startswith(("<=", "<!")):
        return idx + 4, False, True
    if rest.startswith((":", "=", "!", ">")):
        return idx + 3, False, True
    flag_match = regex.match(r"[a-zA-Z-]+([:)])", rest)
    if flag_match:
        return idx + 2 + flag_match.end(), False, flag_match.group(1) == ":"
    return idx + 2, False, True


def _has_nested_quantifier(pattern: str) -> bool:
    stack: list[_GroupFrame] = [_GroupFrame()]
    in_char_class = escaped = last_closed_risky = False
    pending_atom = just_quantified = last_atom_is_wildcard = False
    idx = 0
    length = len(pattern)

    while idx < length:
        ch = pattern[idx]
        frame = stack[-1]
        if escaped:
            if not in_char_class:
                if pending_atom:
                    frame.prev_unbounded_quant = False
                pending_atom = True
                last_closed_risky = just_quantified = last_atom_is_wildcard = False
            escaped = False
            idx += 1
            continue
        if ch == "\\":
            if not in_char_class and _is_escaped_backref(pattern, idx):
                return True
            escaped = True
            if not in_char_class:
                last_closed_risky = False
            idx += 1
            continue
        if in_char_class:
            if ch == "]":
                in_char_class = just_quantified = last_atom_is_wildcard = False
                pending_atom = True
            idx += 1
            continue
        if ch == "[":
            if pending_atom:
                frame.prev_unbounded_quant = False
            in_char_class = True
            pending_atom = last_closed_risky = just_quantified = False
            last_atom_is_wildcard = False
            idx += 1
            continue
        if ch == "(":
            next_idx, is_backref, pushes_frame = _parse_group_open(pattern, idx)
            if is_backref:
                return True
            if pushes_frame:
                if pending_atom:
                    frame.prev_unbounded_quant = False
                stack.append(_GroupFrame())
                pending_atom = last_closed_risky = just_quantified = False
                last_atom_is_wildcard = False
            idx = next_idx
            continue
        if ch == ")":
            closed = stack.pop() if len(stack) > 1 else _GroupFrame()
            last_closed_risky = closed.has_quantifier or closed.has_alt
            pending_atom = True
            just_quantified = last_atom_is_wildcard = False
            if len(stack) > 1:
                stack[-1].has_quantifier |= closed.has_quantifier
                stack[-1].has_alt |= closed.has_alt
            idx += 1
            continue
        if ch == "|":
            frame.reset_branch()
            last_closed_risky = pending_atom = just_quantified = False
            last_atom_is_wildcard = False
            idx += 1
            continue
        if ch in "?+" and just_quantified:
            just_quantified = False
            idx += 1
            continue

        quant_end: int | None = None
        is_unbounded = False
        if ch in "+*":
            quant_end, is_unbounded = idx, True
        elif ch == "{":
            brace = _read_brace_quantifier(pattern, idx)
            if brace is not None:
                quant_end, _min_count, max_count = brace
                if (
                    max_count is not None
                    and max_count > MAX_BOUNDED_QUANTIFIER_HARD_LIMIT
                ):
                    return True
                is_unbounded = (
                    max_count is None or max_count > MAX_BOUNDED_QUANTIFIER_UPPER
                )

        if quant_end is not None:
            if last_closed_risky:
                return True
            if is_unbounded:
                if (
                    frame.prev_unbounded_quant
                    or frame.branch_unbounded_count >= 2
                    or frame.has_wildcard_unbounded
                    or (last_atom_is_wildcard and frame.branch_unbounded_count >= 1)
                ):
                    return True
                frame.branch_unbounded_count += 1
                frame.has_wildcard_unbounded |= last_atom_is_wildcard
            for group in stack[1:]:
                group.has_quantifier = True
            frame.prev_unbounded_quant = is_unbounded
            last_closed_risky = pending_atom = last_atom_is_wildcard = False
            just_quantified = True
            idx = quant_end + 1
            continue

        if ch == "?":
            frame.branch_optional_count += 1
            if frame.branch_optional_count > MAX_OPTIONAL_QUANTIFIERS_PER_BRANCH:
                return True
            for group in stack[1:]:
                group.has_quantifier = True
            pending_atom = last_atom_is_wildcard = False
            just_quantified = True
            idx += 1
            continue

        if pending_atom:
            frame.prev_unbounded_quant = False
        pending_atom = True
        last_closed_risky = just_quantified = False
        last_atom_is_wildcard = ch == "."
        idx += 1

    return False
