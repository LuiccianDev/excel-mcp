"""Pydantic v2 introspection validators and derived JSON schemas for compound tools.

Builds cached Pydantic models directly from the 30 granular handler signatures in
``COMPOUND_REGISTRY`` so compound mode enforces identical type coercion, Literal
constraints, and schema metadata as full mode without duplicating parameter specs.
"""

from __future__ import annotations

import inspect
import re
from collections.abc import Callable, Mapping
from typing import Any, Protocol, get_type_hints

from pydantic import BaseModel, ConfigDict, Field, ValidationError, create_model


class _ActionSpecProtocol(Protocol):
    """Minimal structural protocol for CompoundActionSpec to avoid circular imports."""

    @property
    def handler(self) -> Callable[..., Any]: ...

    @property
    def summary(self) -> str: ...

    @property
    def params_model(self) -> type[BaseModel]: ...


_ARGS_HEADER_RE = re.compile(r"^\s*(?:Args|Arguments|Parameters):\s*$")
_SECTION_HEADER_RE = re.compile(
    r"^\s*(?:Returns|Raises|Yields|Notes|Examples|Attributes|See Also):\s*$"
)
_PARAM_LINE_RE = re.compile(r"^([a-zA-Z_][a-zA-Z0-9_]*)(?:\s*\([^)]*\))?\s*:\s*(.*)$")


def _extract_param_descriptions(handler: Callable[..., Any]) -> dict[str, str]:
    """Parse Google-style ``Args:`` parameter descriptions from a handler docstring."""
    doc = inspect.getdoc(handler)
    if not doc:
        return {}

    descriptions: dict[str, str] = {}
    in_args = False
    args_indent: int | None = None
    current_param: str | None = None
    current_lines: list[str] = []

    def _flush() -> None:
        nonlocal current_param, current_lines
        if current_param is not None:
            text = " ".join(part.strip() for part in current_lines if part.strip())
            if text:
                descriptions[current_param] = text
        current_param = None
        current_lines = []

    for line in doc.splitlines():
        if not in_args:
            if _ARGS_HEADER_RE.match(line):
                in_args = True
            continue

        if _SECTION_HEADER_RE.match(line):
            _flush()
            break

        stripped = line.strip()
        if not stripped:
            continue

        indent = len(line) - len(line.lstrip())
        if args_indent is None:
            args_indent = indent
        elif indent < args_indent:
            _flush()
            break

        if indent == args_indent:
            match = _PARAM_LINE_RE.match(stripped)
            if match:
                _flush()
                current_param = match.group(1)
                first_line = match.group(2).strip()
                if first_line:
                    current_lines.append(first_line)
                continue

        if current_param is not None:
            current_lines.append(stripped)

    _flush()
    return descriptions


def _resolve_type_hints(handler: Callable[..., Any]) -> dict[str, Any]:
    """Resolve handler type hints safely, falling back gracefully for local functions."""
    try:
        return get_type_hints(handler, include_extras=True)
    except Exception:
        return {}


def _format_type_annotation(annotation: Any) -> str:
    """Format a Python type annotation into a concise, readable string."""
    if annotation is None or annotation is inspect.Parameter.empty:
        return "Any"
    if isinstance(annotation, type):
        return annotation.__name__
    text = str(annotation)
    text = text.replace("typing.", "")
    return text


def build_action_model(
    handler: Callable[..., Any],
    model_name: str,
) -> type[BaseModel]:
    """Build a Pydantic v2 model derived from a handler's signature and annotations."""
    sig = inspect.signature(handler)
    hints = _resolve_type_hints(handler)
    param_docs = _extract_param_descriptions(handler)

    accepts_kwargs = any(
        param.kind == inspect.Parameter.VAR_KEYWORD for param in sig.parameters.values()
    )

    fields: dict[str, Any] = {}
    for name, param in sig.parameters.items():
        if param.kind in (
            inspect.Parameter.VAR_POSITIONAL,
            inspect.Parameter.VAR_KEYWORD,
        ):
            continue

        annotation = hints.get(name)
        if annotation is None:
            raw = param.annotation
            annotation = (
                Any if raw is inspect.Parameter.empty or isinstance(raw, str) else raw
            )

        description = param_docs.get(name)
        if param.default is inspect.Parameter.empty:
            field_info = (
                Field(description=description) if description is not None else Field()
            )
        else:
            field_info = (
                Field(default=param.default, description=description)
                if description is not None
                else Field(default=param.default)
            )
        fields[name] = (annotation, field_info)

    config = ConfigDict(extra="allow" if accepts_kwargs else "forbid")
    return create_model(model_name, __config__=config, **fields)


def format_validation_error(
    exc: ValidationError,
    model: type[BaseModel],
    *,
    group: str,
    action: str,
    filename: str | None,
) -> dict[str, Any]:
    """Translate a Pydantic ValidationError into an ExceptionTool-consistent payload."""
    structured_errors: list[dict[str, Any]] = []
    summary_parts: list[str] = []

    for err in exc.errors(include_url=False):
        loc = err.get("loc", ())
        field_path = ".".join(str(part) for part in loc) if loc else "<params>"
        root_field = str(loc[0]) if loc else ""
        field_info = model.model_fields.get(root_field)
        expected_type = (
            _format_type_annotation(field_info.annotation)
            if field_info is not None
            else "valid parameter"
        )
        reason = str(err.get("msg", "Invalid value"))
        error_code = str(err.get("type", "validation_error"))

        structured_errors.append(
            {
                "field": field_path,
                "reason": reason,
                "error_code": error_code,
                "expected_type": expected_type,
            }
        )
        summary_parts.append(f"{field_path}: {reason} (expected: {expected_type})")

    operation = f"excel_{group}.{action}"
    return {
        "status": "error",
        "message": f"Invalid parameter(s) for '{operation}': {'; '.join(summary_parts)}",
        "operation": operation,
        "filename": filename,
        "error_type": "ValidationError",
        "validation_errors": structured_errors,
    }


def validate_action_kwargs(
    model: type[BaseModel],
    call_kwargs: dict[str, Any],
    *,
    group: str,
    action: str,
    filename: str | None,
) -> tuple[dict[str, Any] | None, dict[str, Any] | None]:
    """Validate and coerce call_kwargs using the cached Pydantic action model."""
    try:
        validated = model.model_validate(call_kwargs)
    except ValidationError as exc:
        return None, format_validation_error(
            exc,
            model,
            group=group,
            action=action,
            filename=call_kwargs.get("filename") or filename,
        )

    validated_kwargs: dict[str, Any] = {
        name: getattr(validated, name) for name in validated.model_fields_set
    }
    if validated.model_extra:
        validated_kwargs.update(validated.model_extra)
    return validated_kwargs, None


def _rewrite_refs(node: Any, ref_map: dict[str, str]) -> Any:
    """Recursively rewrite local ``#/$defs/...`` references after hoisting."""
    if isinstance(node, dict):
        rewritten: dict[str, Any] = {}
        for key, value in node.items():
            if key == "$ref" and isinstance(value, str) and value in ref_map:
                rewritten[key] = ref_map[value]
            else:
                rewritten[key] = _rewrite_refs(value, ref_map)
        return rewritten
    if isinstance(node, list):
        return [_rewrite_refs(item, ref_map) for item in node]
    return node


def _compact_property_schema(node: Any) -> Any:
    """Strip redundant prose keys from nested compound param schemas while preserving types."""
    if isinstance(node, dict):
        compacted: dict[str, Any] = {}
        for key, value in node.items():
            if key in ("title", "description"):
                continue
            compacted[key] = _compact_property_schema(value)
        return compacted
    if isinstance(node, list):
        return [_compact_property_schema(item) for item in node]
    return node


def build_compound_group_schema(
    group: str,
    actions: Mapping[str, _ActionSpecProtocol],
) -> dict[str, Any]:
    """Generate a compact JSON Schema for a compound tool from cached action models.

    Uses shared ``$defs`` (one object definition per action) so standard MCP clients
    receive typed parameter schemas for every underlying action while preserving the
    ``(action, filename, params)`` top-level object contract.
    """
    defs: dict[str, Any] = {}
    action_refs: list[dict[str, Any]] = []

    for action_name, spec in actions.items():
        raw_schema = spec.params_model.model_json_schema()
        nested_defs = raw_schema.pop("$defs", None)
        if isinstance(nested_defs, dict):
            ref_map: dict[str, str] = {}
            for def_name, def_schema in nested_defs.items():
                compact_def = _compact_property_schema(def_schema)
                scoped_name = (
                    def_name
                    if def_name not in defs or defs[def_name] == compact_def
                    else f"{action_name}_{def_name}"
                )
                defs[scoped_name] = compact_def
                ref_map[f"#/$defs/{def_name}"] = f"#/$defs/{scoped_name}"
            if ref_map:
                raw_schema = _rewrite_refs(raw_schema, ref_map)

        # In compound mode, top-level `filename` can satisfy a handler's `filename`
        # parameter, so do not mark `filename` as required inside `params`.
        required = raw_schema.get("required")
        if isinstance(required, list):
            filtered_required = [name for name in required if name != "filename"]
            if filtered_required:
                raw_schema["required"] = filtered_required
            else:
                raw_schema.pop("required", None)

        properties = raw_schema.get("properties")
        if isinstance(properties, dict):
            raw_schema["properties"] = {
                prop_name: _compact_property_schema(prop_schema)
                for prop_name, prop_schema in properties.items()
            }

        raw_schema["title"] = f"{action_name}_params"
        raw_schema["description"] = spec.summary
        raw_schema.setdefault("type", "object")
        if "additionalProperties" not in raw_schema:
            extra_mode = spec.params_model.model_config.get("extra")
            raw_schema["additionalProperties"] = extra_mode == "allow"

        def_key = f"{action_name}_params"
        defs[def_key] = raw_schema
        action_refs.append({"$ref": f"#/$defs/{def_key}"})

    action_names = list(actions.keys())
    return {
        "$defs": defs,
        "type": "object",
        "additionalProperties": False,
        "required": ["action"],
        "properties": {
            "action": {
                "type": "string",
                "enum": action_names,
                "description": f"Action to perform in the excel_{group} group.",
            },
            "filename": {
                "anyOf": [{"type": "string"}, {"type": "null"}],
                "default": None,
                "description": (
                    "Path to the target .xlsx workbook (optional for actions that "
                    "do not target a single file or when passed via params)."
                ),
            },
            "params": {
                "anyOf": [*action_refs, {"type": "null"}],
                "default": None,
                "description": "Action-specific parameters for the selected action.",
            },
        },
    }
