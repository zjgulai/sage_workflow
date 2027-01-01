"""Offline Draft 2020-12 JSON Schema & RFC 6901 JSON Pointer utilities."""

from __future__ import annotations

import re
from collections.abc import Iterable, Sequence
from typing import Any

from jsonschema import Draft202012Validator, FormatChecker
from jsonschema.exceptions import SchemaError
from referencing import Registry
from referencing.exceptions import NoSuchResource, Unresolvable
from referencing.jsonschema import SchemaRegistry, SchemaResource

DRAFT_2020_12_URI = "https://json-schema.org/draft/2020-12/schema"
_ARRAY_INDEX_RE = re.compile(r"^(?:0|[1-9][0-9]*)$")
_BAD_TILDE_RE = re.compile(r"~(?![01])")


def _block_remote_retrieve(uri: str) -> SchemaResource:
    """Unconditionally refuse any remote or unregistered schema retrieval."""
    raise NoSuchResource(uri)


OFFLINE_REGISTRY: SchemaRegistry = Registry(retrieve=_block_remote_retrieve)


def escape_json_pointer_token(token: str) -> str:
    """Escape a single RFC 6901 reference token."""
    return token.replace("~", "~0").replace("/", "~1")


def format_json_pointer(tokens: Sequence[str | int]) -> str:
    """Build an RFC 6901 pointer string from raw path tokens."""
    if not tokens:
        return ""
    return "/" + "/".join(escape_json_pointer_token(str(tok)) for tok in tokens)


def parse_json_pointer(pointer: str) -> list[str]:
    """Parse an RFC 6901 JSON Pointer into unescaped reference tokens."""
    if not isinstance(pointer, str):
        raise ValueError(f"JSON Pointer must be str, got {type(pointer).__name__}")
    if pointer == "":
        return []
    if not pointer.startswith("/"):
        raise ValueError(f"Invalid RFC 6901 pointer (missing leading '/'): {pointer!r}")
    tokens: list[str] = []
    for raw in pointer[1:].split("/"):
        if _BAD_TILDE_RE.search(raw):
            raise ValueError(f"Invalid RFC 6901 escape in pointer {pointer!r}")
        tokens.append(raw.replace("~1", "/").replace("~0", "~"))
    return tokens


def resolve_json_pointer(doc: Any, pointer: str) -> tuple[bool, Any]:
    """Resolve an RFC 6901 JSON Pointer on a Python JSON document."""
    try:
        tokens = parse_json_pointer(pointer)
    except ValueError:
        return False, None
    cur: Any = doc
    for tok in tokens:
        if isinstance(cur, dict):
            if tok not in cur:
                return False, None
            cur = cur[tok]
        elif isinstance(cur, list):
            if not _ARRAY_INDEX_RE.match(tok):
                return False, None
            idx = int(tok)
            if idx >= len(cur):
                return False, None
            cur = cur[idx]
        else:
            return False, None
    return True, cur


def scan_forbidden_remote_refs(node: Any, pointer: str = "") -> list[str]:
    """Recursively reject any '$ref' (or '$dynamicRef') not starting with '#/'."""
    errors: list[str] = []
    if isinstance(node, dict):
        for key, val in node.items():
            child_ptr = f"{pointer}/{escape_json_pointer_token(str(key))}"
            if key in ("$ref", "$dynamicRef") and isinstance(val, str):
                if not val.startswith("#/"):
                    errors.append(f"REMOTE_REF_FORBIDDEN at {child_ptr}: {val!r}")
            errors.extend(scan_forbidden_remote_refs(val, child_ptr))
    elif isinstance(node, list):
        for idx, item in enumerate(node):
            errors.extend(scan_forbidden_remote_refs(item, f"{pointer}/{idx}"))
    return errors


def check_metaschema_202012(
    schema: dict[str, Any], *, label: str = "schema"
) -> list[str]:
    """Verify Draft 2020-12 URI, zero remote refs, and valid metaschema."""
    errors: list[str] = []
    if not isinstance(schema, dict):
        return [f"{label}: schema root must be a JSON object"]
    declared = schema.get("$schema")
    if declared != DRAFT_2020_12_URI:
        errors.append(
            f"{label}: $schema must equal {DRAFT_2020_12_URI!r}, got {declared!r}"
        )
    for err in scan_forbidden_remote_refs(schema):
        errors.append(f"{label}: {err}")
    try:
        Draft202012Validator.check_schema(schema)
    except SchemaError as exc:
        errors.append(f"{label}: Draft 2020-12 metaschema error: {exc.message}")
    return errors


def _format_error_path(path: Iterable[Any]) -> str:
    tokens = [str(part) for part in path]
    return format_json_pointer(tokens) or "/"


def validate_instance_202012(
    schema: dict[str, Any], instance: Any, *, label: str = "instance"
) -> list[str]:
    """Validate an instance against a Draft 2020-12 schema strictly offline."""
    meta_errors = check_metaschema_202012(schema, label=f"{label}.schema")
    if meta_errors:
        return meta_errors
    validator = Draft202012Validator(
        schema,
        format_checker=FormatChecker(),
        registry=OFFLINE_REGISTRY,
    )
    errors: list[str] = []
    try:
        for err in validator.iter_errors(instance):
            ptr = _format_error_path(err.absolute_path)
            errors.append(f"{label}@{ptr}: {err.message}")
    except (NoSuchResource, Unresolvable) as exc:
        errors.append(f"{label}: REMOTE_REF_FORBIDDEN during resolution: {exc}")
    return sorted(errors)
