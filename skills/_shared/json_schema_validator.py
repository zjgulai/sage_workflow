#!/usr/bin/env python3
"""Dependency-free, fail-closed validator for the repository JSON Schema subset.

This is not a complete JSON Schema implementation. It deliberately rejects
unknown keywords and remote references instead of silently treating them as
validated. The supported subset matches the typed contracts currently used by
the VOC pilot Skills.
"""

from __future__ import annotations

from typing import Any, TypeGuard


SUPPORTED_KEYWORDS = {
    "$schema",
    "$defs",
    "$ref",
    "type",
    "properties",
    "required",
    "additionalProperties",
    "items",
    "minItems",
    "minLength",
    "minimum",
    "maximum",
    "enum",
    "const",
    "oneOf",
    "anyOf",
    "description",
    "default",
}
SUPPORTED_TYPES = {"object", "array", "string", "number", "integer", "boolean", "null"}


class UnsupportedSchemaError(ValueError):
    """Raised when a schema uses syntax outside the supported subset."""


def _is_number(value: object) -> TypeGuard[int | float]:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _matches_type(value: object, expected: str) -> bool:
    if expected == "object":
        return isinstance(value, dict)
    if expected == "array":
        return isinstance(value, list)
    if expected == "string":
        return isinstance(value, str)
    if expected == "number":
        return _is_number(value)
    if expected == "integer":
        return isinstance(value, int) and not isinstance(value, bool)
    if expected == "boolean":
        return isinstance(value, bool)
    if expected == "null":
        return value is None
    return False


def _resolve_local_ref(root: dict[str, Any], reference: str) -> dict[str, Any]:
    if not reference.startswith("#/"):
        raise UnsupportedSchemaError(
            f"$ref supports local references only, got: {reference}"
        )
    current: Any = root
    for raw_part in reference[2:].split("/"):
        part = raw_part.replace("~1", "/").replace("~0", "~")
        if not isinstance(current, dict) or part not in current:
            raise UnsupportedSchemaError(f"unresolved local $ref: {reference}")
        current = current[part]
    if not isinstance(current, dict):
        raise UnsupportedSchemaError(f"local $ref must resolve to an object: {reference}")
    return current


def _require_schema_object(value: object, path: str) -> dict[str, Any]:
    if not isinstance(value, dict):
        raise UnsupportedSchemaError(f"{path} must be a schema object")
    return value


def _validate_definition(
    schema: dict[str, Any],
    root: dict[str, Any],
    path: str,
    ref_stack: tuple[str, ...] = (),
) -> None:
    unknown = sorted(set(schema) - SUPPORTED_KEYWORDS)
    if unknown:
        raise UnsupportedSchemaError(
            f"{path} uses unsupported keyword(s): {', '.join(unknown)}"
        )

    expected_type = schema.get("type")
    if expected_type is not None and (
        not isinstance(expected_type, str) or expected_type not in SUPPORTED_TYPES
    ):
        raise UnsupportedSchemaError(f"{path}.type must be one supported type")

    reference = schema.get("$ref")
    if reference is not None:
        if not isinstance(reference, str):
            raise UnsupportedSchemaError(f"{path}.$ref must be a string")
        if reference in ref_stack:
            raise UnsupportedSchemaError(f"cyclic local $ref is unsupported: {reference}")
        target = _resolve_local_ref(root, reference)
        _validate_definition(target, root, f"{path}.$ref", ref_stack + (reference,))

    definitions = schema.get("$defs")
    if definitions is not None:
        if not isinstance(definitions, dict):
            raise UnsupportedSchemaError(f"{path}.$defs must be an object")
        for name, definition in definitions.items():
            if not isinstance(name, str) or not name:
                raise UnsupportedSchemaError(f"{path}.$defs keys must be non-empty strings")
            _validate_definition(
                _require_schema_object(definition, f"{path}.$defs.{name}"),
                root,
                f"{path}.$defs.{name}",
                ref_stack,
            )

    properties = schema.get("properties")
    if properties is not None:
        if not isinstance(properties, dict):
            raise UnsupportedSchemaError(f"{path}.properties must be an object")
        for name, property_schema in properties.items():
            if not isinstance(name, str):
                raise UnsupportedSchemaError(f"{path}.properties keys must be strings")
            _validate_definition(
                _require_schema_object(property_schema, f"{path}.properties.{name}"),
                root,
                f"{path}.properties.{name}",
                ref_stack,
            )

    required = schema.get("required")
    if required is not None and (
        not isinstance(required, list)
        or any(not isinstance(item, str) or not item for item in required)
        or len(set(required)) != len(required)
    ):
        raise UnsupportedSchemaError(
            f"{path}.required must be a unique non-empty string array"
        )

    additional = schema.get("additionalProperties")
    if additional is not None and not isinstance(additional, (bool, dict)):
        raise UnsupportedSchemaError(
            f"{path}.additionalProperties must be boolean or schema object"
        )
    if isinstance(additional, dict):
        _validate_definition(additional, root, f"{path}.additionalProperties", ref_stack)

    items = schema.get("items")
    if items is not None:
        _validate_definition(
            _require_schema_object(items, f"{path}.items"),
            root,
            f"{path}.items",
            ref_stack,
        )

    for keyword in ("oneOf", "anyOf"):
        alternatives = schema.get(keyword)
        if alternatives is None:
            continue
        if not isinstance(alternatives, list) or not alternatives:
            raise UnsupportedSchemaError(f"{path}.{keyword} must be a non-empty array")
        for index, alternative in enumerate(alternatives):
            _validate_definition(
                _require_schema_object(alternative, f"{path}.{keyword}[{index}]"),
                root,
                f"{path}.{keyword}[{index}]",
                ref_stack,
            )

    for keyword in ("minItems", "minLength"):
        value = schema.get(keyword)
        if value is not None and (
            isinstance(value, bool) or not isinstance(value, int) or value < 0
        ):
            raise UnsupportedSchemaError(f"{path}.{keyword} must be an integer >= 0")

    for keyword in ("minimum", "maximum"):
        value = schema.get(keyword)
        if value is not None and not _is_number(value):
            raise UnsupportedSchemaError(f"{path}.{keyword} must be a number")

    enum = schema.get("enum")
    if enum is not None and (not isinstance(enum, list) or not enum):
        raise UnsupportedSchemaError(f"{path}.enum must be a non-empty array")


def _validate_instance(
    value: object,
    schema: dict[str, Any],
    root: dict[str, Any],
    path: str,
    issues: list[str],
) -> None:
    reference = schema.get("$ref")
    if isinstance(reference, str):
        _validate_instance(value, _resolve_local_ref(root, reference), root, path, issues)

    for keyword in ("allOf", "not", "if", "then", "else"):
        if keyword in schema:
            raise UnsupportedSchemaError(f"{path} uses unsupported keyword: {keyword}")

    one_of = schema.get("oneOf")
    if isinstance(one_of, list):
        matches = 0
        for alternative in one_of:
            alternative_issues: list[str] = []
            _validate_instance(value, alternative, root, path, alternative_issues)
            if not alternative_issues:
                matches += 1
        if matches != 1:
            issues.append(f"{path}: oneOf matched {matches} schemas, expected exactly 1")

    any_of = schema.get("anyOf")
    if isinstance(any_of, list):
        matches = 0
        for alternative in any_of:
            alternative_issues = []
            _validate_instance(value, alternative, root, path, alternative_issues)
            if not alternative_issues:
                matches += 1
        if matches == 0:
            issues.append(f"{path}: anyOf matched 0 schemas, expected at least 1")

    expected_type = schema.get("type")
    if isinstance(expected_type, str) and not _matches_type(value, expected_type):
        issues.append(f"{path}: expected type {expected_type}")
        return

    if "const" in schema and value != schema["const"]:
        issues.append(f"{path}: value does not match const")
    enum = schema.get("enum")
    if isinstance(enum, list) and value not in enum:
        issues.append(f"{path}: value is not in enum")

    if isinstance(value, dict):
        required = schema.get("required")
        if isinstance(required, list):
            for field in required:
                if field not in value:
                    issues.append(f"{path}: missing required property {field}")

        properties = schema.get("properties")
        property_schemas = properties if isinstance(properties, dict) else {}
        for field, property_schema in property_schemas.items():
            if field in value:
                _validate_instance(
                    value[field], property_schema, root, f"{path}.{field}", issues
                )

        extra_fields = sorted(set(value) - set(property_schemas))
        additional = schema.get("additionalProperties", True)
        if additional is False:
            for field in extra_fields:
                issues.append(f"{path}: additional property is not allowed: {field}")
        elif isinstance(additional, dict):
            for field in extra_fields:
                _validate_instance(
                    value[field], additional, root, f"{path}.{field}", issues
                )

    if isinstance(value, list):
        min_items = schema.get("minItems")
        if isinstance(min_items, int) and len(value) < min_items:
            issues.append(f"{path}: array length is below minItems {min_items}")
        items = schema.get("items")
        if isinstance(items, dict):
            for index, item in enumerate(value):
                _validate_instance(item, items, root, f"{path}[{index}]", issues)

    if isinstance(value, str):
        min_length = schema.get("minLength")
        if isinstance(min_length, int) and len(value) < min_length:
            issues.append(f"{path}: string length is below minLength {min_length}")

    if _is_number(value):
        minimum = schema.get("minimum")
        if _is_number(minimum) and value < minimum:
            issues.append(f"{path}: value is below minimum {minimum}")
        maximum = schema.get("maximum")
        if _is_number(maximum) and value > maximum:
            issues.append(f"{path}: value is above maximum {maximum}")


def validate_json_schema(instance: object, schema: object) -> list[str]:
    """Return deterministic field-level validation issues for one instance.

    Raise ``UnsupportedSchemaError`` when the schema is malformed, contains an
    unsupported keyword, or uses a non-local reference. Returning an empty list
    means the instance conforms to the supported schema subset.
    """

    root = _require_schema_object(schema, "$schema")
    _validate_definition(root, root, "$schema")
    issues: list[str] = []
    _validate_instance(instance, root, root, "$", issues)
    return issues
