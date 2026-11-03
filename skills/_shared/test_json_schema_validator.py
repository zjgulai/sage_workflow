#!/usr/bin/env python3
"""Field-level tests for the dependency-free JSON Schema subset validator."""

from __future__ import annotations

import unittest

from skills._shared.json_schema_validator import (
    UnsupportedSchemaError,
    validate_json_schema,
)


class JsonSchemaValidatorTests(unittest.TestCase):
    def test_nested_ref_and_constraints_are_enforced(self) -> None:
        schema = {
            "type": "object",
            "additionalProperties": False,
            "required": ["records"],
            "properties": {
                "records": {
                    "type": "array",
                    "minItems": 1,
                    "items": {"$ref": "#/$defs/record"},
                }
            },
            "$defs": {
                "record": {
                    "type": "object",
                    "additionalProperties": False,
                    "required": ["text", "rating"],
                    "properties": {
                        "text": {"type": "string", "minLength": 1},
                        "rating": {"type": "number", "minimum": 0, "maximum": 5},
                    },
                }
            },
        }

        self.assertEqual(
            validate_json_schema(
                {"records": [{"text": "good", "rating": 5}]}, schema
            ),
            [],
        )
        issues = validate_json_schema(
            {"records": [{"text": "", "rating": 6, "extra": True}]}, schema
        )
        self.assertTrue(any("minLength" in issue for issue in issues))
        self.assertTrue(any("maximum" in issue for issue in issues))
        self.assertTrue(any("additional property" in issue for issue in issues))

    def test_one_of_any_of_const_and_enum_are_enforced(self) -> None:
        one_of = {
            "oneOf": [
                {"type": "string", "const": "json"},
                {"type": "integer", "minimum": 1},
            ]
        }
        self.assertEqual(validate_json_schema("json", one_of), [])
        self.assertEqual(validate_json_schema(2, one_of), [])
        self.assertTrue(validate_json_schema(0, one_of))

        any_of = {
            "type": "object",
            "properties": {
                "input": {"type": "string"},
                "platform": {"type": "string", "enum": ["reddit", "twitter"]},
            },
            "anyOf": [
                {"required": ["input"]},
                {"required": ["platform"]},
            ],
        }
        self.assertEqual(validate_json_schema({"platform": "reddit"}, any_of), [])
        self.assertTrue(validate_json_schema({}, any_of))
        self.assertTrue(validate_json_schema({"platform": "youtube"}, any_of))

    def test_integer_rejects_boolean_and_additional_property_schema_applies(self) -> None:
        schema = {
            "type": "object",
            "additionalProperties": {
                "type": "array",
                "items": {"type": "integer"},
            },
        }
        self.assertEqual(validate_json_schema({"scores": [1, 2]}, schema), [])
        self.assertTrue(validate_json_schema({"scores": [True]}, schema))

    def test_unknown_or_remote_schema_keywords_fail_closed(self) -> None:
        with self.assertRaisesRegex(UnsupportedSchemaError, "pattern"):
            validate_json_schema("abc", {"type": "string", "pattern": "a"})
        with self.assertRaisesRegex(UnsupportedSchemaError, "local references"):
            validate_json_schema({}, {"$ref": "https://example.com/schema.json"})


if __name__ == "__main__":
    unittest.main()
