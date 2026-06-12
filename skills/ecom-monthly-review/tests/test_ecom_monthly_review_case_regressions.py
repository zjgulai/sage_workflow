#!/usr/bin/env python3
"""Regression tests for the ecom-monthly-review case assets."""

from __future__ import annotations

import json
import unittest
from pathlib import Path


REPO_ROOT = Path(__file__).resolve().parents[3]
SKILL_NAME = "ecom-monthly-review"
CASE_SLUG = "momcozy-monthly-business-review-drill"
CASE_DIR = REPO_ROOT / "skills" / SKILL_NAME / "tests" / "cases" / CASE_SLUG
EXPECTED_CHECKS = {
    "trigger_accuracy",
    "input_completeness",
    "output_boundary",
    "evidence_traceability",
    "no_fabrication",
    "actionability",
    "residual_risk",
}
EXPECTED_OUTPUT_MARKERS = ("Result: pass", "ecom-monthly-review", "L2 fixture/dry-run")


class EcomMonthlyReviewCaseAssetRegressionTests(unittest.TestCase):
    def validation_payload(self) -> dict:
        return json.loads((CASE_DIR / "validation.json").read_text(encoding="utf-8"))

    def test_validation_gate_contract(self) -> None:
        payload = self.validation_payload()

        self.assertEqual(payload["skill"], SKILL_NAME)
        self.assertEqual(payload["case_slug"], CASE_SLUG)
        self.assertEqual(payload["result"], "pass")
        self.assertEqual(payload["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(payload["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in payload["checks"].values()))
        self.assertTrue((REPO_ROOT / "skills" / SKILL_NAME / payload["success_case_path"]).exists())

    def test_case_output_preserves_expected_markers(self) -> None:
        output = (CASE_DIR / "scenario-output.md").read_text(encoding="utf-8")

        for marker in EXPECTED_OUTPUT_MARKERS:
            self.assertIn(marker, output)

    def test_golden_fixture_preserves_monthly_contract(self) -> None:
        fixture = json.loads((CASE_DIR / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], SKILL_NAME)
        self.assertEqual(fixture["case_slug"], CASE_SLUG)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("mom_revenue_change", fixture["required_output_fields"])
        self.assertIn("platform_mix", fixture["required_output_fields"])
        self.assertTrue(any(item["name"] == "mom_revenue_change" for item in fixture["metric_formulas"]))
        self.assertTrue(any("prior period" in mode for mode in fixture["failure_modes"]))
        self.assertTrue(any("production" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no production", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
