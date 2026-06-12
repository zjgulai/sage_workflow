#!/usr/bin/env python3
"""Regression tests for the so-ecommerce-price-monitor case assets."""

from __future__ import annotations

import json
import unittest
from pathlib import Path


REPO_ROOT = Path(__file__).resolve().parents[3]
SKILL_NAME = "so-ecommerce-price-monitor"
CASE_SLUG = "momcozy-cross-platform-price-watch"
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
EXPECTED_OUTPUT_MARKERS = ("Result: pass", "price index", "Amazon 104")


class SoEcommercePriceMonitorCaseAssetRegressionTests(unittest.TestCase):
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

    def test_approval_gate_keeps_cross_platform_price_contract(self) -> None:
        gate = (CASE_DIR / "approval-gate.md").read_text(encoding="utf-8")

        for marker in (
            "## Required Approval Evidence",
            "## Blocked Live Actions",
            "## Evidence Boundary",
            "seller authorization",
            "manual review queue",
            "L2-fixture-or-dry-run",
        ):
            self.assertIn(marker, gate)


if __name__ == "__main__":
    unittest.main()
