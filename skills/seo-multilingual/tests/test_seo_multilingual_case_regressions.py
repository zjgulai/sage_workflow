from __future__ import annotations

import json
import unittest
from pathlib import Path


EXPECTED_CHECKS = {
    "trigger_accuracy",
    "input_completeness",
    "output_boundary",
    "evidence_traceability",
    "no_fabrication",
    "actionability",
    "residual_risk",
}


class SeoMultilingualCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-us-de-fr-hreflang-plan"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text(encoding="utf-8"))

        self.assertEqual(validation["skill"], "seo-multilingual")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(validation["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_hreflang_guardrail_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text(encoding="utf-8")

        self.assertIn("hreflang 矩阵", output)
        self.assertIn("self-canonical", output)
        self.assertIn("DE/FR 页面已经发布", output)

    def test_golden_fixture_preserves_hreflang_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "seo-multilingual")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("x_default_url", fixture["required_output_fields"])
        self.assertTrue(any("x-default" in requirement for requirement in fixture["schema_requirements"]))
        self.assertTrue(any("cross-language canonical" in rule for rule in fixture["threshold_rules"]))
        self.assertTrue(any("Google" in claim for claim in fixture["forbidden_claims"]))
        self.assertIn("no cms", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
