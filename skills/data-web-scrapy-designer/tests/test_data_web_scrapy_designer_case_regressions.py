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


class DataWebScrapyDesignerCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "review-page-field-audit-prd"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text(encoding="utf-8"))

        self.assertEqual(validation["skill"], "data-web-scrapy-designer")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(validation["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_scraper_scope_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text(encoding="utf-8")

        self.assertIn("review_id", output)
        self.assertIn("No crawler code is generated", output)
        self.assertIn("No bypass", output)

    def test_golden_fixture_preserves_scraper_schema_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "data-web-scrapy-designer")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("privacy_risk", fixture["required_output_fields"])
        self.assertTrue(any("review_id" in requirement for requirement in fixture["schema_requirements"]))
        self.assertTrue(any("privacy risk" in rule for rule in fixture["threshold_rules"]))
        self.assertTrue(any("crawler" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no crawler", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
