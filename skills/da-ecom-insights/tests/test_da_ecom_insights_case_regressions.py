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


class DaEcomInsightsCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-sales-quality-review"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text(encoding="utf-8"))

        self.assertEqual(validation["skill"], "da-ecom-insights")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(validation["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_kpi_guardrail_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text(encoding="utf-8")

        self.assertIn("Gross revenue", output)
        self.assertIn("Ad spend ratio", output)
        self.assertIn("No automated budget change", output)

    def test_golden_fixture_preserves_metric_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "da-ecom-insights")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("refund_ratio", fixture["required_output_fields"])
        self.assertIn("guardrail", fixture["required_output_fields"])
        self.assertTrue(any(item["name"] == "sku_contribution" for item in fixture["metric_formulas"]))
        self.assertTrue(any("gross_revenue <= 0" in rule for rule in fixture["threshold_rules"]))
        self.assertTrue(any("budget" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no production", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
