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


class DaVocSentimentAnalyzerCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-review-priority-matrix"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text(encoding="utf-8"))

        self.assertEqual(validation["skill"], "da-voc-sentiment-analyzer")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(validation["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_voc_boundary_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text(encoding="utf-8")

        self.assertIn("噪音被列为 critical", output)
        self.assertIn("Listing proof point", output)
        self.assertIn("真实 Amazon 或 Reddit 评论", output)

    def test_golden_fixture_preserves_voc_matrix_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "da-voc-sentiment-analyzer")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("priority_score", fixture["required_output_fields"])
        self.assertIn("evidence_quote_id", fixture["required_output_fields"])
        self.assertTrue(any(item["name"] == "negative_share" for item in fixture["metric_formulas"]))
        self.assertTrue(any("evidence_quote_id" in rule for rule in fixture["threshold_rules"]))
        self.assertTrue(any("real amazon" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no live", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
