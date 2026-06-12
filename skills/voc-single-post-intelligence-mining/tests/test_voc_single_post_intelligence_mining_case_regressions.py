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


class VocSinglePostIntelligenceMiningCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "forum-post-voc-evidence-map"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text(encoding="utf-8"))

        self.assertEqual(validation["skill"], "voc-single-post-intelligence-mining")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(validation["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_voc_scope_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text(encoding="utf-8")

        self.assertIn("complaint + comparison hybrid", output)
        self.assertIn("反直觉洞察", output)
        self.assertIn("真实 Reddit", output)

    def test_golden_fixture_preserves_single_post_voc_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "voc-single-post-intelligence-mining")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("counterintuitive_insight", fixture["required_output_fields"])
        self.assertTrue(any("one supplied post" in rule for rule in fixture["contract_rules"]))
        self.assertTrue(any("real reddit" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no market-wide coverage", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
