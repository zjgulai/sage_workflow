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


class MktAdCreativeCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-tiktok-meta-ad-creative-drill"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text(encoding="utf-8"))

        self.assertEqual(validation["skill"], "mkt-ad-creative")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(validation["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_ad_dry_run_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text(encoding="utf-8")

        self.assertIn("TikTok Hook", output)
        self.assertIn("人工审核提示", output)
        self.assertIn("不声明真实广告账户已创建", output)

    def test_review_rubric_keeps_ad_live_action_gate_contract(self) -> None:
        rubric = (self.case_dir / "review-rubric.md").read_text(encoding="utf-8")

        for marker in (
            "## Review Dimensions",
            "## Fail-Closed Gates",
            "## Evidence Boundary",
            "广告账户授权",
            "真实投放",
            "L2-fixture-or-dry-run",
        ):
            self.assertIn(marker, rubric)

    def test_golden_fixture_preserves_ad_creative_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "mkt-ad-creative")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("human_review_prompt", fixture["required_output_fields"])
        self.assertTrue(any("no real ad account" in rule.lower() for rule in fixture["contract_rules"]))
        self.assertTrue(any("real ad delivery" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no real ad account", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
