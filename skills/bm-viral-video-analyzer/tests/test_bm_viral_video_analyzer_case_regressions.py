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


class BmViralVideoAnalyzerCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-short-video-hook-pattern-review"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text(encoding="utf-8"))

        self.assertEqual(validation["skill"], "bm-viral-video-analyzer")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(validation["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_video_performance_boundary_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text(encoding="utf-8")

        self.assertIn("hook taxonomy", output)
        self.assertIn("虚拟内容分析", output)
        self.assertIn("不证明真实视频表现", output)

    def test_review_rubric_keeps_platform_performance_gate_contract(self) -> None:
        rubric = (self.case_dir / "review-rubric.md").read_text(encoding="utf-8")

        for marker in (
            "## Review Dimensions",
            "## Fail-Closed Gates",
            "## Evidence Boundary",
            "真实平台数据",
            "真实视频表现",
            "L2-fixture-or-dry-run",
        ):
            self.assertIn(marker, rubric)

    def test_golden_fixture_preserves_hook_review_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "bm-viral-video-analyzer")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("hook_taxonomy", fixture["required_output_fields"])
        self.assertTrue(any("first_three_second_risk" in rule for rule in fixture["contract_rules"]))
        self.assertTrue(any("real video performance" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no real platform data", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
