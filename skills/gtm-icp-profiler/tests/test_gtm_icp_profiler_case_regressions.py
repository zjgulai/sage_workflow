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


class GtmIcpProfilerCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-postpartum-icp-segmentation"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text(encoding="utf-8"))

        self.assertEqual(validation["skill"], "gtm-icp-profiler")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(validation["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_icp_boundary_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text(encoding="utf-8")

        self.assertIn("Primary ICP", output)
        self.assertIn("排除人群", output)
        self.assertIn("CRM 数据", output)

    def test_golden_fixture_preserves_icp_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "gtm-icp-profiler")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("fit_score", fixture["required_output_fields"])
        self.assertIn("activation_boundary", fixture["required_output_fields"])
        self.assertTrue(any(item["name"] == "priority_tier" for item in fixture["metric_formulas"]))
        self.assertTrue(any("fit_score >= 8" in rule for rule in fixture["threshold_rules"]))
        self.assertTrue(any("crm" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no crm", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
