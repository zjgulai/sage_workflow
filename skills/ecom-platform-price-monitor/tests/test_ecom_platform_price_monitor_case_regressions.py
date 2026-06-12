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


class EcomPlatformPriceMonitorCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-platform-price-risk-alert"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text(encoding="utf-8"))

        self.assertEqual(validation["skill"], "ecom-platform-price-monitor")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(validation["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_price_risk_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text(encoding="utf-8")

        self.assertIn("MAP floor", output)
        self.assertIn("人工复核", output)
        self.assertIn("不声明真实价格监控运行", output)

    def test_approval_gate_keeps_price_action_contract(self) -> None:
        gate = (self.case_dir / "approval-gate.md").read_text(encoding="utf-8")

        for marker in (
            "## Required Approval Evidence",
            "## Blocked Live Actions",
            "## Evidence Boundary",
            "MAP policy",
            "不能改价",
            "L2-fixture-or-dry-run",
        ):
            self.assertIn(marker, gate)

    def test_golden_fixture_preserves_platform_price_no_reprice_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "ecom-platform-price-monitor")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("reprice_boundary", fixture["required_output_fields"])
        self.assertTrue(any("automatic repricing" in rule for rule in fixture["contract_rules"]))
        self.assertTrue(any("price change" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no live monitoring", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
