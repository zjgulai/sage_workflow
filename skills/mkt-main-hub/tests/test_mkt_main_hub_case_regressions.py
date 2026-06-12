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


class MktMainHubCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-multi-channel-marketing-routing"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text(encoding="utf-8"))

        self.assertEqual(validation["skill"], "mkt-main-hub")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(validation["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_marketing_routing_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text(encoding="utf-8")

        self.assertIn("`mkt-competitor-alternatives`", output)
        self.assertIn("`mkt-email-sequence`", output)
        self.assertIn("不声称已经完成真实投放", output)

    def test_approval_gate_keeps_marketing_hub_routing_contract(self) -> None:
        gate = (self.case_dir / "approval-gate.md").read_text(encoding="utf-8")

        for marker in (
            "## Required Approval Evidence",
            "## Blocked Live Actions",
            "## Evidence Boundary",
            "review queue",
            "live action",
            "L2-fixture-or-dry-run",
        ):
            self.assertIn(marker, gate)

    def test_golden_fixture_preserves_marketing_hub_routing_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "mkt-main-hub")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("target_skill", fixture["required_output_fields"])
        self.assertTrue(any("dependency_order" in rule for rule in fixture["contract_rules"]))
        self.assertTrue(any("real publishing or sending" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no real execution", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
