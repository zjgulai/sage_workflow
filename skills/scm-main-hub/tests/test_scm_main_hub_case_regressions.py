from __future__ import annotations

import json
import unittest
from pathlib import Path


class ScmMainHubCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "inventory-supplier-logistics-routing"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text())

        self.assertEqual(validation["skill"], "scm-main-hub")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_routing_guardrail_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text()

        self.assertIn("Routing Decision", output)
        self.assertIn("`scm-inventory-forecaster`", output)
        self.assertIn("Human approval", output)

    def test_approval_gate_keeps_supply_chain_hub_contract(self) -> None:
        gate = (self.case_dir / "approval-gate.md").read_text()

        for marker in (
            "## Required Approval Evidence",
            "## Blocked Live Actions",
            "## Evidence Boundary",
            "carrier booking",
            "联系供应商",
            "L2-fixture-or-dry-run",
        ):
            self.assertIn(marker, gate)

    def test_golden_fixture_preserves_supply_chain_hub_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "scm-main-hub")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("dependency_order", fixture["required_output_fields"])
        self.assertTrue(any("quantify demand" in rule for rule in fixture["contract_rules"]))
        self.assertTrue(any("carrier booking change" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no order placement", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
