from __future__ import annotations

import json
import unittest
from pathlib import Path


class LogisticsOptimizerCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-cross-border-routing-plan"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text())

        self.assertEqual(validation["skill"], "scm-logistics-optimizer")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_route_split_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text()

        self.assertIn("60 kg 空运", output)
        self.assertIn("220 kg", output)
        self.assertIn("P0 门禁", output)

    def test_approval_gate_keeps_logistics_booking_contract(self) -> None:
        gate = (self.case_dir / "approval-gate.md").read_text()

        for marker in (
            "## Required Approval Evidence",
            "## Blocked Live Actions",
            "## Evidence Boundary",
            "booking",
            "carrier update",
            "L2-fixture-or-dry-run",
        ):
            self.assertIn(marker, gate)

    def test_golden_fixture_preserves_logistics_no_booking_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "scm-logistics-optimizer")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("booking_boundary", fixture["required_output_fields"])
        self.assertTrue(any("HS code" in rule for rule in fixture["contract_rules"]))
        self.assertTrue(any("carrier booking" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no carrier booking", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
