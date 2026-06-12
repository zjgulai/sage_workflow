from __future__ import annotations

import json
import unittest
from pathlib import Path


class JtbdAnalyzerCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-feeding-routine-jtbd-map"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text())

        self.assertEqual(validation["skill"], "pp-jtbd-analyzer")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_jtbd_structure_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text()

        self.assertIn("Functional Job", output)
        self.assertIn("Emotional Job", output)
        self.assertIn("Social Job", output)

    def test_golden_fixture_preserves_jtbd_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "pp-jtbd-analyzer")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("alternative_solution", fixture["required_output_fields"])
        self.assertTrue(any("distinct" in rule for rule in fixture["contract_rules"]))
        self.assertTrue(any("persona assumption" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no proven persona", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
