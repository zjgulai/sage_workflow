from __future__ import annotations

import json
import unittest
from pathlib import Path


class InventoryForecasterCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-reorder-band-safety-stock-drill"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text())

        self.assertEqual(validation["skill"], "scm-inventory-forecaster")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_inventory_threshold_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text()

        self.assertIn("lead-time demand", output)
        self.assertIn("reorder point", output)
        self.assertIn("yellow risk", output)

    def test_golden_fixture_preserves_reorder_formula_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "scm-inventory-forecaster")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("lead_time_demand", fixture["required_output_fields"])
        self.assertIn("reorder_point", fixture["required_output_fields"])
        self.assertTrue(any(item["name"] == "days_of_cover" for item in fixture["metric_formulas"]))
        self.assertTrue(any("reorder_point" in rule for rule in fixture["threshold_rules"]))
        self.assertTrue(any("purchase order" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no erp", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
