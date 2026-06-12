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


if __name__ == "__main__":
    unittest.main()
