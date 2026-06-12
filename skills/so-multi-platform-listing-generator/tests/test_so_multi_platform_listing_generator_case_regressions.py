from __future__ import annotations

import json
import unittest
from pathlib import Path


class MultiPlatformListingGeneratorCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-amazon-shopify-listing-adaptation"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text())

        self.assertEqual(validation["skill"], "so-multi-platform-listing-generator")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_platform_adaptation_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text()

        self.assertIn("Amazon 版本", output)
        self.assertIn("Shopify 版本", output)
        self.assertIn("平台差异说明", output)

    def test_golden_fixture_preserves_platform_adaptation_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "so-multi-platform-listing-generator")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("adaptation_rule", fixture["required_output_fields"])
        self.assertTrue(any("Shopify" in rule for rule in fixture["contract_rules"]))
        self.assertTrue(any("published" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no seller central", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
