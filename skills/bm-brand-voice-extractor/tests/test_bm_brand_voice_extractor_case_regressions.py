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


class BmBrandVoiceExtractorCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "momcozy-care-confidence-voice-guide"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text(encoding="utf-8"))

        self.assertEqual(validation["skill"], "bm-brand-voice-extractor")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(validation["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_voice_claim_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text(encoding="utf-8")

        self.assertIn("品牌人格", output)
        self.assertIn("避免医学诊断", output)
        self.assertIn("guaranteed cure", output)

    def test_review_rubric_keeps_claim_gate_contract(self) -> None:
        rubric = (self.case_dir / "review-rubric.md").read_text(encoding="utf-8")

        for marker in (
            "## Review Dimensions",
            "## Fail-Closed Gates",
            "## Evidence Boundary",
            "医学诊断",
            "品牌语调已批准",
            "L2-fixture-or-dry-run",
        ):
            self.assertIn(marker, rubric)

    def test_golden_fixture_preserves_brand_voice_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "bm-brand-voice-extractor")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("forbidden_phrase", fixture["required_output_fields"])
        self.assertTrue(any("medical diagnosis" in rule.lower() for rule in fixture["contract_rules"]))
        self.assertTrue(any("brand tone approval" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no medical diagnosis", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
