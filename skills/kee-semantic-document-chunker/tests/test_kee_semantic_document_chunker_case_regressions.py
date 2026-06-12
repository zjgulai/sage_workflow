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


class KeeSemanticDocumentChunkerCaseRegressionTest(unittest.TestCase):
    def setUp(self) -> None:
        self.skill_root = Path(__file__).resolve().parents[1]
        self.case_slug = "markdown-rag-chunk-plan"
        self.case_dir = self.skill_root / "tests" / "cases" / self.case_slug

    def test_validation_package_links_to_success_case(self) -> None:
        validation = json.loads((self.case_dir / "validation.json").read_text(encoding="utf-8"))

        self.assertEqual(validation["skill"], "kee-semantic-document-chunker")
        self.assertEqual(validation["case_slug"], self.case_slug)
        self.assertEqual(validation["result"], "pass")
        self.assertEqual(validation["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertEqual(set(validation["checks"]), EXPECTED_CHECKS)
        self.assertTrue(all(value == "pass" for value in validation["checks"].values()))
        self.assertTrue((self.skill_root / validation["success_case_path"]).exists())

    def test_scenario_output_keeps_chunk_boundary_markers(self) -> None:
        output = (self.case_dir / "scenario-output.md").read_text(encoding="utf-8")

        self.assertIn("`parent_path`", output)
        self.assertIn("source line range", output)
        self.assertIn("代码块中间", output)

    def test_golden_fixture_preserves_chunk_contract(self) -> None:
        fixture = json.loads((self.case_dir / "golden-fixture.json").read_text(encoding="utf-8"))

        self.assertEqual(fixture["skill"], "kee-semantic-document-chunker")
        self.assertEqual(fixture["case_slug"], self.case_slug)
        self.assertEqual(fixture["evidence_grade"], "L2-fixture-or-dry-run")
        self.assertIn("source_line_range", fixture["required_output_fields"])
        self.assertTrue(any("parent_path" in requirement for requirement in fixture["schema_requirements"]))
        self.assertTrue(any("target size" in rule for rule in fixture["threshold_rules"]))
        self.assertTrue(any("vector db" in claim.lower() for claim in fixture["forbidden_claims"]))
        self.assertIn("no production", fixture["evidence_boundary"].lower())


if __name__ == "__main__":
    unittest.main()
