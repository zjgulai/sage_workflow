"""Unit and contract tests for seller_sanitizer.py (WP-07).

Verifies:
1. Rule sequence and count match soul contract exactly.
2. Clean samples produce 0 violations.
3. Blocked samples are detected with expected rule IDs.
4. Physical stripping of AGT/MGT IDs, internal D01..D10 domains, and red sources.
"""

from __future__ import annotations

import json
import unittest

from skills._shared.seller_sanitizer import (  # pyright: ignore[reportMissingImports]
    EXPECTED_RULE_SEQUENCE,
    RULES_MIRROR,
    SellerSanitizer,
    sanitize_catalog_item,
    sanitize_seller_text,
    scan_seller_text,
)


class TestSellerSanitizer(unittest.TestCase):
    def setUp(self) -> None:
        self.sanitizer = SellerSanitizer()

    def test_rule_sequence_matches_contract(self) -> None:
        self.assertEqual(len(self.sanitizer.rules), 18)
        actual_ids = [rid for rid, _, _ in self.sanitizer.rules]
        self.assertEqual(tuple(actual_ids), EXPECTED_RULE_SEQUENCE)

    def test_clean_samples_have_zero_violations(self) -> None:
        data = json.loads(RULES_MIRROR.read_text(encoding="utf-8"))
        for s in data.get("clean_samples", []):
            text = s.get("sample_text", "")
            hits = scan_seller_text(text)
            self.assertEqual(hits, [], f"Clean sample {s.get('id')} produced violations: {hits}")

    def test_blocked_samples_detected(self) -> None:
        data = json.loads(RULES_MIRROR.read_text(encoding="utf-8"))
        for s in data.get("blocked_samples", []):
            text = s.get("sample_text") or "".join(s.get("sample_segments", []))
            expected_rules = set(s.get("expected_rule_ids", []))
            hits = scan_seller_text(text)
            hit_rules = {h["rule_id"] for h in hits}
            for exp in expected_rules:
                self.assertIn(
                    exp,
                    hit_rules,
                    f"Blocked sample {s.get('id')} failed to trigger {exp}. Detected: {hit_rules} in text: {text}",
                )

    def test_physical_strip_catalog_item(self) -> None:
        raw_item = {
            "id": "test-skill",
            "displayName": "测试技能 (D04-05)",
            "summary": "由专家席位 AGT-006 听澜执行，依据 K0-K8 规则",
            "recommended_experts": ["AGT-006", "AGT-030"],
            "experts": [
                {"id": "AGT-006", "alias": "听澜", "title": "需求研究"},
                {"id": "AGT-030", "alias": "叙事", "title": "内容策划"},
            ],
            "scenario_key": "d-traffic",
        }
        cleaned = sanitize_catalog_item(raw_item)

        # 1. recommended_experts contains only sanitized aliases, no internal AGT/MGT IDs
        self.assertEqual(cleaned["recommended_experts"], ["听澜", "叙事"])
        for eid in cleaned["recommended_experts"]:
            self.assertNotIn("AGT-", eid)
            self.assertNotIn("MGT-", eid)

        # 2. expert IDs (AGT-*) stripped from badges, alias is preserved and safe
        for exp in cleaned.get("experts", []):
            self.assertNotIn("AGT-", exp["id"])
            self.assertNotIn("MGT-", exp["id"])
            self.assertIn("alias", exp)

        # 3. Text fields sanitized of internal IDs
        self.assertNotIn("D04-05", cleaned["displayName"])
        self.assertNotIn("AGT-006", cleaned["summary"])
        self.assertNotIn("K0-K8", cleaned["summary"])
        self.assertIn("听澜", cleaned["summary"])

    def test_sanitize_text_red_source_and_real_asin(self) -> None:
        raw = "引用 SRC-015 与 BOS 众智之门，对标竞品 B0SYNTH009"
        clean = sanitize_seller_text(raw)
        self.assertNotIn("SRC-015", clean)
        self.assertNotIn("BOS", clean)
        self.assertNotIn("众智之门", clean)
        self.assertNotIn("B0SYNTH009", clean)
        self.assertIn("SKU-DEMO-01", clean)


if __name__ == "__main__":
    unittest.main()
