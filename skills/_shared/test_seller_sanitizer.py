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
        self.assertEqual(len(self.sanitizer.rules), 24)
        actual_ids = [rid for rid, _, _, _ in self.sanitizer.rules]
        self.assertEqual(tuple(actual_ids), EXPECTED_RULE_SEQUENCE)
        severities = [sev for _, _, _, sev in self.sanitizer.rules]
        self.assertEqual(severities.count("hard_block"), 23)
        self.assertEqual(severities.count("ui_warning"), 1)
        self.assertEqual(self.sanitizer.rules[-1][0], "RULE-INTERNAL-PROTOCOL-JARGON")
        self.assertEqual(self.sanitizer.rules[-1][3], "ui_warning")

    def test_clean_samples_have_zero_violations(self) -> None:
        data = json.loads(RULES_MIRROR.read_text(encoding="utf-8"))
        clean_samples = data.get("clean_samples", [])
        self.assertEqual(len(clean_samples), 15)
        for s in clean_samples:
            text = s.get("sample_text", "")
            hits = scan_seller_text(text)
            self.assertEqual(hits, [], f"Clean sample {s.get('id')} produced violations: {hits}")

    def test_blocked_samples_detected(self) -> None:
        data = json.loads(RULES_MIRROR.read_text(encoding="utf-8"))
        blocked_samples = data.get("blocked_samples", [])
        self.assertEqual(len(blocked_samples), 24)
        for s in blocked_samples:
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

    def test_hard_block_rules_19_to_23_stripped(self) -> None:
        raw = (
            "审核单 ORV-20261219-001 编排 FLOW-VOC-SHOPIFY-01 "
            "补证槽 SKILL-MGT-001-02 来源 SRC-042 成本 cost_micros 保留正文"
        )
        clean = sanitize_seller_text(raw)
        for token in (
            "ORV-20261219-001",
            "FLOW-VOC-SHOPIFY-01",
            "SKILL-MGT-001-02",
            "SRC-042",
            "cost_micros",
        ):
            self.assertNotIn(token, clean)
        self.assertIn("保留正文", clean)

    def test_ui_warning_rule_24_flagged_but_not_stripped(self) -> None:
        raw = "请检查 Cordis 与 MCP 的 JSON-RPC 通道"
        hits = scan_seller_text(raw)
        self.assertEqual(len(hits), 3)
        self.assertTrue(all(h["rule_id"] == "RULE-INTERNAL-PROTOCOL-JARGON" for h in hits))
        self.assertTrue(all(h["severity"] == "ui_warning" for h in hits))
        self.assertEqual(sanitize_seller_text(raw), raw)


if __name__ == "__main__":
    unittest.main()
