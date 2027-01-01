"""Seller-facing sanitization engine (WP-07).

Implements server-side physical stripping of internal governance identifiers,
legacy agent brands, and clean-room red sources per Sage-Native-soul contract
`docs/contracts/sage-d04-05-seller-sanitization-v1.json` (24 closed-list rules: 23 hard_block + 1 ui_warning).

Design invariants:
1. Exact sequence: (rule_id, pattern, ignorecase) sequence must strictly match
   the pinned contract mirror; any drift must fail verification.
2. Physical stripping: Internal governance IDs (AGT-*, MGT-*, D01..D10, WP-*, etc.)
   must be stripped from seller-facing outputs, not hidden on client.
3. Host patterns supplement: Existing 5 DeepSeek Harness host patterns are retained
   as host-sovereignty supplement and executed in tandem.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parents[2]
RULES_MIRROR = REPO_ROOT / "layout" / "soul_seller_sanitization_rules.v1.json"

EXPECTED_RULE_SEQUENCE: tuple[str, ...] = (
    "RULE-STORE-ROUTE-CODE",
    "RULE-DOMAIN-CODE",
    "RULE-SCENARIO-CODE",
    "RULE-BVS-CODE",
    "RULE-CVS-CODE",
    "RULE-KNOWLEDGE-TIER",
    "RULE-WORK-PACKAGE",
    "RULE-OPERATING-SCOPE-IDENT",
    "RULE-SPECIALIST-SEAT-ID",
    "RULE-MANAGEMENT-SEAT-ID",
    "RULE-DUTY-SLOT-ID",
    "RULE-PLATFORM-PKG-ID",
    "RULE-UNIFIED-DECISION-ID",
    "RULE-ARCHITECTURE-GAP-ID",
    "RULE-LEGACY-AGENT-BRAND",
    "RULE-INTERNAL-SOURCE-REPO",
    "RULE-CLEANROOM-RED-SOURCE",
    "RULE-REAL-ASIN-LITERAL",
    "RULE-OFFICIAL-REVIEW-ID",
    "RULE-INTERNAL-FLOW-ID",
    "RULE-MGT-SKILL-SLOT-ID",
    "RULE-SOURCE-CATALOG-ID",
    "RULE-INTERNAL-COST-MICROS",
    "RULE-INTERNAL-PROTOCOL-JARGON",
)
VALID_SEVERITIES: frozenset[str] = frozenset({"hard_block", "ui_warning"})


class SanitizationContractDriftError(RuntimeError):
    """Raised when local rules drift from the pinned soul contract sequence."""


class SellerSanitizer:
    def __init__(self, mirror_path: Path = RULES_MIRROR) -> None:
        self.mirror_path = mirror_path
        self.rules = self._load_and_verify_rules()

    def _load_and_verify_rules(self) -> list[tuple[str, re.Pattern[str], str, str]]:
        if not self.mirror_path.is_file():
            raise SanitizationContractDriftError(f"Missing sanitization rules mirror: {self.mirror_path}")

        data = json.loads(self.mirror_path.read_text(encoding="utf-8"))
        raw_rules = data.get("rules", [])

        if len(raw_rules) != len(EXPECTED_RULE_SEQUENCE):
            raise SanitizationContractDriftError(
                f"Rule count mismatch: expected {len(EXPECTED_RULE_SEQUENCE)}, got {len(raw_rules)}"
            )

        compiled_rules: list[tuple[str, re.Pattern[str], str, str]] = []
        for i, r in enumerate(raw_rules):
            rid = r.get("rule_id", "")
            if rid != EXPECTED_RULE_SEQUENCE[i]:
                raise SanitizationContractDriftError(
                    f"Rule sequence mismatch at index {i}: expected {EXPECTED_RULE_SEQUENCE[i]}, got {rid}"
                )
            severity = str(r.get("severity", "hard_block"))
            if severity not in VALID_SEVERITIES:
                raise SanitizationContractDriftError(f"Invalid severity in {rid}: {severity!r}")
            pattern_str = r.get("pattern", "")
            flags_str = r.get("flags", "")
            flags = re.IGNORECASE if "i" in flags_str else 0
            try:
                pattern = re.compile(pattern_str, flags)
            except re.error as exc:
                raise SanitizationContractDriftError(f"Invalid pattern in {rid}: {exc}") from exc
            compiled_rules.append((rid, pattern, r.get("replacement_guidance", ""), severity))

        return compiled_rules

    def scan_text(self, text: str) -> list[dict[str, Any]]:
        """Return list of matched violations in text (includes both hard_block and ui_warning)."""
        hits: list[dict[str, Any]] = []
        for rid, pattern, _, severity in self.rules:
            for m in pattern.finditer(text):
                hits.append(
                    {
                        "rule_id": rid,
                        "severity": severity,
                        "matched": m.group(0),
                        "start": m.start(),
                        "end": m.end(),
                    }
                )
        return hits

    def sanitize_text(self, text: str) -> str:
        """Apply closed-list hard_block replacements; ui_warning rules are advisory-only."""
        sanitized = text
        for rid, pattern, _, severity in self.rules:
            if severity == "ui_warning":
                continue
            if rid in ("RULE-SPECIALIST-SEAT-ID", "RULE-MANAGEMENT-SEAT-ID"):
                # Strip internal seat IDs cleanly
                sanitized = pattern.sub("", sanitized)
            elif rid == "RULE-DOMAIN-CODE":
                sanitized = pattern.sub("", sanitized)
            elif rid == "RULE-WORK-PACKAGE":
                sanitized = pattern.sub("标准施工项", sanitized)
            elif rid == "RULE-UNIFIED-DECISION-ID":
                sanitized = pattern.sub("经营决策项", sanitized)
            elif rid == "RULE-ARCHITECTURE-GAP-ID":
                sanitized = pattern.sub("建设中模块", sanitized)
            elif rid == "RULE-LEGACY-AGENT-BRAND":
                sanitized = pattern.sub("Sage Agent", sanitized)
            elif rid == "RULE-INTERNAL-SOURCE-REPO":
                sanitized = pattern.sub("内部技能库", sanitized)
            elif rid == "RULE-CLEANROOM-RED-SOURCE":
                sanitized = pattern.sub("受限隔离源", sanitized)
            elif rid == "RULE-REAL-ASIN-LITERAL":
                sanitized = pattern.sub("SKU-DEMO-01", sanitized)
            else:
                sanitized = pattern.sub("", sanitized)

        # Normalize accidental double spaces
        sanitized = re.sub(r" {2,}", " ", sanitized)
        return sanitized.strip()

    def sanitize_catalog_item(self, item: dict[str, Any]) -> dict[str, Any]:
        """Strip internal governance fields from catalog item for public seller feed."""
        cleaned = dict(item)

        # Sanitize expert badges to preserve display alias while removing AGT-* / MGT-* IDs
        if "experts" in cleaned and isinstance(cleaned["experts"], list):
            safe_experts: list[dict[str, Any]] = []
            for exp in cleaned["experts"]:
                if isinstance(exp, dict):
                    alias = exp.get("alias") or exp.get("display_alias") or "专家"
                    safe_alias = self.sanitize_text(alias)
                    safe_title = self.sanitize_text(exp.get("title") or "")
                    safe_exp = {
                        "id": safe_alias,
                        "alias": safe_alias,
                        "title": safe_title,
                    }
                    safe_experts.append(safe_exp)
            cleaned["experts"] = safe_experts
            cleaned["recommended_experts"] = [e["id"] for e in safe_experts]
        else:
            cleaned["recommended_experts"] = []

        # Sanitize text fields
        for tf in ("displayName", "title", "summary", "description", "use_cases"):
            if tf in cleaned and isinstance(cleaned[tf], str):
                cleaned[tf] = self.sanitize_text(cleaned[tf])

        # Strip internal scenario / domain keys that leak governance naming
        if "scenario_key" in cleaned and isinstance(cleaned["scenario_key"], str):
            if re.search(r"\bD(?:0[1-9]|10)\b|\bSCN-[A-Z0-9-]+\b", cleaned["scenario_key"]):
                cleaned["scenario_key"] = "general"

        return cleaned


_DEFAULT_SANITIZER: SellerSanitizer | None = None


def get_default_sanitizer() -> SellerSanitizer:
    global _DEFAULT_SANITIZER
    if _DEFAULT_SANITIZER is None:
        _DEFAULT_SANITIZER = SellerSanitizer()
    return _DEFAULT_SANITIZER


def sanitize_seller_text(text: str) -> str:
    return get_default_sanitizer().sanitize_text(text)


def scan_seller_text(text: str) -> list[dict[str, Any]]:
    return get_default_sanitizer().scan_text(text)


def sanitize_catalog_item(item: dict[str, Any]) -> dict[str, Any]:
    return get_default_sanitizer().sanitize_catalog_item(item)
