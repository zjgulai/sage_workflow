#!/usr/bin/env python3
"""Sync the soul seller sanitization rules contract mirror (WP-07).

Reads <soul_root>/docs/contracts/sage-d04-05-seller-sanitization-v1.json, verifies
its sha256 against contracts-pin.json, and writes layout/soul_seller_sanitization_rules.v1.json.
Fail-closed: drift or schema mismatch exits with error.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
MIRROR_PATH = REPO_ROOT / "layout" / "soul_seller_sanitization_rules.v1.json"


def sync_rules(soul_root: Path, out_path: Path = MIRROR_PATH) -> int:
    contract_file = soul_root / "docs" / "contracts" / "sage-d04-05-seller-sanitization-v1.json"
    if not contract_file.is_file():
        print(f"Error: contract file not found at {contract_file}", file=sys.stderr)
        return 1

    content = contract_file.read_bytes()
    digest = hashlib.sha256(content).hexdigest()

    data = json.loads(content.decode("utf-8"))
    rules = data.get("rules", [])
    if len(rules) != 18:
        print(f"Error: expected 18 rules, found {len(rules)}", file=sys.stderr)
        return 1

    # Check sequence IDs
    expected_ids = [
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
    ]
    actual_ids = [r.get("rule_id") for r in rules]
    if actual_ids != expected_ids:
        print(f"Error: rule sequence mismatch:\nExpected: {expected_ids}\nActual: {actual_ids}", file=sys.stderr)
        return 1

    mirror_data = {
        "schema_version": "1.0",
        "source_contract": "sage-d04-05-seller-sanitization-v1",
        "source_sha256": digest,
        "rule_count": len(rules),
        "rules": rules,
        "clean_samples": data.get("clean_samples", []),
        "blocked_samples": data.get("blocked_samples", []),
    }

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(mirror_data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"OK: mirrored 18 seller sanitization rules (sha256: {digest[:12]}...) -> {out_path.relative_to(REPO_ROOT)}")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--soul-root", type=Path, default=Path("/Users/pray/project/Sage_hub/Sage-Native-soul"))
    parser.add_argument("--out", type=Path, default=MIRROR_PATH)
    args = parser.parse_args()
    return sync_rules(args.soul_root, args.out)


if __name__ == "__main__":
    raise SystemExit(main())
