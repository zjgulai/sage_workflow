#!/usr/bin/env python3
"""Sync and verify the soul seller sanitization rules contract mirror (WP-07 / Epoch 1.6).

Reads <soul_root>/docs/contracts/sage-d04-05-seller-sanitization-v1.json, verifies
its sha256 against contracts-pin.json, and writes layout/soul_seller_sanitization_rules.v1.json.
Fail-closed: drift or schema mismatch exits with error.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import sys
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent
MIRROR_PATH = REPO_ROOT / "layout" / "soul_seller_sanitization_rules.v1.json"
PIN_PATH = REPO_ROOT / "contracts-pin.json"
CONTRACT_REL_PATH = "docs/contracts/sage-d04-05-seller-sanitization-v1.json"
VALID_SEVERITIES: frozenset[str] = frozenset({"hard_block", "ui_warning"})

EXPECTED_RULE_IDS: tuple[str, ...] = (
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


def _load_pinned_sha256(pin_path: Path) -> str:
    if not pin_path.is_file():
        raise ValueError(f"contracts pin file not found at {pin_path}")
    pin_data = json.loads(pin_path.read_text(encoding="utf-8"))
    for entry in pin_data.get("contracts", []):
        if entry.get("file") == CONTRACT_REL_PATH:
            sha = entry.get("sha256")
            if isinstance(sha, str) and len(sha) == 64:
                return sha
            raise ValueError(f"invalid sha256 for {CONTRACT_REL_PATH} in {pin_path}")
    raise ValueError(f"{CONTRACT_REL_PATH} not found in {pin_path}")


def _validate_ruleset(data: dict[str, Any]) -> list[str]:
    errors: list[str] = []
    rules = data.get("rules")
    if not isinstance(rules, list) or len(rules) != len(EXPECTED_RULE_IDS):
        got = len(rules) if isinstance(rules, list) else type(rules).__name__
        errors.append(f"expected {len(EXPECTED_RULE_IDS)} rules, found {got}")
    else:
        actual_ids = tuple(r.get("rule_id") for r in rules if isinstance(r, dict))
        if actual_ids != EXPECTED_RULE_IDS:
            errors.append(f"rule sequence mismatch: expected {list(EXPECTED_RULE_IDS)}, actual {list(actual_ids)}")
        for r in rules:
            if not isinstance(r, dict):
                errors.append("rule entry must be an object")
                continue
            sev = r.get("severity")
            if sev not in VALID_SEVERITIES:
                errors.append(f"rule {r.get('rule_id')!r} has invalid severity {sev!r}")
    clean_samples = data.get("clean_samples")
    if not isinstance(clean_samples, list) or len(clean_samples) != 15:
        got = len(clean_samples) if isinstance(clean_samples, list) else type(clean_samples).__name__
        errors.append(f"expected 15 clean_samples, found {got}")
    blocked_samples = data.get("blocked_samples")
    if not isinstance(blocked_samples, list) or len(blocked_samples) != 24:
        got = len(blocked_samples) if isinstance(blocked_samples, list) else type(blocked_samples).__name__
        errors.append(f"expected 24 blocked_samples, found {got}")
    for key in ("contract_version", "updated_at", "enforcement_mode"):
        if not isinstance(data.get(key), str) or not data.get(key):
            errors.append(f"missing or empty top-level field: {key}")
    if not isinstance(data.get("decision_refs"), list) or not data.get("decision_refs"):
        errors.append("missing or empty top-level field: decision_refs")
    return errors


def _build_mirror_data(data: dict[str, Any], digest: str) -> dict[str, Any]:
    rules = data["rules"]
    return {
        "schema_version": "1.0",
        "source_contract": str(data.get("contract", "sage-d04-05-seller-sanitization-v1")),
        "source_rel_path": f"Sage-Native-soul/{CONTRACT_REL_PATH}",
        "source_sha256": digest,
        "contract_version": str(data["contract_version"]),
        "updated_at": str(data["updated_at"]),
        "decision_refs": list(data["decision_refs"]),
        "enforcement_mode": str(data["enforcement_mode"]),
        "rule_count": len(rules),
        "rules": rules,
        "clean_samples": data["clean_samples"],
        "blocked_samples": data["blocked_samples"],
    }


def check_rules(soul_root: Path, out_path: Path = MIRROR_PATH, pin_path: Path = PIN_PATH) -> int:
    try:
        pinned_sha = _load_pinned_sha256(pin_path)
    except ValueError as exc:
        print(f"FAIL: {exc}", file=sys.stderr)
        return 1

    if not out_path.is_file():
        print(f"FAIL: mirror file not found at {out_path}", file=sys.stderr)
        return 1

    mirror_text = out_path.read_text(encoding="utf-8")
    mirror_data = json.loads(mirror_text)
    errors = _validate_ruleset(mirror_data)
    if mirror_data.get("source_rel_path") != f"Sage-Native-soul/{CONTRACT_REL_PATH}":
        errors.append(f"unexpected source_rel_path: {mirror_data.get('source_rel_path')!r}")
    if mirror_data.get("rule_count") != len(EXPECTED_RULE_IDS):
        errors.append(f"rule_count mismatch: {mirror_data.get('rule_count')!r} != {len(EXPECTED_RULE_IDS)}")
    if mirror_data.get("source_sha256") != pinned_sha:
        errors.append(
            f"mirror source_sha256 drift: mirror={mirror_data.get('source_sha256')} pinned={pinned_sha}"
        )
    if errors:
        for err in errors:
            print(f"FAIL: {err}", file=sys.stderr)
        return 1

    contract_file = soul_root / CONTRACT_REL_PATH
    if contract_file.is_file():
        content = contract_file.read_bytes()
        live_digest = hashlib.sha256(content).hexdigest()
        if live_digest != pinned_sha:
            print(
                f"FAIL: soul contract sha256 drift: soul={live_digest} pinned={pinned_sha}",
                file=sys.stderr,
            )
            return 1
        live_data = json.loads(content.decode("utf-8"))
        live_errors = _validate_ruleset(live_data)
        if live_errors:
            for err in live_errors:
                print(f"FAIL: live soul contract invalid: {err}", file=sys.stderr)
            return 1
        expected_text = json.dumps(_build_mirror_data(live_data, live_digest), ensure_ascii=False, indent=2) + "\n"
        if mirror_text != expected_text:
            print(
                f"FAIL: local mirror drifted from soul contract at {out_path}; re-run sync_seller_sanitization_rules.py",
                file=sys.stderr,
            )
            return 1
        print(
            f"OK: seller sanitization mirror verified ({len(EXPECTED_RULE_IDS)} rules, "
            f"sha256: {pinned_sha[:12]}..., matched pin + live soul)"
        )
        return 0

    print(
        f"OK: seller sanitization mirror verified against contracts-pin.json "
        f"({len(EXPECTED_RULE_IDS)} rules, sha256: {pinned_sha[:12]}...; soul checkout absent)"
    )
    return 0


def sync_rules(soul_root: Path, out_path: Path = MIRROR_PATH, pin_path: Path = PIN_PATH) -> int:
    try:
        pinned_sha = _load_pinned_sha256(pin_path)
    except ValueError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    contract_file = soul_root / CONTRACT_REL_PATH
    if not contract_file.is_file():
        print(f"Error: contract file not found at {contract_file}", file=sys.stderr)
        return 1

    content = contract_file.read_bytes()
    digest = hashlib.sha256(content).hexdigest()
    if digest != pinned_sha:
        print(
            f"Error: soul contract sha256 ({digest}) does not match contracts-pin.json ({pinned_sha}); "
            "run repin_soul_contracts.py first",
            file=sys.stderr,
        )
        return 1

    data = json.loads(content.decode("utf-8"))
    errors = _validate_ruleset(data)
    if errors:
        for err in errors:
            print(f"Error: {err}", file=sys.stderr)
        return 1

    rules = data["rules"]
    mirror_data = _build_mirror_data(data, digest)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(mirror_data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    rel_out = out_path.relative_to(REPO_ROOT) if out_path.is_relative_to(REPO_ROOT) else out_path
    print(f"OK: mirrored {len(rules)} seller sanitization rules (sha256: {digest[:12]}...) -> {rel_out}")
    return 0


def main() -> int:
    default_soul = Path(os.environ.get("SAGE_SOUL_ROOT") or str(REPO_ROOT.parent / "Sage-Native-soul"))
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--soul-root", type=Path, default=default_soul)
    parser.add_argument("--out", type=Path, default=MIRROR_PATH)
    parser.add_argument("--pin", type=Path, default=PIN_PATH)
    parser.add_argument("--check", action="store_true", help="Fail-closed check against contracts-pin.json and soul")
    args = parser.parse_args()
    if args.check:
        return check_rules(args.soul_root, args.out, args.pin)
    return sync_rules(args.soul_root, args.out, args.pin)


if __name__ == "__main__":
    raise SystemExit(main())
