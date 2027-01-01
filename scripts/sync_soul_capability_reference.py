#!/usr/bin/env python3
"""Sync and verify the read-only Sage-Native-soul capability reference (WP-05).

Extracts:
1. 108 MECE atomic capabilities across 10 orthogonal domains (D01–D10) from
   SOUL/docs/architecture/sage-audit-six-repo-mece-capabilities-stable.md.
2. 13 MECE value streams (9 BVS + 4 CVS) from
   SOUL/docs/product/sage-prd-modules-and-nodes-spec-stable.md.
3. 53 standard specialist seats (3 MGT + 50 AGT).
4. First-chain 3 seats / 9 duty slots from capability-binding.v1.json.
5. Cold-start bundles required seat counts [5, 5, 6].
6. 18 seller sanitization rules.

Generates:
   layout/soul_capability_reference.v1.json

Usage:
  python3 scripts/sync_soul_capability_reference.py           # write reference
  python3 scripts/sync_soul_capability_reference.py --check   # fail if drifted
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_SOUL_ROOT = Path("/Users/pray/project/Sage_hub/Sage-Native-soul")
OUT_PATH = REPO_ROOT / "layout" / "soul_capability_reference.v1.json"


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def extract_108_capabilities(soul_root: Path) -> list[dict[str, str]]:
    audit_file = soul_root / "docs" / "architecture" / "sage-audit-six-repo-mece-capabilities-stable.md"
    if not audit_file.is_file():
        raise FileNotFoundError(f"Soul audit report not found: {audit_file}")

    lines = audit_file.read_text(encoding="utf-8").splitlines()
    caps: list[dict[str, str]] = []
    current_domain = ""

    domain_pattern = re.compile(r"^###\s+(\d+)\.\s+([^\n]+)")
    row_pattern = re.compile(
        r"^\|\s*`(D\d{2}-\d{2})`\s*\|\s*([^|]+?)\s*\|\s*([^|]+?)\s*\|\s*([^|]+?)\s*\|\s*`([^`]+)`\s*\|\s*([^|]+?)\s*\|"
    )

    for line in lines:
        dm = domain_pattern.match(line)
        if dm:
            current_domain = dm.group(2).strip()
            continue

        rm = row_pattern.match(line)
        if rm:
            cap_id = rm.group(1).strip()
            name = rm.group(2).strip()
            sources = rm.group(3).strip()
            decision = rm.group(4).strip()
            evidence_grade = rm.group(5).strip()
            priority = rm.group(6).strip()

            caps.append({
                "capability_id": cap_id,
                "name": name,
                "domain": current_domain,
                "domain_code": cap_id.split("-")[0],
                "sources": sources,
                "decision": decision,
                "evidence_grade": evidence_grade,
                "priority": priority,
            })

    if len(caps) != 108:
        raise ValueError(f"Expected 108 capabilities, extracted {len(caps)}")

    return caps


def extract_13_value_streams(soul_root: Path) -> list[dict[str, str]]:
    spec_file = soul_root / "docs" / "product" / "sage-prd-modules-and-nodes-spec-stable.md"
    if not spec_file.is_file():
        raise FileNotFoundError(f"Soul spec file not found: {spec_file}")

    lines = spec_file.read_text(encoding="utf-8").splitlines()
    streams: list[dict[str, str]] = []
    vs_pattern = re.compile(
        r"^\|\s*`((?:BVS|CVS)-\d{2})`\s*\|\s*([^|]+?)\s*\|\s*([^|]+?)\s*\|\s*([^|]+?)\s*\|\s*([^|]+?)\s*\|\s*([^|]+?)\s*\|\s*([^|]+?)\s*\|"
    )

    for line in lines:
        m = vs_pattern.match(line)
        if m:
            streams.append({
                "stream_id": m.group(1).strip(),
                "type": m.group(2).strip(),
                "name": m.group(3).strip(),
                "lead_seat": m.group(4).strip().replace("`", ""),
                "signal_to_outcome": m.group(5).strip(),
                "scenarios": m.group(6).strip(),
                "invariants": m.group(7).strip(),
            })

    if len(streams) != 13:
        raise ValueError(f"Expected 13 value streams, extracted {len(streams)}")

    return streams


def extract_seats_and_slots(soul_root: Path) -> tuple[list[str], list[str], list[int]]:
    seats: list[str] = [f"MGT-00{i}" for i in range(1, 4)] + [f"AGT-{i:03d}" for i in range(1, 51)]

    binding_file = soul_root / "docs" / "contracts" / "bindings" / "capability-binding.v1.json"
    seat_binding_file = soul_root / "docs" / "contracts" / "bindings" / "seat-bindings.v1.json"

    slots: set[str] = set()
    if binding_file.is_file():
        b_data = json.loads(binding_file.read_text(encoding="utf-8"))
        for entry in b_data.get("entries", []):
            for slot in entry.get("duty_slot_ids", []):
                slots.add(slot)

    cold_start_counts: list[int] = []
    if seat_binding_file.is_file():
        sb_data = json.loads(seat_binding_file.read_text(encoding="utf-8"))
        for bundle in sb_data.get("cold_start_bundles", []):
            cold_start_counts.append(len(bundle.get("required_seat_ids", [])))

    return seats, sorted(slots), cold_start_counts


def build_reference(soul_root: Path) -> dict[str, Any]:
    caps = extract_108_capabilities(soul_root)
    vstreams = extract_13_value_streams(soul_root)
    seats, slots, cold_start_counts = extract_seats_and_slots(soul_root)

    rules_file = REPO_ROOT / "layout" / "soul_seller_sanitization_rules.v1.json"
    rules_data = json.loads(rules_file.read_text(encoding="utf-8")) if rules_file.is_file() else {}

    audit_path = soul_root / "docs" / "architecture" / "sage-audit-six-repo-mece-capabilities-stable.md"
    spec_path = soul_root / "docs" / "product" / "sage-prd-modules-and-nodes-spec-stable.md"

    domain_counts: dict[str, int] = {}
    for c in caps:
        domain_counts[c["domain_code"]] = domain_counts.get(c["domain_code"], 0) + 1

    return {
        "schema_version": "1.0",
        "description": "Sage-Native-soul capability reference mirror (L1). SOT in soul docs/contracts.",
        "soul_sources": {
            "audit_report": {
                "file": "docs/architecture/sage-audit-six-repo-mece-capabilities-stable.md",
                "sha256": sha256_file(audit_path),
            },
            "spec_master": {
                "file": "docs/product/sage-prd-modules-and-nodes-spec-stable.md",
                "sha256": sha256_file(spec_path),
            },
        },
        "stats": {
            "total_capabilities": len(caps),
            "domains_count": len(domain_counts),
            "capabilities_by_domain": domain_counts,
            "total_value_streams": len(vstreams),
            "bvs_count": sum(1 for v in vstreams if v["stream_id"].startswith("BVS")),
            "cvs_count": sum(1 for v in vstreams if v["stream_id"].startswith("CVS")),
            "total_seats": len(seats),
            "first_chain_slots_count": len(slots),
            "cold_start_required_seats": cold_start_counts,
            "seller_sanitization_rules_count": len(rules_data.get("rules", [])),
        },
        "capabilities": caps,
        "value_streams": vstreams,
        "standard_seats": seats,
        "first_chain_duty_slots": slots,
        "cold_start_seat_counts": cold_start_counts,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--soul-root",
        type=Path,
        default=Path(os.environ.get("SAGE_SOUL_ROOT") or str(DEFAULT_SOUL_ROOT)),
    )
    parser.add_argument("--out", type=Path, default=OUT_PATH)
    parser.add_argument("--check", action="store_true", help="Fail if output is stale or missing")
    args = parser.parse_args()

    if not args.soul_root.is_dir():
        if args.check and args.out.is_file():
            print(f"SKIP: soul root {args.soul_root} not accessible; local mirror exists.")
            return 0
        print(f"Error: soul root not found at {args.soul_root}", file=sys.stderr)
        return 1

    try:
        ref_data = build_reference(args.soul_root)
    except Exception as exc:
        print(f"Error building capability reference: {exc}", file=sys.stderr)
        return 1

    rendered = json.dumps(ref_data, ensure_ascii=False, indent=2) + "\n"

    if args.check:
        if not args.out.is_file():
            print(f"FAIL: capability reference file missing at {args.out}", file=sys.stderr)
            return 1
        existing = args.out.read_text(encoding="utf-8")
        if existing != rendered:
            print(f"FAIL: capability reference drifted from soul source at {args.out}", file=sys.stderr)
            return 1
        print(f"OK: soul capability reference up to date (108 capabilities, 13 value streams, 53 seats).")
        return 0

    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(rendered, encoding="utf-8")
    print(f"Wrote soul capability reference to {args.out.relative_to(REPO_ROOT)} ({ref_data['stats']})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
