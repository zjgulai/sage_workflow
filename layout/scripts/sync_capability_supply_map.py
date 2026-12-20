#!/usr/bin/env python3
"""Sync and verify layout/capability_supply_map.csv (WP-06).

Generates the single-join capability supply ledger (L2) for sage_workflow:
Total 270 rows = 259 skills + 8 workflow-as-document + 3 tool_service adapters.

Design invariants:
1. Never-infers discipline: unknown/undeclared fields are never guessed or inferred from prose.
2. Four orthogonal column axes:
   - Identity: slug, asset_kind, pinned_version
   - Connection: capability_id, seat_ids, duty_slot_ids, sanbao_bucket, engine_interface_version, value_stream, dev10_package
   - Supply state: declared_supply_state, runtime_gate_state, store_registry_state (all initial not_registered)
   - Evidence & 4 Accounts: evidence_grade, evidence_refs, subject_sha256, signoff_state,
     account_tech_access, account_professional, account_published, account_business_outcome
3. Strict closed sets: asset_kind in {workflow, workbench, skill, knowledge_base, extension_package, tool_service}.
4. Standard seats: matching ^(MGT-00[1-3]|AGT-0(0[1-9]|[1-4][0-9]|50))$.

Usage:
  python3 layout/scripts/sync_capability_supply_map.py           # write CSV
  python3 layout/scripts/sync_capability_supply_map.py --check   # fail if drifted
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import re
import sys
from pathlib import Path

import yaml

REPO_ROOT = Path(__file__).resolve().parents[2]
OUT_PATH = REPO_ROOT / "layout" / "capability_supply_map.csv"
REF_PATH = REPO_ROOT / "layout" / "soul_capability_reference.v1.json"

SEAT_ID_RE = re.compile(r"^(MGT-00[1-3]|AGT-0(0[1-9]|[1-4][0-9]|50))$")
SLUG_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,127}$")

COLUMNS = [
    "slug",
    "asset_kind",
    "pinned_version",
    "capability_id",
    "explicit_gap_reason",
    "seat_ids",
    "duty_slot_ids",
    "sanbao_bucket",
    "engine_interface_version",
    "value_stream",
    "dev10_package",
    "declared_supply_state",
    "runtime_gate_state",
    "store_registry_state",
    "evidence_grade",
    "evidence_refs",
    "subject_sha256",
    "signoff_state",
    "account_tech_access",
    "account_professional",
    "account_published",
    "account_business_outcome",
]


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def load_presets_skill_seats(repo_root: Path) -> dict[str, list[str]]:
    """Build reverse skill->seats map from presets/preset-skills.json."""
    ps_file = repo_root / "presets" / "preset-skills.json"
    if not ps_file.is_file():
        return {}
    data = json.loads(ps_file.read_text(encoding="utf-8"))
    mapping: dict[str, list[str]] = {}
    for preset in data.get("presets", []):
        seat_id = preset.get("expert_id")
        if not seat_id or not SEAT_ID_RE.match(seat_id):
            continue
        for s in preset.get("skills", []):
            sname = s.get("name")
            if sname:
                mapping.setdefault(sname, []).append(seat_id)
    return mapping


def load_pilot_capability_ids() -> dict[str, str]:
    """Well-known pilot capability mapping for VOC family (first-chain supporting)."""
    return {
        "cbec-customer-voice-analyzer": "D04-06",
        "da-voc-sentiment-analyzer": "D02-01",
        "voc-single-post-intelligence-mining": "D04-06",
        "da-social-sentiment-tracker": "D02-01",
    }


def build_supply_rows(repo_root: Path) -> list[dict[str, str]]:
    reg_file = repo_root / "layout" / "skill_runtime_registry.yaml"
    reg_data = yaml.safe_load(reg_file.read_text(encoding="utf-8")) if reg_file.is_file() else {}
    reg_skills = reg_data.get("skills", {})

    skill_seats = load_presets_skill_seats(repo_root)
    pilot_caps = load_pilot_capability_ids()

    rows: list[dict[str, str]] = []

    # 1. 259 skills
    for name, entry in sorted(reg_skills.items()):
        prov = entry.get("provenance", {})
        sf = repo_root / prov.get("skill_file", f"skills/{name}/SKILL.md")
        file_sha = sha256_file(sf) if sf.is_file() else prov.get("skill_sha256", "")
        version = entry.get("version", "1.0.0")

        runtime = entry.get("runtime", {})
        is_exec = runtime.get("executable") is True
        contract = entry.get("contract", {})
        is_typed = contract.get("status") == "typed"

        cap_id = pilot_caps.get(name, "")
        gap_reason = "" if cap_id else "unassigned_capability_candidate"

        seats = skill_seats.get(name, [])
        seat_str = ";".join(sorted(set(seats)))

        if is_exec and is_typed:
            ev_grade = "M2-candidate"
            declared_state = "candidate"
            tech_acc = "self_tested_pass"
        else:
            ev_grade = "M0-candidate"
            declared_state = "preparing"
            tech_acc = "self_tested_partial"

        rows.append({
            "slug": name,
            "asset_kind": "skill",
            "pinned_version": str(version),
            "capability_id": cap_id,
            "explicit_gap_reason": gap_reason,
            "seat_ids": seat_str,
            "duty_slot_ids": "",
            "sanbao_bucket": "专家",
            "engine_interface_version": "skill-markdown-v1",
            "value_stream": "CVS-02",
            "dev10_package": "P-06",
            "declared_supply_state": declared_state,
            "runtime_gate_state": "not_verified",
            "store_registry_state": "not_registered",
            "evidence_grade": ev_grade,
            "evidence_refs": f"skills/{name}/SKILL.md",
            "subject_sha256": file_sha,
            "signoff_state": "unsigned_self_tested",
            "account_tech_access": tech_acc,
            "account_professional": "unreviewed",
            "account_published": "unpublished",
            "account_business_outcome": "unmeasured",
        })

    # 2. 8 workflows (declared as workflow-as-document)
    wf_file = repo_root / "presets" / "workflows.json"
    wf_data = json.loads(wf_file.read_text(encoding="utf-8")) if wf_file.is_file() else {}
    for wf in wf_data.get("workflows", []):
        wfid = wf["id"]
        wf_sha = hashlib.sha256(json.dumps(wf, sort_keys=True).encode("utf-8")).hexdigest()
        rows.append({
            "slug": wfid,
            "asset_kind": "workflow",
            "pinned_version": "1.0.0-doc",
            "capability_id": "",
            "explicit_gap_reason": "workflow_as_document_no_executable_steps",
            "seat_ids": ";".join(s for s in wf.get("member_experts", []) if SEAT_ID_RE.match(s)),
            "duty_slot_ids": "",
            "sanbao_bucket": "工作流",
            "engine_interface_version": "workflow-manual-v1",
            "value_stream": "CVS-01",
            "dev10_package": "P-06",
            "declared_supply_state": "document_only",
            "runtime_gate_state": "not_runnable",
            "store_registry_state": "not_registered",
            "evidence_grade": "M0-candidate",
            "evidence_refs": "presets/workflows.json",
            "subject_sha256": wf_sha,
            "signoff_state": "unsigned_self_tested",
            "account_tech_access": "self_tested_partial",
            "account_professional": "unreviewed",
            "account_published": "unpublished",
            "account_business_outcome": "unmeasured",
        })

    # 3. 3 tool_service adapters (amazon, reddit, youtube)
    for adapter in ("amazon", "reddit", "youtube"):
        ap = repo_root / "src" / "backend" / "app" / "adapters" / f"{adapter}.py"
        a_sha = sha256_file(ap) if ap.is_file() else ""
        rows.append({
            "slug": f"adapter-{adapter}",
            "asset_kind": "tool_service",
            "pinned_version": "1.0.0-readonly",
            "capability_id": "D08-11",
            "explicit_gap_reason": "",
            "seat_ids": "AGT-047",
            "duty_slot_ids": "",
            "sanbao_bucket": "扩展",
            "engine_interface_version": "svc-collector-v1",
            "value_stream": "CVS-03",
            "dev10_package": "P-06",
            "declared_supply_state": "candidate",
            "runtime_gate_state": "not_verified",
            "store_registry_state": "not_registered",
            "evidence_grade": "M2-candidate",
            "evidence_refs": f"src/backend/app/adapters/{adapter}.py",
            "subject_sha256": a_sha,
            "signoff_state": "unsigned_self_tested",
            "account_tech_access": "self_tested_pass",
            "account_professional": "unreviewed",
            "account_published": "unpublished",
            "account_business_outcome": "unmeasured",
        })

    return rows


def render_csv(rows: list[dict[str, str]]) -> str:
    out = io.StringIO()
    writer = csv.DictWriter(out, fieldnames=COLUMNS, lineterminator="\n")
    writer.writeheader()
    for r in rows:
        writer.writerow(r)
    return out.getvalue()


def validate_rows(rows: list[dict[str, str]], ref_path: Path = REF_PATH) -> list[str]:
    errors: list[str] = []
    if len(rows) != 270:
        errors.append(f"Row count mismatch: expected 270, got {len(rows)}")

    valid_caps: set[str] = set()
    valid_streams: set[str] = set()
    if ref_path.is_file():
        ref_data = json.loads(ref_path.read_text(encoding="utf-8"))
        valid_caps = {c["capability_id"] for c in ref_data.get("capabilities", [])}
        valid_streams = {s["stream_id"] for s in ref_data.get("value_streams", [])}

    valid_kinds = {"workflow", "workbench", "skill", "knowledge_base", "extension_package", "tool_service"}

    for i, r in enumerate(rows, 1):
        slug = r.get("slug", "")
        if not SLUG_RE.match(slug):
            errors.append(f"Row {i}: invalid slug {slug!r}")

        kind = r.get("asset_kind", "")
        if kind not in valid_kinds:
            errors.append(f"Row {i} ({slug}): invalid asset_kind {kind!r}")

        cid = r.get("capability_id", "")
        gap = r.get("explicit_gap_reason", "")
        if cid:
            if valid_caps and cid not in valid_caps:
                errors.append(f"Row {i} ({slug}): capability_id {cid!r} not in 108 reference set")
        else:
            if not gap:
                errors.append(f"Row {i} ({slug}): empty capability_id requires explicit_gap_reason")

        seats = [s for s in r.get("seat_ids", "").split(";") if s]
        for s in seats:
            if not SEAT_ID_RE.match(s):
                errors.append(f"Row {i} ({slug}): invalid seat_id {s!r}")

        vs = r.get("value_stream", "")
        if vs and valid_streams and vs not in valid_streams:
            errors.append(f"Row {i} ({slug}): invalid value_stream {vs!r}")

        reg_state = r.get("store_registry_state", "")
        if reg_state != "not_registered":
            errors.append(f"Row {i} ({slug}): store_registry_state must be 'not_registered' in initial supply map")

    return errors


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true", help="Fail if output is missing or stale")
    parser.add_argument("--out", type=Path, default=OUT_PATH)
    args = parser.parse_args()

    rows = build_supply_rows(REPO_ROOT)
    val_errors = validate_rows(rows)
    if val_errors:
        for err in val_errors[:20]:
            print(f"VALIDATION ERROR: {err}", file=sys.stderr)
        return 1

    rendered = render_csv(rows)

    if args.check:
        if not args.out.is_file():
            print(f"FAIL: supply map file missing at {args.out}", file=sys.stderr)
            return 1
        existing = args.out.read_text(encoding="utf-8")
        if existing != rendered:
            print(f"FAIL: supply map is stale at {args.out}", file=sys.stderr)
            return 1
        print(f"OK: capability supply map up to date ({len(rows)} rows, 22 columns).")
        return 0

    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(rendered, encoding="utf-8")
    print(f"Wrote capability supply map ({len(rows)} rows) -> {args.out.relative_to(REPO_ROOT)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
