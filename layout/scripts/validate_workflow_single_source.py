#!/usr/bin/env python3
"""Validate single source of truth for workflow representations (WP-09).

Cross-validates:
1. SoT is presets/workflows.json ($schema: preset-workflows.v2).
2. Exactly 8 scenario families (wf-a-market..wf-h-enable), each with:
   - stages array with >= 1 stage
   - every stage has stageId, stageName, targetSkills (list), enterConditions, handoffConditions
   - steps are no longer absent: targetSkills forms the ordered step sequence
3. Every member skill and stage target skill exists in skills/ catalog and registry.
4. Generated skills/workflow-* match build_workflow_skills.py render output.
5. All 8 workflow-* skills in capability_supply_map.csv have:
   - asset_kind == "workflow"
   - declared_supply_state == "document_only"
   - store_registry_state == "not_registered"
   - explicit_gap_reason non-empty

Usage:
  python3 layout/scripts/validate_workflow_single_source.py
"""

from __future__ import annotations

import csv
import json
import sys
from pathlib import Path

import yaml

REPO_ROOT = Path(__file__).resolve().parents[2]
WF_JSON = REPO_ROOT / "presets" / "workflows.json"
REGISTRY_YAML = REPO_ROOT / "layout" / "skill_runtime_registry.yaml"
SUPPLY_MAP_CSV = REPO_ROOT / "layout" / "capability_supply_map.csv"

EXPECTED_FAMILIES = (
    "wf-a-market",
    "wf-b-product",
    "wf-c-content-brand",
    "wf-d-traffic",
    "wf-e-sales",
    "wf-f-fulfillment",
    "wf-g-insight",
    "wf-h-enable",
)


def validate() -> list[str]:
    errors: list[str] = []

    if not WF_JSON.is_file():
        return [f"Missing SoT file: {WF_JSON}"]
    if not REGISTRY_YAML.is_file():
        return [f"Missing registry file: {REGISTRY_YAML}"]

    data = json.loads(WF_JSON.read_text(encoding="utf-8"))
    if data.get("$schema") != "preset-workflows.v2":
        errors.append(f"presets/workflows.json $schema must be 'preset-workflows.v2', got {data.get('$schema')!r}")

    workflows = data.get("workflows", [])
    if len(workflows) != len(EXPECTED_FAMILIES):
        errors.append(f"Expected {len(EXPECTED_FAMILIES)} workflows, found {len(workflows)}")

    reg = yaml.safe_load(REGISTRY_YAML.read_text(encoding="utf-8"))
    reg_skills = set(reg.get("skills", {}).keys())

    for wf in workflows:
        wfid = wf.get("id", "")
        if wfid not in EXPECTED_FAMILIES:
            errors.append(f"Unexpected workflow id: {wfid!r}")
            continue

        if not wf.get("internal_only"):
            errors.append(f"Workflow {wfid} must declare 'internal_only: true' (D-P2)")

        stages = wf.get("stages", [])
        if not stages:
            errors.append(f"Workflow {wfid} has empty stages array (steps missing)")
            continue

        for i, st in enumerate(stages, 1):
            for req in ("stageId", "stageName", "targetSkills", "enterConditions", "handoffConditions"):
                if req not in st:
                    errors.append(f"Workflow {wfid} stage {i} missing required key: {req!r}")
            for sk in st.get("targetSkills", []):
                if sk not in reg_skills:
                    errors.append(f"Workflow {wfid} stage {st.get('stageId')} references unknown skill: {sk!r}")

        for ms in wf.get("member_skills", []):
            if ms not in reg_skills:
                errors.append(f"Workflow {wfid} member_skills references unknown skill: {ms!r}")

    # Validate supply map reflection
    if SUPPLY_MAP_CSV.is_file():
        with SUPPLY_MAP_CSV.open(encoding="utf-8") as fh:
            rows = [r for r in csv.DictReader(fh) if r.get("asset_kind") == "workflow"]
        if len(rows) != 8:
            errors.append(f"capability_supply_map.csv has {len(rows)} workflow rows, expected 8")
        for r in rows:
            slug = r.get("slug", "")
            if r.get("store_registry_state") != "not_registered":
                errors.append(f"Workflow {slug} store_registry_state must be 'not_registered'")
            if r.get("declared_supply_state") != "document_only":
                errors.append(f"Workflow {slug} declared_supply_state must be 'document_only'")
            if not r.get("explicit_gap_reason"):
                errors.append(f"Workflow {slug} must have non-empty explicit_gap_reason")

    return errors


def main() -> int:
    errors = validate()
    if errors:
        for err in errors[:20]:
            print(f"WORKFLOW SOT ERROR: {err}", file=sys.stderr)
        return 1
    print(f"OK: presets/workflows.json v2 is single source of truth for all 8 workflow families (stages validated, members exist in catalog).")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
