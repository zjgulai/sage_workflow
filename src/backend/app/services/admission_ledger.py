"""Admission ledger verification (WP-11).

The persistent supply-side ledger (data/lute_starlink.db, local runtime state,
gitignored) must carry at least one real six-gate admission run:
  skill_submissions, skill_revisions, skill_gate_runs, skill_rule_ledgers,
  skill_routing_cases, workflow_runs, jobs.

Assertions (fail-closed; any violation returns an error string):
- every required table has >= 1 row;
- every skill_gate_runs row traces back to its revision with matching bundle_sha256;
- all six gate kinds are recorded for at least one revision;
- every gate run metrics_json carries the frozen basis triple;
- rule ledger rows pass `validate_rule_ledger_rows` (no UNRESOLVED, no reasonless
  DROPPED, no constraint-weakening REWRITTEN).
"""

from __future__ import annotations

from sqlalchemy import text
from sqlalchemy.orm import Session

from app.models.refinery import (
    SkillGateRun,
    SkillRevision,
    SkillRuleLedger,
    SkillRoutingCase,
    SkillSubmission,
)
from app.models.workspace import Job, WorkflowRun
from app.services.rule_ledger import validate_rule_ledger_rows

REQUIRED_TABLES: tuple[tuple[str, type[object]], ...] = (
    ("skill_submissions", SkillSubmission),
    ("skill_revisions", SkillRevision),
    ("skill_gate_runs", SkillGateRun),
    ("skill_rule_ledgers", SkillRuleLedger),
    ("skill_routing_cases", SkillRoutingCase),
    ("workflow_runs", WorkflowRun),
    ("jobs", Job),
)

SIX_GATE_KINDS: tuple[str, ...] = (
    "triage_dedup",
    "security_spector",
    "schema_doctor",
    "rule_fidelity",
    "routing_sandbox",
    "graded_eval",
)

FROZEN_BASIS_KEYS: tuple[str, ...] = ("sage_commit", "store_commit", "wf_catalog_sha256")


def verify_admission_ledger(db: Session) -> list[str]:
    errors: list[str] = []

    for table in ("skill_submissions", "skill_revisions", "skill_gate_runs", "skill_rule_ledgers", "skill_routing_cases", "workflow_runs", "jobs"):
        count = int(db.execute(text(f"SELECT COUNT(*) FROM {table}")).scalar() or 0)
        if count < 1:
            errors.append(f"empty_table:{table}")

    revisions = {r.id: r for r in db.query(SkillRevision).all()}
    gate_runs = db.query(SkillGateRun).all()
    for g in gate_runs:
        rev = revisions.get(g.revision_id)
        if rev is None:
            errors.append(f"gate_run_missing_revision:{g.id}")
            continue
        if g.bundle_sha256 != rev.bundle_sha256:
            errors.append(f"gate_run_sha_mismatch:{g.id}:{g.gate_kind}")
        metrics = g.metrics_json if isinstance(g.metrics_json, dict) else {}
        basis = metrics.get("frozen_basis")
        if not isinstance(basis, dict) or any(not basis.get(k) for k in FROZEN_BASIS_KEYS):
            errors.append(f"gate_run_missing_frozen_basis:{g.id}:{g.gate_kind}")

    kinds_by_revision: dict[str, set[str]] = {}
    for g in gate_runs:
        rev = revisions.get(g.revision_id)
        if rev is not None and g.bundle_sha256 == rev.bundle_sha256:
            kinds_by_revision.setdefault(g.revision_id, set()).add(g.gate_kind)
    if not any(set(SIX_GATE_KINDS) <= kinds for kinds in kinds_by_revision.values()):
        errors.append("no_revision_with_all_six_gates")

    errors.extend(validate_rule_ledger_rows(db.query(SkillRuleLedger).all()))
    return errors
