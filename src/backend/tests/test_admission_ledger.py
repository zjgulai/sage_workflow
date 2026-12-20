"""WP-11: admission ledger — rule ledger validation, six-gate trace, tamper rejection."""

from __future__ import annotations

import json
import types
from pathlib import Path

import pytest
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
from sqlalchemy.pool import StaticPool

from app.core.database import Base
from app.models.refinery import SkillGateRun, SkillRevision, SkillRuleLedger, SkillSubmission
from app.services.admission_ledger import SIX_GATE_KINDS, verify_admission_ledger
from app.services.rule_ledger import validate_rule_ledger_row, validate_rule_ledger_rows, weaken_markers

REPO_ROOT = Path(__file__).resolve().parents[3]


def _row(**kw: str) -> types.SimpleNamespace:
    base = {"rule_code": "R001", "rule_text": "", "disposition": "MIGRATED", "reason": "", "evidence": ""}
    base.update(kw)
    return types.SimpleNamespace(**base)


# ── rule ledger validation ─────────────────────────────────────────────────────


def test_unresolved_rule_fails() -> None:
    errors = validate_rule_ledger_row(_row(disposition="UNRESOLVED"))
    assert any("UNRESOLVED" in e for e in errors)


def test_dropped_without_reason_fails_and_with_reason_passes() -> None:
    assert validate_rule_ledger_row(_row(disposition="DROPPED", reason=""))
    assert validate_rule_ledger_row(_row(disposition="DROPPED", reason="与目标技能无关")) == []


def test_rewritten_requires_evidence() -> None:
    errors = validate_rule_ledger_row(_row(disposition="REWRITTEN", rule_text="单票必须 >= 800 USD", evidence=""))
    assert any("evidence" in e for e in errors)


def test_rewritten_weakening_constraints_fails() -> None:
    original = "单票申报货值必须 >= 800 USD 时强制复核"
    weakened = "货值较高时需要复核"
    assert weaken_markers(original, weakened)  # markers lost
    errors = validate_rule_ledger_row(_row(disposition="REWRITTEN", rule_text=original, evidence=weakened))
    assert any("weakens" in e for e in errors)


def test_rewritten_preserving_constraints_passes() -> None:
    original = "单票申报货值必须 >= 800 USD 时强制复核"
    preserved = "单票申报货值必须 >= 800 USD 时须强制复核 HS 编码"
    assert weaken_markers(original, preserved) == []
    assert validate_rule_ledger_row(_row(disposition="REWRITTEN", rule_text=original, evidence=preserved)) == []


# ── real six-gate admission trace against an in-memory ledger ────────────────


@pytest.fixture(scope="module")
def traced_ledger():
    engine = create_engine("sqlite://", connect_args={"check_same_thread": False}, poolclass=StaticPool)
    Session = sessionmaker(autocommit=False, autoflush=False, bind=engine)
    Base.metadata.create_all(bind=engine)

    import sys

    if str(REPO_ROOT / "scripts") not in sys.path:
        sys.path.insert(0, str(REPO_ROOT / "scripts"))
    from run_admission_trace import run_admission_trace

    db = Session()
    result = run_admission_trace(db)
    yield db, result
    db.close()


def test_trace_produces_all_seven_tables_and_six_gates(traced_ledger) -> None:
    db, result = traced_ledger
    assert result["six_gate_all_passed"] is True
    assert set(result["gates"]) == set(SIX_GATE_KINDS)
    assert all(v == "pass" for v in result["gates"].values())
    assert verify_admission_ledger(db) == []


def test_every_gate_run_traces_to_revision_bundle_sha(traced_ledger) -> None:
    db, _result = traced_ledger
    revisions = {r.id: r for r in db.query(SkillRevision).all()}
    runs = db.query(SkillGateRun).all()
    assert runs
    for run in runs:
        assert run.revision_id in revisions
        assert run.bundle_sha256 == revisions[run.revision_id].bundle_sha256
        basis = (run.metrics_json or {}).get("frozen_basis")
        assert isinstance(basis, dict)
        assert basis["sage_commit"] == "d8b04e2"
        assert basis["store_commit"] == "abc5ce6"
        assert basis["wf_catalog_sha256"] == json.loads(
            (REPO_ROOT / "src/backend/app/data/market_catalog.json").read_text(encoding="utf-8")
        )["catalog_sha256"]


def test_zeroing_rule_ledgers_makes_assertion_fail(traced_ledger) -> None:
    db, _result = traced_ledger
    # Assertion is not vacuous: wipe the atomic rule ledger (uncommitted) and re-verify.
    assert len(db.query(SkillRuleLedger).all()) >= 1
    try:
        db.query(SkillRuleLedger).delete()
        db.flush()
        errors = verify_admission_ledger(db)
        assert any("skill_rule_ledgers" in e for e in errors)
    finally:
        db.rollback()
    assert verify_admission_ledger(db) == []


def test_tampered_gate_run_rejected(traced_ledger) -> None:
    db, result = traced_ledger
    sub = db.get(SkillSubmission, result["submission_id"])
    assert sub is not None
    target_runs = db.query(SkillGateRun).filter(SkillGateRun.gate_kind == "schema_doctor").all()
    originals = [g.bundle_sha256 for g in target_runs]
    try:
        for g in target_runs:
            g.bundle_sha256 = "0" * 64
        db.commit()
        errors = verify_admission_ledger(db)
        assert any("gate_run_sha_mismatch" in e for e in errors)

        from app.services.refinery_service import get_six_gate_summary, promote_submission

        summary = get_six_gate_summary(db, sub)
        assert summary["all_passed"] is False
        assert "schema_doctor" in summary["missing"]
        with pytest.raises(PermissionError):
            promote_submission(db, sub)
    finally:
        for g, sha in zip(target_runs, originals):
            g.bundle_sha256 = sha
        db.commit()


def test_alembic_upgrade_is_expand_only() -> None:
    versions_dir = REPO_ROOT / "src" / "backend" / "alembic" / "versions"
    new_rev = versions_dir / "20261220_0003_runtime_state_and_rulee_evidence.py"
    assert new_rev.is_file()
    for path in sorted(versions_dir.glob("*.py")):
        text = path.read_text(encoding="utf-8")
        upgrade_body = text.split("def upgrade", 1)[1].split("def downgrade", 1)[0]
        for forbidden in ("drop_table", "drop_column", "alter_column", "drop_constraint"):
            assert forbidden not in upgrade_body, f"{path.name} upgrade() must be expand-only ({forbidden})"
