from __future__ import annotations

from datetime import datetime, timezone
from uuid import uuid4

from sqlalchemy import DateTime, Float, ForeignKey, Integer, JSON, String, Text
from sqlalchemy.orm import Mapped, mapped_column, relationship

from app.core.database import Base


def _utc_now() -> datetime:
    return datetime.now(timezone.utc)


def _uuid() -> str:
    return str(uuid4())


# Enum choices mirrored into docs/api/workflow-runtime-state-mapping-v1.json (WP-10).
GATE_RUN_STATUSES: tuple[str, ...] = ("pass", "warn", "fail", "running", "pending")


class SkillSubmission(Base):
    __tablename__ = "skill_submissions"

    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=_uuid)
    slug: Mapped[str] = mapped_column(String(120), index=True)
    target_skill_name: Mapped[str] = mapped_column(String(120), index=True)
    display_name: Mapped[str] = mapped_column(String(200), default="")
    intake_source_type: Mapped[str] = mapped_column(String(40))  # upload_zip | paste_md | github_url | sanbao_alignment | local_inventory
    intake_source_ref: Mapped[str] = mapped_column(String(500), default="")
    triage_decision: Mapped[str] = mapped_column(String(32), default="pending")  # pending | create_new | merge_existing | doc_only | reject
    merge_target_skill: Mapped[str | None] = mapped_column(String(120), nullable=True)
    triage_note: Mapped[str] = mapped_column(Text, default="")
    eval_grade: Mapped[str] = mapped_column(String(8), default="L1")  # L1 | L2 | L3
    eval_axes_json: Mapped[dict] = mapped_column(JSON, default=dict)
    assigned_scenario: Mapped[str | None] = mapped_column(String(64), nullable=True)
    assigned_sub: Mapped[str | None] = mapped_column(String(64), nullable=True)
    assigned_experts: Mapped[list] = mapped_column(JSON, default=list)
    state: Mapped[str] = mapped_column(String(32), default="ingested", index=True)
    # ingested | triaged | refining | verifying | canary_staged | promoted_to_git | archived | closed_rejected
    current_revision_id: Mapped[str | None] = mapped_column(String(36), nullable=True)
    created_by: Mapped[str | None] = mapped_column(String(36), nullable=True)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=_utc_now)
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=_utc_now, onupdate=_utc_now)

    revisions = relationship("SkillRevision", back_populates="submission", cascade="all, delete-orphan")
    rule_ledgers = relationship("SkillRuleLedger", back_populates="submission", cascade="all, delete-orphan")
    routing_cases = relationship("SkillRoutingCase", back_populates="submission", cascade="all, delete-orphan")


class SkillRevision(Base):
    __tablename__ = "skill_revisions"

    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=_uuid)
    submission_id: Mapped[str] = mapped_column(String(36), ForeignKey("skill_submissions.id", ondelete="CASCADE"), index=True)
    rev_number: Mapped[int] = mapped_column(Integer, default=1)
    bundle_sha256: Mapped[str] = mapped_column(String(64), default="")
    compiled_md_sha256: Mapped[str] = mapped_column(String(64), default="")
    compiled_md_chars: Mapped[int] = mapped_column(Integer, default=0)
    bundle_file_count: Mapped[int] = mapped_column(Integer, default=1)
    parent_revision_id: Mapped[str | None] = mapped_column(String(36), nullable=True)
    change_note: Mapped[str] = mapped_column(Text, default="")
    created_at: Mapped[datetime] = mapped_column(DateTime, default=_utc_now)

    submission = relationship("SkillSubmission", back_populates="revisions")
    gate_runs = relationship("SkillGateRun", back_populates="revision", cascade="all, delete-orphan")


class SkillGateRun(Base):
    __tablename__ = "skill_gate_runs"

    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=_uuid)
    revision_id: Mapped[str] = mapped_column(String(36), ForeignKey("skill_revisions.id", ondelete="CASCADE"), index=True)
    bundle_sha256: Mapped[str] = mapped_column(String(64), default="")
    gate_kind: Mapped[str] = mapped_column(String(40), index=True)
    # triage_dedup | security_spector | schema_doctor | rule_fidelity | routing_sandbox | graded_eval
    status: Mapped[str] = mapped_column(String(20), default="pending")  # pass | warn | fail | running | pending
    score: Mapped[float] = mapped_column(Float, default=0.0)
    findings_json: Mapped[list] = mapped_column(JSON, default=list)
    metrics_json: Mapped[dict] = mapped_column(JSON, default=dict)
    duration_ms: Mapped[float] = mapped_column(Float, default=0.0)
    cost_usd: Mapped[float] = mapped_column(Float, default=0.0)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=_utc_now)

    revision = relationship("SkillRevision", back_populates="gate_runs")


class SkillRuleLedger(Base):
    __tablename__ = "skill_rule_ledgers"

    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=_uuid)
    submission_id: Mapped[str] = mapped_column(String(36), ForeignKey("skill_submissions.id", ondelete="CASCADE"), index=True)
    revision_id: Mapped[str] = mapped_column(String(36), nullable=True)
    rule_code: Mapped[str] = mapped_column(String(32))
    source_anchor: Mapped[str] = mapped_column(String(120), default="")
    rule_text: Mapped[str] = mapped_column(Text)
    disposition: Mapped[str] = mapped_column(String(20), default="UNRESOLVED")  # UNRESOLVED | MIGRATED | REWRITTEN | DROPPED
    destination_anchor: Mapped[str] = mapped_column(String(120), default="")
    reason: Mapped[str] = mapped_column(Text, default="")
    evidence: Mapped[str] = mapped_column(Text, default="")  # WP-11: 改写证据文本（REWRITTEN 必填且不得降约束强度）
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=_utc_now, onupdate=_utc_now)

    submission = relationship("SkillSubmission", back_populates="rule_ledgers")


class SkillRoutingCase(Base):
    __tablename__ = "skill_routing_cases"

    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=_uuid)
    submission_id: Mapped[str] = mapped_column(String(36), ForeignKey("skill_submissions.id", ondelete="CASCADE"), index=True)
    kind: Mapped[str] = mapped_column(String(20))  # positive | hard_negative
    query: Mapped[str] = mapped_column(Text)
    avoid_skill: Mapped[str | None] = mapped_column(String(120), nullable=True)
    expected_skill: Mapped[str | None] = mapped_column(String(120), nullable=True)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=_utc_now)

    submission = relationship("SkillSubmission", back_populates="routing_cases")


class SkillMarketTelemetry(Base):
    __tablename__ = "skill_market_telemetry"

    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=_uuid)
    day: Mapped[str] = mapped_column(String(10), index=True)  # YYYY-MM-DD
    skill_id: Mapped[str] = mapped_column(String(120), index=True)
    version: Mapped[str] = mapped_column(String(40), default="1.0.0")
    preview_count: Mapped[int] = mapped_column(Integer, default=0)
    bundle_download_count: Mapped[int] = mapped_column(Integer, default=0)
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=_utc_now, onupdate=_utc_now)


class SkillRetroEvent(Base):
    __tablename__ = "skill_retro_events"

    id: Mapped[str] = mapped_column(String(36), primary_key=True, default=_uuid)
    skill_name: Mapped[str] = mapped_column(String(120), index=True)
    phenomenon: Mapped[str] = mapped_column(Text)
    root_cause: Mapped[str] = mapped_column(Text, default="")
    countermeasure: Mapped[str] = mapped_column(Text, default="")
    recurrence_count: Mapped[int] = mapped_column(Integer, default=1)
    status: Mapped[str] = mapped_column(String(24), default="open")  # open | refining | resolved
    linked_submission_id: Mapped[str | None] = mapped_column(String(36), nullable=True)
    created_by: Mapped[str | None] = mapped_column(String(36), nullable=True)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=_utc_now)
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=_utc_now, onupdate=_utc_now)
