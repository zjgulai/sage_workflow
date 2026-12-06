"""Add Skill Refinery Workbench & Telemetry tables.

Revision ID: 20261206_0002
Revises: 950b2559827c
Create Date: 2026-12-06 23:40:00
"""

from __future__ import annotations

from typing import Sequence, Union

from alembic import op
import sqlalchemy as sa

revision: str = "20261206_0002"
down_revision: Union[str, None] = "950b2559827c"
branch_labels: Union[str, Sequence[str], None] = None
depends_on: Union[str, Sequence[str], None] = None


def _existing_tables() -> set[str]:
    bind = op.get_bind()
    return set(sa.inspect(bind).get_table_names())


def upgrade() -> None:
    existing = _existing_tables()

    # Ensure core workspace tables exist on an empty database
    if "users" not in existing:
        op.create_table(
            "users",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("username", sa.String(100), nullable=False, unique=True),
            sa.Column("email", sa.String(255), nullable=True, unique=True),
            sa.Column("hashed_password", sa.String(255), nullable=False),
            sa.Column("display_name", sa.String(255), nullable=False, server_default=""),
            sa.Column("is_active", sa.Boolean(), nullable=False, server_default=sa.true()),
            sa.Column("created_at", sa.DateTime(), nullable=False),
        )
    if "workspaces" not in existing:
        op.create_table(
            "workspaces",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("name", sa.String(255), nullable=False),
            sa.Column("user_id", sa.String(36), sa.ForeignKey("users.id"), nullable=True),
            sa.Column("created_at", sa.DateTime(), nullable=False),
            sa.Column("updated_at", sa.DateTime(), nullable=False),
        )
    if "workflow_runs" not in existing:
        op.create_table(
            "workflow_runs",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("workspace_id", sa.String(36), sa.ForeignKey("workspaces.id"), nullable=False),
            sa.Column("template_id", sa.String(100), nullable=False),
            sa.Column("goal", sa.Text(), nullable=False, server_default=""),
            sa.Column("status", sa.String(20), nullable=False, server_default="draft"),
            sa.Column("created_at", sa.DateTime(), nullable=False),
            sa.Column("updated_at", sa.DateTime(), nullable=False),
        )
    if "jobs" not in existing:
        op.create_table(
            "jobs",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("workflow_run_id", sa.String(36), sa.ForeignKey("workflow_runs.id"), nullable=False),
            sa.Column("skill_name", sa.String(255), nullable=False),
            sa.Column("status", sa.String(20), nullable=False, server_default="pending"),
            sa.Column("input_payload", sa.JSON(), nullable=False),
            sa.Column("output_payload", sa.JSON(), nullable=False),
            sa.Column("error_message", sa.Text(), nullable=False, server_default=""),
            sa.Column("created_at", sa.DateTime(), nullable=False),
        )
    if "uploads" not in existing:
        op.create_table(
            "uploads",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("workspace_id", sa.String(36), sa.ForeignKey("workspaces.id"), nullable=False),
            sa.Column("filename", sa.String(255), nullable=False),
            sa.Column("content_type", sa.String(100), nullable=False),
            sa.Column("storage_path", sa.String(500), nullable=False),
            sa.Column("file_size", sa.Integer(), nullable=False, server_default="0"),
            sa.Column("parsed_schema", sa.JSON(), nullable=False),
            sa.Column("row_count", sa.Integer(), nullable=False, server_default="0"),
            sa.Column("created_at", sa.DateTime(), nullable=False),
        )
    if "reports" not in existing:
        op.create_table(
            "reports",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("workflow_run_id", sa.String(36), sa.ForeignKey("workflow_runs.id"), nullable=False, unique=True),
            sa.Column("title", sa.String(255), nullable=False),
            sa.Column("summary", sa.Text(), nullable=False, server_default=""),
            sa.Column("evidence", sa.JSON(), nullable=False),
            sa.Column("actions", sa.JSON(), nullable=False),
            sa.Column("next_recommendations", sa.JSON(), nullable=False),
            sa.Column("verdict", sa.String(20), nullable=False, server_default=""),
            sa.Column("score", sa.Float(), nullable=False, server_default="0"),
            sa.Column("created_at", sa.DateTime(), nullable=False),
        )
    if "teams" not in existing:
        op.create_table(
            "teams",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("name", sa.String(255), nullable=False),
            sa.Column("slug", sa.String(100), nullable=False, unique=True),
            sa.Column("description", sa.Text(), nullable=False, server_default=""),
            sa.Column("created_by", sa.String(36), sa.ForeignKey("users.id"), nullable=False),
            sa.Column("created_at", sa.DateTime(), nullable=False),
        )
    if "team_members" not in existing:
        op.create_table(
            "team_members",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("team_id", sa.String(36), sa.ForeignKey("teams.id", ondelete="CASCADE"), nullable=False),
            sa.Column("user_id", sa.String(36), sa.ForeignKey("users.id", ondelete="CASCADE"), nullable=False),
            sa.Column("role", sa.String(20), nullable=False, server_default="member"),
            sa.Column("joined_at", sa.DateTime(), nullable=False),
        )

    # Refinery workbench tables
    if "skill_submissions" not in existing:
        op.create_table(
            "skill_submissions",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("slug", sa.String(120), nullable=False, index=True),
            sa.Column("target_skill_name", sa.String(120), nullable=False, index=True),
            sa.Column("display_name", sa.String(200), nullable=False, server_default=""),
            sa.Column("intake_source_type", sa.String(40), nullable=False),
            sa.Column("intake_source_ref", sa.String(500), nullable=False, server_default=""),
            sa.Column("triage_decision", sa.String(32), nullable=False, server_default="pending"),
            sa.Column("merge_target_skill", sa.String(120), nullable=True),
            sa.Column("triage_note", sa.Text(), nullable=False, server_default=""),
            sa.Column("eval_grade", sa.String(8), nullable=False, server_default="L1"),
            sa.Column("eval_axes_json", sa.JSON(), nullable=False),
            sa.Column("assigned_scenario", sa.String(64), nullable=True),
            sa.Column("assigned_sub", sa.String(64), nullable=True),
            sa.Column("assigned_experts", sa.JSON(), nullable=False),
            sa.Column("state", sa.String(32), nullable=False, server_default="ingested", index=True),
            sa.Column("current_revision_id", sa.String(36), nullable=True),
            sa.Column("created_by", sa.String(36), nullable=True),
            sa.Column("created_at", sa.DateTime(), nullable=False),
            sa.Column("updated_at", sa.DateTime(), nullable=False),
        )
    if "skill_revisions" not in existing:
        op.create_table(
            "skill_revisions",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("submission_id", sa.String(36), sa.ForeignKey("skill_submissions.id", ondelete="CASCADE"), nullable=False, index=True),
            sa.Column("rev_number", sa.Integer(), nullable=False, server_default="1"),
            sa.Column("bundle_sha256", sa.String(64), nullable=False, server_default=""),
            sa.Column("compiled_md_sha256", sa.String(64), nullable=False, server_default=""),
            sa.Column("compiled_md_chars", sa.Integer(), nullable=False, server_default="0"),
            sa.Column("bundle_file_count", sa.Integer(), nullable=False, server_default="1"),
            sa.Column("parent_revision_id", sa.String(36), nullable=True),
            sa.Column("change_note", sa.Text(), nullable=False, server_default=""),
            sa.Column("created_at", sa.DateTime(), nullable=False),
        )
    if "skill_gate_runs" not in existing:
        op.create_table(
            "skill_gate_runs",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("revision_id", sa.String(36), sa.ForeignKey("skill_revisions.id", ondelete="CASCADE"), nullable=False, index=True),
            sa.Column("bundle_sha256", sa.String(64), nullable=False, server_default=""),
            sa.Column("gate_kind", sa.String(40), nullable=False, index=True),
            sa.Column("status", sa.String(20), nullable=False, server_default="pending"),
            sa.Column("score", sa.Float(), nullable=False, server_default="0"),
            sa.Column("findings_json", sa.JSON(), nullable=False),
            sa.Column("metrics_json", sa.JSON(), nullable=False),
            sa.Column("duration_ms", sa.Float(), nullable=False, server_default="0"),
            sa.Column("cost_usd", sa.Float(), nullable=False, server_default="0"),
            sa.Column("created_at", sa.DateTime(), nullable=False),
        )
    if "skill_rule_ledgers" not in existing:
        op.create_table(
            "skill_rule_ledgers",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("submission_id", sa.String(36), sa.ForeignKey("skill_submissions.id", ondelete="CASCADE"), nullable=False, index=True),
            sa.Column("revision_id", sa.String(36), nullable=True),
            sa.Column("rule_code", sa.String(32), nullable=False),
            sa.Column("source_anchor", sa.String(120), nullable=False, server_default=""),
            sa.Column("rule_text", sa.Text(), nullable=False),
            sa.Column("disposition", sa.String(20), nullable=False, server_default="UNRESOLVED"),
            sa.Column("destination_anchor", sa.String(120), nullable=False, server_default=""),
            sa.Column("reason", sa.Text(), nullable=False, server_default=""),
            sa.Column("updated_at", sa.DateTime(), nullable=False),
        )
    if "skill_routing_cases" not in existing:
        op.create_table(
            "skill_routing_cases",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("submission_id", sa.String(36), sa.ForeignKey("skill_submissions.id", ondelete="CASCADE"), nullable=False, index=True),
            sa.Column("kind", sa.String(20), nullable=False),
            sa.Column("query", sa.Text(), nullable=False),
            sa.Column("avoid_skill", sa.String(120), nullable=True),
            sa.Column("expected_skill", sa.String(120), nullable=True),
            sa.Column("created_at", sa.DateTime(), nullable=False),
        )
    if "skill_market_telemetry" not in existing:
        op.create_table(
            "skill_market_telemetry",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("day", sa.String(10), nullable=False, index=True),
            sa.Column("skill_id", sa.String(120), nullable=False, index=True),
            sa.Column("version", sa.String(40), nullable=False, server_default="1.0.0"),
            sa.Column("preview_count", sa.Integer(), nullable=False, server_default="0"),
            sa.Column("bundle_download_count", sa.Integer(), nullable=False, server_default="0"),
            sa.Column("updated_at", sa.DateTime(), nullable=False),
        )
    if "skill_retro_events" not in existing:
        op.create_table(
            "skill_retro_events",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("skill_name", sa.String(120), nullable=False, index=True),
            sa.Column("phenomenon", sa.Text(), nullable=False),
            sa.Column("root_cause", sa.Text(), nullable=False, server_default=""),
            sa.Column("countermeasure", sa.Text(), nullable=False, server_default=""),
            sa.Column("recurrence_count", sa.Integer(), nullable=False, server_default="1"),
            sa.Column("status", sa.String(24), nullable=False, server_default="open"),
            sa.Column("linked_submission_id", sa.String(36), nullable=True),
            sa.Column("created_by", sa.String(36), nullable=True),
            sa.Column("created_at", sa.DateTime(), nullable=False),
            sa.Column("updated_at", sa.DateTime(), nullable=False),
        )


def downgrade() -> None:
    for tbl in (
        "skill_retro_events",
        "skill_market_telemetry",
        "skill_routing_cases",
        "skill_rule_ledgers",
        "skill_gate_runs",
        "skill_revisions",
        "skill_submissions",
    ):
        op.drop_table(tbl)
