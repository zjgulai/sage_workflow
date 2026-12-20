"""WP-10/WP-11 expand-only schema delta.

Revision ID: 20261220_0003
Revises: 20261206_0002
Create Date: 2026-12-20 12:00:00

Expand-Only: only adds a table and an additive column; never drops or alters
existing constraints in upgrade(). Existing rows get safe server defaults.
"""

from __future__ import annotations

from typing import Sequence, Union

from alembic import op
import sqlalchemy as sa

revision: str = "20261220_0003"
down_revision: Union[str, None] = "20261206_0002"
branch_labels: Union[str, Sequence[str], None] = None
depends_on: Union[str, Sequence[str], None] = None


def upgrade() -> None:
    bind = op.get_bind()
    inspector = sa.inspect(bind)
    tables = set(inspector.get_table_names())

    if "run_execution_idempotency" not in tables:
        op.create_table(
            "run_execution_idempotency",
            sa.Column("id", sa.String(36), primary_key=True),
            sa.Column("idempotency_key", sa.String(128), nullable=False),
            sa.Column("run_id", sa.String(36), nullable=False),
            sa.Column("request_fingerprint", sa.String(64), nullable=False, server_default=""),
            sa.Column("response_json", sa.JSON(), nullable=False),
            sa.Column("created_at", sa.DateTime(), nullable=False),
        )
        op.create_index(
            "ix_run_execution_idempotency_idempotency_key",
            "run_execution_idempotency",
            ["idempotency_key"],
            unique=True,
        )
        op.create_index("ix_run_execution_idempotency_run_id", "run_execution_idempotency", ["run_id"])

    if "skill_rule_ledgers" in tables:
        columns = {c["name"] for c in inspector.get_columns("skill_rule_ledgers")}
        if "evidence" not in columns:
            op.add_column(
                "skill_rule_ledgers",
                sa.Column("evidence", sa.Text(), nullable=False, server_default=""),
            )


def downgrade() -> None:
    # Expand-Only: 扩张性变更不回滚（旧读端忽略新增列/表）
    pass
