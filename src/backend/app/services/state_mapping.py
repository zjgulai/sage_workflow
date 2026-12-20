"""Runtime state mapping between this repo's internal enums and soul contract states (WP-10).

Soul contract state vocabulary (docs/contracts/sage-access-receipt-v1.schema.json):
- item states:    succeeded | failed | pending | unknown
- overall states: + partial_blocked
- plan states:    issued | claimed_pending | succeeded | partial_blocked | failed | superseded | expired

Hard rules:
- CON-06: `completed` / `accepted` are execution statuses only; they never mean
  business outcome (经营达标) or matter acceptance. Mapping to any outcome token
  is rejected by `validate_mapping_table`.
- `unknown` is never collapsed into succeeded/failed; timeouts use
  `error_code="operation-reconcile-required"` and stay `unknown` until reconciled.
- `partial_blocked` is derived at the projection layer; internal enums are not renamed.
"""

from __future__ import annotations

import hashlib
import re
from typing import Iterable, Mapping

from app.models.refinery import GATE_RUN_STATUSES
from app.models.workspace import JOB_STATUSES, WORKFLOW_RUN_STATUSES

CONTRACT_ITEM_STATES: tuple[str, ...] = ("succeeded", "failed", "pending", "unknown")
CONTRACT_OVERALL_STATES: tuple[str, ...] = ("succeeded", "failed", "pending", "unknown", "partial_blocked")
CONTRACT_PLAN_STATES: tuple[str, ...] = (
    "issued",
    "claimed_pending",
    "succeeded",
    "partial_blocked",
    "failed",
    "superseded",
    "expired",
)

OPERATION_RECONCILE_REQUIRED = "operation-reconcile-required"

# CON-06 red line: any target outside the contract vocabulary (e.g. 经营达标 / accepted) is invalid.
FORBIDDEN_OUTCOME_TOKENS: tuple[str, ...] = (
    "accepted",
    "business_outcome",
    "business_met",
    "经营达标",
    "结果达标",
)

RUN_STATUS_TO_CONTRACT: dict[str, str] = {
    "draft": "pending",
    "running": "pending",
    "completed": "succeeded",
    "failed": "failed",
    "cancelled": "failed",
    "unknown": "unknown",
}

JOB_STATUS_TO_CONTRACT: dict[str, str] = {
    "pending": "pending",
    "running": "pending",
    "completed": "succeeded",
    "failed": "failed",
    "blocked": "failed",
    "skipped": "pending",
    "unknown": "unknown",
}

GATE_RUN_STATUS_TO_CONTRACT: dict[str, str] = {
    # six-gate all_passed only accepts strict "pass"; "warn" therefore projects to failed (fail-closed)
    "pass": "succeeded",
    "warn": "failed",
    "fail": "failed",
    "running": "pending",
    "pending": "pending",
}

PLAN_AGGREGATE_RULES: tuple[dict[str, str], ...] = (
    {"when": "no_items", "contract_state": "pending"},
    {"when": "all_succeeded", "contract_state": "succeeded"},
    {"when": "any_failed", "contract_state": "failed"},
    {"when": "any_unknown", "contract_state": "unknown"},
    {"when": "some_succeeded_some_pending", "contract_state": "partial_blocked"},
    {"when": "all_pending", "contract_state": "pending"},
)

NOT_APPLICABLE: dict[str, dict[str, str]] = {
    "run_stop_state": {
        "status": "not_applicable",
        "reason": "本仓无 Credits/配额账本，D08-08 停跑事实不适用",
    },
    "quota_settlement_state": {
        "status": "not_applicable",
        "reason": "本仓无 Credits/配额账本，D08-08 释额事实不适用",
    },
    "receipt_reporting": {
        "status": "not_applicable",
        "owner": "desktop_host",
        "reason": "本仓不承担 Receipt 上报（桌面宿主职责）",
    },
    "matter_binding": {
        "status": "not_applicable",
        "owner": "sage_store",
        "reason": "事项绑定三则（不重跑/零加价/独立接收人）属 Sage/Store 职责",
    },
}

LEDGER_DOMAIN: dict[str, object] = {
    "scope": "supply_side_technical_ledger_only",
    "does_not_mirror": ["CompetencyEvidence"],
    "does_not_write": ["desktop_governance.0002_ud04_capability_ledger"],
}

CONTRACT_RUN_REF_PATTERN = re.compile(r"^R[0-9A-Z]{9}$")
_CONTRACT_RUN_ALPHABET = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"


def to_contract_run_ref(run_id: str) -> str:
    """Deterministically map a local UUID run id to soul's `R[0-9A-Z]{9}` reference."""
    digest = int(hashlib.sha256(str(run_id).encode("utf-8")).hexdigest(), 16)
    chars: list[str] = []
    for _ in range(9):
        digest, rem = divmod(digest, 36)
        chars.append(_CONTRACT_RUN_ALPHABET[rem])
    return "R" + "".join(chars)


def validate_mapping_table(table: Mapping[str, str], *, allowed_targets: Iterable[str] = CONTRACT_ITEM_STATES) -> list[str]:
    """Return validation errors; a CON-06 forbidden outcome target is an error."""
    allowed = set(allowed_targets)
    errors: list[str] = []
    for source, target in table.items():
        low = str(target).lower()
        if any(tok in low for tok in FORBIDDEN_OUTCOME_TOKENS) or target not in allowed:
            errors.append(f"CON-06 violation: {source!r} maps to non-contract/outcome target {target!r}")
    return errors


def map_run_status(status: str) -> str:
    try:
        return RUN_STATUS_TO_CONTRACT[status]
    except KeyError as exc:
        raise ValueError(f"unmapped WorkflowRun.status: {status!r}") from exc


def map_job_status(status: str) -> str:
    try:
        return JOB_STATUS_TO_CONTRACT[status]
    except KeyError as exc:
        raise ValueError(f"unmapped Job.status: {status!r}") from exc


def map_gate_run_status(status: str) -> str:
    try:
        return GATE_RUN_STATUS_TO_CONTRACT[status]
    except KeyError as exc:
        raise ValueError(f"unmapped SkillGateRun.status: {status!r}") from exc


def derive_overall_state(item_states: Iterable[str]) -> str:
    """Project job-level contract states into an overall receipt-style aggregate state."""
    states = list(item_states)
    if not states:
        return "pending"
    if all(s == "succeeded" for s in states):
        return "succeeded"
    if any(s == "failed" for s in states):
        return "failed"
    if any(s == "unknown" for s in states):
        return "unknown"
    if any(s == "succeeded" for s in states):
        return "partial_blocked"
    return "pending"


def mapping_artifact() -> dict[str, object]:
    """Machine-readable artifact mirrored at docs/api/workflow-runtime-state-mapping-v1.json."""
    return {
        "schema_version": "1.0",
        "description": "sage_workflow 内部运行态枚举 → Sage 契约态映射（WP-10）；completed/accepted 非经营达标（CON-06）",
        "contract_vocabularies": {
            "item_states": list(CONTRACT_ITEM_STATES),
            "overall_states": list(CONTRACT_OVERALL_STATES),
            "plan_states": list(CONTRACT_PLAN_STATES),
        },
        "tables": {
            "run": {"orm_enum": list(WORKFLOW_RUN_STATUSES), "mapping": RUN_STATUS_TO_CONTRACT},
            "job": {"orm_enum": list(JOB_STATUSES), "mapping": JOB_STATUS_TO_CONTRACT},
            "gate_run": {"orm_enum": list(GATE_RUN_STATUSES), "mapping": GATE_RUN_STATUS_TO_CONTRACT},
            "plan_aggregate": {"rules": [dict(r) for r in PLAN_AGGREGATE_RULES]},
        },
        "not_applicable": NOT_APPLICABLE,
        "ledger_domain": LEDGER_DOMAIN,
        "run_ref": {
            "pattern": CONTRACT_RUN_REF_PATTERN.pattern,
            "derivation": "R + base36(sha256(run_id)) last-9 (uppercase), deterministic",
            "reconcile_required_code": OPERATION_RECONCILE_REQUIRED,
        },
        "con_06_note": "completed/accepted 仅表示执行完成，不代表经营结果或事项受理；映射到 outcome 类目标即违约",
    }
