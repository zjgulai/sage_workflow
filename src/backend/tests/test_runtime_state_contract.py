"""WP-10: runtime state contract — enum mapping, CON-06 red line, unknown, idempotency, handoff."""

from __future__ import annotations

import json
from pathlib import Path

import fastapi
import pytest
from fastapi.testclient import TestClient
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
from sqlalchemy.pool import StaticPool

from app.core.database import Base, get_db
from app.models.refinery import GATE_RUN_STATUSES
from app.models.workspace import JOB_STATUSES, WORKFLOW_RUN_STATUSES
from app.services import state_mapping as sm
from app.services.skill_runner import SkillRunner

REPO_ROOT = Path(__file__).resolve().parents[3]
SKILLS_ROOT = str(REPO_ROOT / "skills")
ARTIFACT_PATH = REPO_ROOT / "docs" / "api" / "workflow-runtime-state-mapping-v1.json"


# ── 枚举穷举与工件对账 ───────────────────────────────────────────────────────


def test_run_status_mapping_exhaustive() -> None:
    assert set(sm.RUN_STATUS_TO_CONTRACT) == set(WORKFLOW_RUN_STATUSES)


def test_job_status_mapping_exhaustive() -> None:
    assert set(sm.JOB_STATUS_TO_CONTRACT) == set(JOB_STATUSES)


def test_gate_run_status_mapping_exhaustive() -> None:
    assert set(sm.GATE_RUN_STATUS_TO_CONTRACT) == set(GATE_RUN_STATUSES)


def test_all_mapping_targets_are_contract_item_states() -> None:
    for table in (sm.RUN_STATUS_TO_CONTRACT, sm.JOB_STATUS_TO_CONTRACT, sm.GATE_RUN_STATUS_TO_CONTRACT):
        assert sm.validate_mapping_table(table) == []


def test_mapping_artifact_matches_module() -> None:
    assert ARTIFACT_PATH.is_file(), "state mapping artifact missing"
    on_disk = json.loads(ARTIFACT_PATH.read_text(encoding="utf-8"))
    assert on_disk == sm.mapping_artifact()


def test_contract_artifact_declares_not_applicable_and_ledger_domain() -> None:
    on_disk = json.loads(ARTIFACT_PATH.read_text(encoding="utf-8"))
    na = on_disk["not_applicable"]
    assert na["run_stop_state"]["status"] == "not_applicable"
    assert na["quota_settlement_state"]["status"] == "not_applicable"
    assert na["receipt_reporting"]["owner"] == "desktop_host"
    assert na["matter_binding"]["owner"] == "sage_store"
    assert on_disk["ledger_domain"]["scope"] == "supply_side_technical_ledger_only"
    assert "CompetencyEvidence" in on_disk["ledger_domain"]["does_not_mirror"]


# ── CON-06 红线：completed/accepted 永远不是经营达标 ────────────────────────


def test_con06_completed_is_execution_state_not_outcome() -> None:
    assert sm.RUN_STATUS_TO_CONTRACT["completed"] == "succeeded"
    assert sm.JOB_STATUS_TO_CONTRACT["completed"] == "succeeded"
    for table in (sm.RUN_STATUS_TO_CONTRACT, sm.JOB_STATUS_TO_CONTRACT, sm.GATE_RUN_STATUS_TO_CONTRACT):
        for target in table.values():
            for token in sm.FORBIDDEN_OUTCOME_TOKENS:
                assert token not in target


def test_con06_mapping_completed_to_outcome_fails_validation() -> None:
    mutated = {**sm.RUN_STATUS_TO_CONTRACT, "completed": "经营达标"}
    errors = sm.validate_mapping_table(mutated)
    assert any("CON-06" in e for e in errors)
    mutated_accepted = {**sm.RUN_STATUS_TO_CONTRACT, "completed": "accepted"}
    assert sm.validate_mapping_table(mutated_accepted)


def test_derive_overall_state_never_collapses_unknown() -> None:
    assert sm.derive_overall_state(["succeeded", "succeeded"]) == "succeeded"
    assert sm.derive_overall_state(["succeeded", "unknown"]) == "unknown"
    assert sm.derive_overall_state(["succeeded", "failed"]) == "failed"
    assert sm.derive_overall_state(["succeeded", "pending"]) == "partial_blocked"
    assert sm.derive_overall_state(["pending", "pending"]) == "pending"
    assert sm.derive_overall_state([]) == "pending"


def test_contract_run_ref_matches_soul_pattern_and_is_deterministic() -> None:
    ref = sm.to_contract_run_ref("run-abc-123")
    assert sm.CONTRACT_RUN_REF_PATTERN.match(ref)
    assert ref == sm.to_contract_run_ref("run-abc-123")
    assert ref != sm.to_contract_run_ref("run-abc-124")


# ── typed handoff ────────────────────────────────────────────────────────────


def test_typed_handoff_rejects_output_violating_next_input_schema() -> None:
    runner = SkillRunner(skills_root=SKILLS_ROOT)
    results = runner.execute_chain(
        ["kee-anchor-based-text-splitter", "kee-semantic-bucketer"],
        {"content": "C1: A. C2: B.", "anchors": [{"text": "C1:"}, {"text": "C2:"}]},
        enforce_registry=False,
    )
    assert len(results) == 2
    assert results[0].status == "completed"
    assert results[1].status == "blocked"
    verdict = results[1].policy_verdict
    assert verdict["gate"] == "typed_handoff"
    assert verdict["reason"] == "input_contract_violation"
    assert verdict["from_skill"] == "kee-anchor-based-text-splitter"


def test_typed_handoff_fails_closed_on_unsupported_schema_keyword(tmp_path: Path) -> None:
    import yaml

    reg_path = REPO_ROOT / "layout" / "skill_runtime_registry.yaml"
    data = yaml.safe_load(reg_path.read_text(encoding="utf-8"))
    schema = data["skills"]["kee-semantic-bucketer"]["contract"]["input_schema"]
    schema["patternProperties"] = {"^x": {"type": "string"}}  # outside supported subset
    custom = tmp_path / "registry.yaml"
    custom.write_text(yaml.safe_dump(data), encoding="utf-8")

    runner = SkillRunner(skills_root=SKILLS_ROOT, registry_path=custom)
    results = runner.execute_chain(
        ["kee-anchor-based-text-splitter", "kee-semantic-bucketer"],
        {"content": "C1: A.", "anchors": [{"text": "C1:"}]},
        enforce_registry=False,
    )
    assert results[1].status == "blocked"
    assert results[1].policy_verdict["reason"] == "unsupported_schema"


def test_typed_handoff_fails_closed_on_remote_ref(tmp_path: Path) -> None:
    import yaml

    reg_path = REPO_ROOT / "layout" / "skill_runtime_registry.yaml"
    data = yaml.safe_load(reg_path.read_text(encoding="utf-8"))
    schema = data["skills"]["kee-semantic-bucketer"]["contract"]["input_schema"]
    schema["properties"]["skus"] = {"$ref": "https://example.com/schema.json#/skus"}
    custom = tmp_path / "registry.yaml"
    custom.write_text(yaml.safe_dump(data), encoding="utf-8")

    runner = SkillRunner(skills_root=SKILLS_ROOT, registry_path=custom)
    results = runner.execute_chain(
        ["kee-anchor-based-text-splitter", "kee-semantic-bucketer"],
        {"content": "C1: A.", "anchors": [{"text": "C1:"}]},
        enforce_registry=False,
    )
    assert results[1].status == "blocked"
    assert results[1].policy_verdict["reason"] == "unsupported_schema"


# ── API：幂等、取消、未知态聚合 ──────────────────────────────────────────────


@pytest.fixture()
def api_client(monkeypatch):
    from app.api import workspaces as ws_module

    engine = create_engine("sqlite://", connect_args={"check_same_thread": False}, poolclass=StaticPool)
    TestingSession = sessionmaker(autocommit=False, autoflush=False, bind=engine)
    Base.metadata.create_all(bind=engine)

    def override_get_db():
        db = TestingSession()
        try:
            yield db
        finally:
            db.close()

    app = fastapi.FastAPI()
    app.include_router(ws_module.router)
    app.dependency_overrides[get_db] = override_get_db
    client = TestClient(app)
    yield client, TestingSession, monkeypatch
    app.dependency_overrides.clear()


def _create_run(client: TestClient) -> tuple[str, str]:
    ws = client.post("/api/workspaces/", json={"name": "wp10 ws"}).json()["data"]["id"]
    run = client.post(
        "/api/workspaces/runs",
        json={"workspace_id": ws, "template_id": "operations-optimization", "goal": "wp10"},
    ).json()["data"]["id"]
    return ws, run


def test_idempotency_key_replay_does_not_reexecute(api_client) -> None:
    client, TestingSession, monkeypatch = api_client
    calls: list[list[str]] = []

    def counting_chain(self, skill_names, *args, **kwargs):
        calls.append(list(skill_names))
        return []

    monkeypatch.setattr(SkillRunner, "execute_chain", counting_chain)

    _, run_id = _create_run(client)
    headers = {"Idempotency-Key": "idem-key-001"}
    first = client.post(f"/api/workspaces/runs/{run_id}/execute", params={"real": "true"}, headers=headers)
    assert first.status_code == 200
    assert len(calls) == 1

    second = client.post(f"/api/workspaces/runs/{run_id}/execute", params={"real": "true"}, headers=headers)
    assert second.status_code == 200
    assert second.json() == first.json()
    assert len(calls) == 1, "same Idempotency-Key must not trigger a second execution"


def test_idempotency_key_conflict_on_different_run_returns_409(api_client) -> None:
    client, _, monkeypatch = api_client
    monkeypatch.setattr(SkillRunner, "execute_chain", lambda self, names, *a, **k: [])

    _, run_a = _create_run(client)
    _, run_b = _create_run(client)
    headers = {"Idempotency-Key": "idem-key-002"}
    assert client.post(f"/api/workspaces/runs/{run_a}/execute", params={"real": "true"}, headers=headers).status_code == 200
    conflict = client.post(f"/api/workspaces/runs/{run_b}/execute", params={"real": "true"}, headers=headers)
    assert conflict.status_code == 409


def test_cancel_endpoint_controlled_transitions(api_client) -> None:
    client, _, _ = api_client
    _, run_id = _create_run(client)
    resp = client.post(f"/api/workspaces/runs/{run_id}/cancel")
    assert resp.status_code == 200
    data = resp.json()["data"]
    assert data["status"] == "cancelled"
    assert data["contract_state"] == "failed"
    assert sm.CONTRACT_RUN_REF_PATTERN.match(data["contract_run_ref"])

    again = client.post(f"/api/workspaces/runs/{run_id}/cancel")
    assert again.status_code == 409

    _, run2 = _create_run(client)
    client.patch(f"/api/workspaces/runs/{run2}/status", params={"status": "completed"})
    assert client.post(f"/api/workspaces/runs/{run2}/cancel").status_code == 409


def test_timeout_job_marks_run_unknown_not_completed(api_client) -> None:
    client, _, monkeypatch = api_client
    from app.services.skill_runner import ExecutionResult

    def chain_with_unknown(self, skill_names, *args, **kwargs):
        return [
            ExecutionResult(skill_name=skill_names[0], status="completed", output={"ok": True}),
            ExecutionResult(skill_name=skill_names[1], status="unknown", error="TimeoutError", error_code="operation-reconcile-required"),
        ] + [ExecutionResult(skill_name=n, status="completed", output={}) for n in skill_names[2:]]

    monkeypatch.setattr(SkillRunner, "execute_chain", chain_with_unknown)
    _, run_id = _create_run(client)
    resp = client.post(f"/api/workspaces/runs/{run_id}/execute", params={"real": "true"})
    assert resp.status_code == 200
    data = resp.json()["data"]
    assert data["status"] == "unknown"
    assert data["contract_state"] == "unknown"
