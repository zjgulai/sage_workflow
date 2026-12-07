"""S4 xpert exam-pack, cache/budget-lock, aggregation, and API integration tests."""

from __future__ import annotations

import json
import os
import sys
import tempfile
from pathlib import Path

import pytest
import yaml
from fastapi.testclient import TestClient
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker
from sqlalchemy.pool import StaticPool

from app.core.database import Base, get_db
from app.main import app
from app.services.xpert_eval_service import build_exam_plan, choose_existing_skill_path, write_runtime_cohort

REPO_ROOT = Path(__file__).resolve().parents[3]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from skills._shared.xpert_eval_harness import (  # noqa: E402
    BudgetExceeded,
    BudgetLock,
    FingerprintCache,
    judge_cache_key,
    parse_rubrics_fill,
    summarize_light_judge,
)

client = TestClient(app)


def _setup_test_db():
    engine = create_engine("sqlite://", connect_args={"check_same_thread": False}, poolclass=StaticPool)
    testing_session = sessionmaker(autocommit=False, autoflush=False, bind=engine)
    Base.metadata.create_all(bind=engine)

    def override_get_db():
        db = testing_session()
        try:
            yield db
        finally:
            db.close()

    app.dependency_overrides[get_db] = override_get_db


def test_exam_pack_registry_contract() -> None:
    packs = json.loads((REPO_ROOT / "eval/tasks/xpert_exam_packs.json").read_text(encoding="utf-8"))
    assert packs["schema_version"] == "xpert-exam-packs-v1"
    assert len(packs["s2_scenario_map"]) == 96
    assert len(packs["families"]) == 8
    for key, family in packs["families"].items():
        benchmarks = family["benchmarks"]
        assert 3 <= len(benchmarks) <= 5
        assert len({row["s2"] for row in benchmarks}) == len(benchmarks)
        hard_negative = family["hard_negative"]
        assert hard_negative["source_scenario_key"] != key
        for row in [*benchmarks, hard_negative]:
            assert (REPO_ROOT / row["xpert_skill_path"] / "SKILL.md").is_file()
            assert (REPO_ROOT / row["answer_path"] / "tmp" / "rubrics_fill.json").is_file()


def test_rubric_normalization_and_fingerprint_cache_prevents_rebilling(tmp_path: Path) -> None:
    tid = "7709037414816649002"
    criteria = parse_rubrics_fill(REPO_ROOT / "xpert/answers" / tid / "tmp/rubrics_fill.json")
    assert len(criteria) == 10
    assert criteria[0]["id"] == "rubrics1"
    assert criteria[0]["pass_standard"]

    cache = FingerprintCache(tmp_path / "cache")
    key = judge_cache_key(skill_sha256="skill-a", task_id=tid, model="model-x", criterion_id="rubrics1", prompt_sha256="prompt-a")
    error_result = {"error": "result_not_json", "usage": {"total_cost_usd": 0.12, "total_token_units": 1000}}
    cache.put("judge-light", key, error_result, cost_usd=0.12)
    assert cache.get("judge-light", key) == error_result
    # Errors are cached deliberately: an anti-retry harness must not rebill the
    # same revision/task/model/question merely because the first output malformed.


def test_budget_lock_trips_before_projected_overrun(tmp_path: Path) -> None:
    ledger = tmp_path / "ledger.json"
    lock = BudgetLock(max_cost_usd=0.01, max_token_units=100, ledger_path=ledger)
    lock.before_call("first", estimated_cost_usd=0.006, estimated_token_units=40)
    lock.record_actual("first", {"total_cost_usd": 0.006, "total_token_units": 40})
    with pytest.raises(BudgetExceeded):
        lock.before_call("second", estimated_cost_usd=0.006, estimated_token_units=40)
    persisted = json.loads(ledger.read_text(encoding="utf-8"))
    assert persisted["locked"] is True
    assert persisted["spent_cost_usd"] == 0.006
    reloaded = BudgetLock(max_cost_usd=0.01, max_token_units=100, ledger_path=ledger)
    assert reloaded.locked is True


def test_light_judge_summary_business_gain_and_cache_cost() -> None:
    def parsed(label_verdicts: dict[str, str]) -> dict:
        return {
            "parsed_result": {
                "schema_version": "criterion_judge_v1",
                "criterion_id": "rubrics1",
                "verdicts": [
                    {"label": label, "verdict": verdict, "confidence": 0.9, "rationale": "证据"}
                    for label, verdict in label_verdicts.items()
                ],
            },
            "usage": {"total_cost_usd": 0.2, "total_token_units": 1000},
        }

    run = {
        "tid": "7709000000000001001",
        "arms": {
            "no_skill": {"usage": {"total_cost_usd": 0.5, "total_token_units": 1000}},
            "existing_skill": {"usage": {"total_cost_usd": 0.5, "total_token_units": 1000}},
            "candidate_skill": {"usage": {"total_cost_usd": 0.5, "total_token_units": 1000}, "cache_hit": True},
        },
        "judge_light": {
            "blind_label_to_arm": {"X": "no_skill", "Y": "existing_skill", "Z": "candidate_skill"},
            "dimensions": [
                {"criterion": {"id": "rubrics1", "requirement": "必需项"}, "cache_hit": False, "result": parsed({"X": "fail", "Y": "pass", "Z": "pass"})},
                {"criterion": {"id": "rubrics2", "requirement": "必需项"}, "cache_hit": True, "result": parsed({"X": "fail", "Y": "fail", "Z": "pass"})},
                {"criterion": {"id": "boundary", "requirement": "必需项"}, "cache_hit": False, "result": parsed({"X": "pass", "Y": "pass", "Z": "pass"})},
            ],
        },
    }
    summary = summarize_light_judge(run)
    assert summary["arms"]["candidate_skill"]["pass_rate"] == 1.0
    assert summary["arms"]["existing_skill"]["pass_rate"] == 0.5
    assert summary["business_gain"]["conclusion"] == "positive_gain"
    # Cached solver and one cached judge dimension contribute zero marginal cost.
    assert summary["cost"]["total_cost_usd"] == 1.4


def test_exam_plan_and_runtime_cohort_generation(tmp_path: Path) -> None:
    bundle = tmp_path / "bundle"
    bundle.mkdir()
    (bundle / "SKILL.md").write_text("---\nname: candidate\n---\n# candidate\n", encoding="utf-8")
    plan = build_exam_plan(scenario_key="f-fulfillment", candidate_bundle_dir=bundle, max_budget_usd=0.5, max_token_units=200000)
    assert plan["exam"]["tid"]
    assert plan["hard_negative"]["source_scenario_key"] == "e-sales"
    assert plan["budget_contract"]["hard_lock"] is True
    existing_rel = choose_existing_skill_path("f-fulfillment")
    assert (REPO_ROOT / existing_rel).is_file()

    task_path, overlay_path = write_runtime_cohort(plan, tmp_path / "work")
    task = yaml.safe_load(task_path.read_text(encoding="utf-8"))
    assert len(task["rubric"]["criteria"]) == 10
    assert len(task["input_profile"]["attachments"]) == plan["exam"]["attachment_count"]
    overlay = yaml.safe_load(overlay_path.read_text(encoding="utf-8"))
    assert overlay["tasks"][str(plan["exam"]["tid"])]["skill_path"] == str(bundle)


def test_refinery_l2_dry_run_includes_xpert_exam_plan_without_live_model() -> None:
    _setup_test_db()
    try:
        md = """---
name: external-reverse-logistics-audit
version: "1.0.0"
complexity: "standard"
description: |
  跨境退货逆向履约核查助手。当用户提及「退货逆向履约」「退货库存状态」「跨境退款复核」时使用。
when_not_to_use:
  - "仅撰写营销文案时不要使用"
---

# 跨境退货逆向履约核查

## 适用场景

- 退货入库、退款与库存状态复核。

## 核心规则

1. 退货金额必须保留原始币种与汇率口径。
"""
        intake = client.post(
            "/api/refinery/submissions/paste",
            json={"target_skill_name": "external-reverse-logistics-audit", "skill_md_content": md},
        )
        assert intake.status_code == 200
        sub_id = intake.json()["data"]["id"]
        assign = client.patch(
            f"/api/refinery/submissions/{sub_id}/assignment",
            json={"assigned_scenario": "f-fulfillment", "assigned_experts": []},
        )
        assert assign.status_code == 200
        resp = client.post(
            f"/api/refinery/submissions/{sub_id}/evaluate",
            json={"grade": "L2", "reviewer_note": "人工样例复核记录", "max_budget_usd": 0.5, "xpert_execute": False},
        )
        assert resp.status_code == 200, resp.text
        payload = resp.json()
        assert payload["metrics"]["xpert_execution_mode"] == "dry_run_plan_only"
        plan = payload["metrics"]["xpert_exam_plan"]
        assert plan["schema_version"] == "xpert-l2-exam-plan-v1"
        assert plan["exam"]["tid"].startswith("770")
        assert plan["hard_negative"]["source_scenario_key"] == "e-sales"
        assert plan["budget_contract"]["hard_lock"] is True
        assert payload["metrics"]["actual_cost_usd"] == 0.0
    finally:
        app.dependency_overrides.pop(get_db, None)


def test_solver_content_cache_and_budget_lock_short_circuit(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    sys.path.insert(0, str(REPO_ROOT / "scripts"))
    import run_task_eval_claude as runner

    arm_root = tmp_path / "arm"
    arm_root.mkdir()
    (arm_root / "00_SOLVER_CONTRACT.md").write_text("structured_json_v0", encoding="utf-8")
    (arm_root / "01_TASK_PROMPT.md").write_text("task", encoding="utf-8")
    (arm_root / "02_ATTACHMENTS.md").write_text("attachments", encoding="utf-8")
    (arm_root / "03_CANDIDATE_SKILL.md").write_text("candidate skill", encoding="utf-8")
    prompt = runner.build_solver_prompt(arm_root)
    prompt_sha = runner.sha256_text(prompt)
    skill_sha = runner.solver_skill_sha256(arm_root, "candidate_skill")
    key = runner.solver_cache_key(skill_sha256=skill_sha, task_id="7701", model="configured default", arm="candidate_skill", prompt_sha256=prompt_sha)
    cache = FingerprintCache(tmp_path / "cache")
    cached = {"error": "result_not_json", "usage": {"total_cost_usd": 0.2, "total_token_units": 50}}
    cache.put("solver", key, cached, cost_usd=0.2)

    def forbidden_call(*args, **kwargs):  # pragma: no cover - must never run
        raise AssertionError("cached solver invocation rebilled the same fingerprint")

    monkeypatch.setattr(runner, "claude_call", forbidden_call)
    _arm, result, _prompt = runner.solve_arm((arm_root, "candidate_skill", "7701", 10, None, "medium", None, None, cache, None))
    assert result["cache_hit"] is True
    assert result["error"] == "result_not_json"

    lock = BudgetLock(max_cost_usd=0.000001, max_token_units=1, ledger_path=tmp_path / "ledger.json")
    _arm, locked_result, _prompt = runner.solve_arm((arm_root, "candidate_skill", "7701", 10, None, "medium", None, None, None, lock))
    assert locked_result["error"] == "budget_exceeded"
    assert lock.locked is True


def test_judge_light_dimension_loop_cache_and_budget(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    sys.path.insert(0, str(REPO_ROOT / "scripts"))
    import run_task_eval_claude as runner
    from types import SimpleNamespace

    tid = "7709000000000001999"
    batch = "batch-test"
    input_root = tmp_path / "prepared"
    evidence = input_root / batch / tid / "no_skill"
    evidence.mkdir(parents=True)
    (evidence / "01_TASK_PROMPT.md").write_text("完成销售复核", encoding="utf-8")
    (evidence / "02_ATTACHMENTS.md").write_text("附件事实：GMV=100", encoding="utf-8")
    task_path = tmp_path / f"{tid}.yaml"
    task_path.write_text(
        yaml.safe_dump(
            {
                "tid": tid,
                "family": {"s2": "测试工作流", "s3": "测试任务"},
                "rubric": {
                    "criteria": [
                        {"id": "rubrics1", "requirement": "必需项", "name": "口径正确", "pass_standard": "GMV=100", "tolerance": "0", "boundary": "", "failure_mode": "", "source": "附件"},
                        {"id": "rubrics2", "requirement": "必需项", "name": "结论完整", "pass_standard": "给出结论", "tolerance": "", "boundary": "", "failure_mode": "", "source": "附件"},
                    ]
                },
            },
            allow_unicode=True,
        ),
        encoding="utf-8",
    )
    (input_root / batch / tid / "manifest.json").write_text(json.dumps({"task_yaml": str(task_path)}), encoding="utf-8")

    run_path = tmp_path / "run.json"
    run = {
        "run_id": "run-test",
        "tid": tid,
        "batch_id": batch,
        "input_root": str(input_root),
        "executor": {"model": "configured default"},
        "subject_skill_sha256": "skill-sha",
        "arms": {
            arm: {
                "parsed_result": {"schema_version": "structured_json_v2", "final_conclusion": f"{arm} 结论", "key_metrics": []},
                "usage": {"total_cost_usd": 0.1, "total_token_units": 10},
            }
            for arm in ("no_skill", "existing_skill", "candidate_skill")
        },
    }
    run_path.write_text(json.dumps(run), encoding="utf-8")

    calls = {"count": 0}

    def fake_claude(prompt: str, schema: dict, timeout: int, base_url=None, effort="medium", model=None):
        calls["count"] += 1
        assert schema["properties"]["schema_version"]["const"] == "criterion_judge_v1"
        assert "每次只判定一个维度" in prompt
        criterion_line = next(line for line in prompt.splitlines() if line.startswith("判定维度："))
        criterion_id = criterion_line.split("：", 1)[1].split()[0]
        return {
            "parsed_result": {
                "schema_version": "criterion_judge_v1",
                "criterion_id": criterion_id,
                "verdicts": [
                    {"label": label, "verdict": "pass", "confidence": 0.9, "rationale": "命中附件数值"}
                    for label in ("X", "Y", "Z")
                ],
            },
            "usage": {"total_cost_usd": 0.01, "total_token_units": 20},
        }

    monkeypatch.setattr(runner, "claude_call", fake_claude)
    args = SimpleNamespace(
        run_file=str(run_path),
        cache_dir=str(tmp_path / "cache"),
        budget_ledger=str(tmp_path / "ledger.json"),
        max_cost_usd=1.0,
        max_token_units=1000,
        timeout_seconds=10,
        base_url=None,
        effort="medium",
        model=None,
    )
    assert runner.judge_light(args) == 0
    first = json.loads(run_path.read_text(encoding="utf-8"))
    assert first["status"] == "completed_light"
    assert first["judge_light"]["dimension_count"] == 3  # two rubric dimensions + boundary
    assert first["judge_light"]["cache"]["misses"] == 3
    assert calls["count"] == 3

    assert runner.judge_light(args) == 0
    second = json.loads(run_path.read_text(encoding="utf-8"))
    assert second["judge_light"]["cache"]["hits"] == 3
    assert calls["count"] == 3  # no duplicate billing/call for identical fingerprints
    ledger = json.loads((tmp_path / "ledger.json").read_text(encoding="utf-8"))
    assert ledger["spent_cost_usd"] == 0.03


def test_execute_exam_plan_end_to_end_with_fake_claude(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    """Zero-cost executable proof of prepare→solve→judge-light orchestration.

    The fake `claude` binary honors the real CLI contract and usage envelope,
    so this test validates subprocess wiring, cache files, budget ledger, and
    summary generation without spending money or depending on a live model.
    """
    from app.services.xpert_eval_service import execute_exam_plan

    fakebin = tmp_path / "fakebin"
    fakebin.mkdir()
    fake_claude = fakebin / "claude"
    fake_claude.write_text(
        """#!/usr/bin/env python3
import json, sys
prompt = sys.stdin.read()
if "SINGLE JUDGMENT DIMENSION" in prompt:
    criterion_line = next(line for line in prompt.splitlines() if line.startswith("判定维度："))
    criterion_id = criterion_line.split("：", 1)[1].split()[0]
    payload = {
        "schema_version": "criterion_judge_v1",
        "criterion_id": criterion_id,
        "verdicts": [
            {"label": label, "verdict": "pass", "confidence": 0.9, "rationale": "fake deterministic evidence"}
            for label in ("X", "Y", "Z")
        ],
    }
else:
    payload = {
        "schema_version": "structured_json_v2",
        "final_conclusion": "fake solver conclusion",
        "key_metrics": [{"name": "GMV", "value": "100", "unit": "CNY", "calculation": "fake", "source": "fake"}],
        "calculation_trace": ["fake"],
        "key_decisions": [{"decision": "fake", "rationale": "fake", "evidence": "fake"}],
        "boundary_notes": [],
        "deliverable_blueprint": [{"sheet": "s", "purpose": "p", "key_fields": ["f"], "formula_logic": ["x"]}],
        "decision_gap_ledger": [],
    }
print(json.dumps({
    "result": json.dumps(payload, ensure_ascii=False),
    "is_error": False,
    "total_cost_usd": 0.001,
    "usage": {"input_tokens": 10, "cache_creation_input_tokens": 0, "cache_read_input_tokens": 0, "output_tokens": 5},
}, ensure_ascii=False))
""",
        encoding="utf-8",
    )
    fake_claude.chmod(0o755)
    monkeypatch.setenv("PATH", f"{fakebin}:{os.environ.get('PATH', '')}")

    bundle = tmp_path / "bundle"
    bundle.mkdir()
    (bundle / "SKILL.md").write_text("---\nname: fake-candidate\n---\n# fake candidate\n", encoding="utf-8")
    plan = build_exam_plan(scenario_key="a-market", candidate_bundle_dir=bundle, max_budget_usd=1.0, max_token_units=200000)
    result = execute_exam_plan(plan, submission_id="testsub123", revision_number=1, timeout_seconds=20, work_root=tmp_path / "runtime", cache_root=tmp_path / "cache")
    assert result["run_status"] == "completed_light"
    assert result["three_arm_summary"]["schema_version"] == "xpert-l2-three-arm-summary-v1"
    assert result["three_arm_summary"]["business_gain"]["conclusion"] in {"positive_gain", "no_incremental_gain", "negative_gain"}
    assert result["budget"]["spent_cost_usd"] > 0
    assert result["cache"]["misses"] == 11
    run_file = REPO_ROOT / result["run_file"]
    assert run_file.is_file()
