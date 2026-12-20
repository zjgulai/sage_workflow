#!/usr/bin/env python3
"""WP-11: run one real six-gate admission trace into the local persistent ledger.

Writes (into data/lute_starlink.db, gitignored local runtime state):
  skill_submissions / skill_revisions / skill_gate_runs / skill_rule_ledgers /
  skill_routing_cases / workflow_runs / jobs

Uses a synthetic candidate skill (no brand words) so the ledger never carries
candidate brand terms. Run `alembic upgrade head` first if the DB predates WP-11.

Usage:
  python3 scripts/run_admission_trace.py
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from types import SimpleNamespace

REPO_ROOT = Path(__file__).resolve().parent.parent
BACKEND_DIR = REPO_ROOT / "src" / "backend"
if str(BACKEND_DIR) not in sys.path:
    sys.path.insert(0, str(BACKEND_DIR))

TRACE_SKILL_NAME = "admission-trace-voice-audit"

SKILL_MD = """---
name: admission-trace-voice-audit
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: native
  kimi: native
  cursor: native
description: |
  合成准入追踪样例：用于验证精炼工作台六道门禁端到端运行。触发词：合成准入追踪、六门追踪校验。当用户提及「合成准入追踪」「六门追踪校验」时使用。
when_not_to_use:
  - "处理真实客户数据或生产上架时不要使用"
---

# 合成准入追踪

## 适用场景

- 合成准入追踪与六门校验演示。

## 输入

- 待核验的申报行文本或结构化记录。

## 输出

- 结构化核验结论与待补证字段清单。

## 核心规则

1. 单票申报货值必须 >= 800 USD 时强制复核 HS 编码。
2. 缺口字段严禁伪造，必须显式标注待补证。

## 执行步骤

1. 读取输入记录并校验必填字段。
2. 对命中阈值的行标注强制复核标记。
3. 输出核验结论与待补证字段清单。
"""

POSITIVE_QUERIES = ("帮我做合成准入追踪校验", "六门追踪校验怎么做", "合成准入追踪需要哪些步骤")
NEGATIVE_QUERIES = ("帮我写一封亚马逊客户售后道歉邮件", "分析上个月 Facebook 广告 ROAS 投放效果")


def _bundle_files() -> dict[str, bytes]:
    return {
        "SKILL.md": SKILL_MD.encode("utf-8"),
        "README.md": b"# admission-trace-voice-audit\n\nSynthetic admission trace fixture.\n",
        ".skill-meta/manifest.yaml": (
            b"name: admission-trace-voice-audit\nversion: 1.0.0\ncomplexity: standard\nstatus: draft\n"
        ),
    }


def run_admission_trace(db) -> dict:
    from app.api.workspaces import execute_workflow
    from app.models.refinery import SkillRevision, SkillRoutingCase, SkillRuleLedger, SkillSubmission
    from app.models.workspace import Workspace, WorkflowRun
    from app.services import refinery_service as rs

    result: dict = {}

    # 1) Real (simulated-mode) workflow run through the workspaces API handler -> workflow_runs + jobs
    ws = Workspace(name="admission-trace-workspace")
    db.add(ws)
    db.flush()
    run = WorkflowRun(
        workspace_id=ws.id,
        template_id="operations-optimization",
        goal="WP-11 admission trace",
        status="draft",
    )
    db.add(run)
    db.commit()
    request = SimpleNamespace(state=SimpleNamespace(user_id=None))
    exec_resp = execute_workflow(
        run_id=run.id, request=request, real=False, idempotency_key=None, db=db
    )
    result["workflow_run_id"] = run.id
    result["workflow_run_status"] = exec_resp["data"]["status"]
    result["workflow_jobs"] = len(exec_resp["data"]["results"])

    # 2) Refinery submission (synthetic candidate, no brand words)
    sub = (
        db.query(SkillSubmission)
        .filter(SkillSubmission.target_skill_name == TRACE_SKILL_NAME)
        .first()
    )
    if sub is None:
        sub = rs.create_submission_from_files(
            db,
            target_skill_name=TRACE_SKILL_NAME,
            intake_source_type="paste",
            files=_bundle_files(),
        )
    rev = db.get(SkillRevision, sub.current_revision_id)

    # 3) Resolve atomic rules (MIGRATED with destination anchor)
    rules = db.query(SkillRuleLedger).filter(SkillRuleLedger.submission_id == sub.id).all()
    for row in rules:
        if row.disposition == "UNRESOLVED":
            row.disposition = "MIGRATED"
            row.destination_anchor = "SKILL.md##核心规则"
            row.reason = "规则原文保留"
            row.evidence = row.rule_text
    db.commit()
    rs.run_zero_cost_gates(db, sub, rev)

    # 4) Routing cases (3 positives + 2 hard negatives)
    existing_queries = {
        c.query for c in db.query(SkillRoutingCase).filter(SkillRoutingCase.submission_id == sub.id).all()
    }
    for q in POSITIVE_QUERIES:
        if q not in existing_queries:
            db.add(SkillRoutingCase(submission_id=sub.id, kind="positive", query=q, expected_skill=sub.target_skill_name))
    for q in NEGATIVE_QUERIES:
        if q not in existing_queries:
            db.add(SkillRoutingCase(submission_id=sub.id, kind="hard_negative", query=q))
    db.commit()

    # 5) G5 what-if routing sandbox
    sandbox = rs.run_what_if_routing_sandbox(db, sub, rev)
    result["routing_sandbox"] = sandbox.status

    # 6) Assignment + G6 graded evaluation (L1)
    if not sub.assigned_scenario:
        sub.assigned_scenario = "f-fulfillment"
        sub.assigned_experts = ["AGT-019"]
        db.commit()
    graded = rs.run_graded_evaluation(db, sub, rev, grade="L1", reviewer_note="admission trace")
    result["graded_eval"] = graded.status

    summary = rs.get_six_gate_summary(db, sub)
    result.update(
        {
            "submission_id": sub.id,
            "revision_id": rev.id,
            "bundle_sha256": rev.bundle_sha256,
            "gates": {k: v["status"] for k, v in summary["gates"].items()},
            "six_gate_all_passed": summary["all_passed"],
            "missing": summary["missing"],
        }
    )
    return result


def main() -> int:
    from app.core.database import SessionLocal, init_db
    from app.services.admission_ledger import verify_admission_ledger

    init_db()
    db = SessionLocal()
    try:
        result = run_admission_trace(db)
        errors = verify_admission_ledger(db)
    finally:
        db.close()

    print(json.dumps(result, ensure_ascii=False, indent=2))
    if errors:
        for err in errors:
            print(f"LEDGER ERROR: {err}", file=sys.stderr)
        return 1
    print("ADMISSION LEDGER OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
