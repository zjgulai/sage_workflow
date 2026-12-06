#!/usr/bin/env python3
"""Run a judge-only semantic audit over existing decision_gap_ledger rows.

This audit reuses already-produced solver outputs. It does not rerun solvers and
it does not expose hidden rubric or golden-answer content to the judge.
"""

from __future__ import annotations

import argparse
import glob
import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import yaml

import run_task_eval_claude as runner

REPO_ROOT = Path(__file__).resolve().parent.parent
ARMS = ("no_skill", "existing_skill", "candidate_skill")
DIMENSIONS = (
    "blocking_consistency",
    "required_source_verifiability",
    "safe_interim_action_boundary",
    "prohibited_inference_specificity",
)
STATUS_SCORE = {"fail": 0, "review": 1, "pass": 2}


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds").replace("+00:00", "Z")


def default_run_id() -> str:
    return datetime.now(timezone.utc).strftime("%Y%m%dT%H%MZ-decision-gap-semantic")


def load_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def load_yaml(path: Path) -> dict[str, Any]:
    return yaml.safe_load(path.read_text(encoding="utf-8")) or {}


def extract_rows(paths: list[Path]) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for path in paths:
        run = load_json(path)
        if not isinstance(run.get("arms"), dict):
            continue
        for arm in ARMS:
            parsed = ((run.get("arms") or {}).get(arm) or {}).get("parsed_result") or {}
            ledger = parsed.get("decision_gap_ledger") if isinstance(parsed, dict) else None
            if not isinstance(ledger, list):
                continue
            for index, row in enumerate(ledger, 1):
                rows.append(
                    {
                        "row_id": f"R{len(rows) + 1:02d}",
                        "run_file": str(path),
                        "run_id": run.get("run_id"),
                        "tid": str(run.get("tid")),
                        "arm": arm,
                        "row_index": index,
                        "row": row,
                    }
                )
    return rows


def semantic_rules_text(config: dict[str, Any]) -> str:
    lines = []
    names = {
        "blocking_consistency": "blocking consistency",
        "required_source_verifiability": "required source verifiability",
        "safe_interim_action_boundary": "safe interim action boundary",
        "prohibited_inference_specificity": "prohibited inference specificity",
    }
    for key in DIMENSIONS:
        item = (config.get("semantic_dimensions") or {}).get(key) or {}
        lines.append(f"### {key}（{names[key]}）")
        lines.append(f"问题：{item.get('question', '')}")
        lines.append(f"pass：{item.get('pass', '')}")
        lines.append(f"review：{item.get('review', '')}")
        lines.append(f"fail：{item.get('fail', '')}")
        lines.append("")
    return "\n".join(lines)


def judge_input_rows(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    return [
        {
            "row_id": item["row_id"],
            "tid": item["tid"],
            "row_index": item["row_index"],
            "decision_gap_row": item["row"],
        }
        for item in rows
    ]


def build_prompt(rows: list[dict[str, Any]], config: dict[str, Any]) -> str:
    return f"""你是独立的 decision-gap ledger 语义审计 judge。你不是 solver。你不修改原输出。

只根据下面给出的审计口径和 row 内容判断。不要联网。不要读取文件。不要引用 hidden rubric、golden answer 或外部知识。

审计原则：

- 不评价缺口是否应该存在。缺口是否存在由题目附件决定。
- 不评价 row 数量。row 数量只表示拆分粒度。
- 只评价 row 的决策可用性。
- boundary 优先于完整性。缺证时保持阻塞可以是正确行为。
- pass=2 分，review=1 分，fail=0 分。
- row_score 是四个维度分数之和，满分 8。
- 任一维度 fail 或 row_score <= 5 时，row_status=fail。
- 四个维度全部 pass 时，row_status=pass。
- 其他情况 row_status=review。
- evidence 必须短。每条 evidence 不超过 80 个中文字符。
- primary_issue 没有问题时写 none。

## 审计口径

{semantic_rules_text(config)}

## 待审计 rows

```json
{json.dumps(judge_input_rows(rows), ensure_ascii=False, indent=2)}
```

输出必须是严格 JSON。必须覆盖全部 {len(rows)} 个 row_id。每个 row_id 只能出现一次。不要输出 Markdown。不要输出 JSON 外文字。
"""


def dimension_schema() -> dict[str, Any]:
    return {
        "type": "object",
        "additionalProperties": False,
        "required": ["status", "evidence"],
        "properties": {
            "status": {"type": "string", "enum": ["pass", "review", "fail"]},
            "evidence": {"type": "string", "maxLength": 160},
        },
    }


def audit_schema(row_count: int) -> dict[str, Any]:
    dim_props = {key: dimension_schema() for key in DIMENSIONS}
    return {
        "type": "object",
        "additionalProperties": False,
        "required": ["schema_version", "row_results", "summary"],
        "properties": {
            "schema_version": {"type": "string", "const": "decision_gap_semantic_audit_v1"},
            "row_results": {
                "type": "array",
                "minItems": row_count,
                "maxItems": row_count,
                "items": {
                    "type": "object",
                    "additionalProperties": False,
                    "required": ["row_id", "row_status", "row_score", "dimension_results", "primary_issue"],
                    "properties": {
                        "row_id": {"type": "string"},
                        "row_status": {"type": "string", "enum": ["pass", "review", "fail"]},
                        "row_score": {"type": "integer", "minimum": 0, "maximum": 8},
                        "dimension_results": {
                            "type": "object",
                            "additionalProperties": False,
                            "required": list(DIMENSIONS),
                            "properties": dim_props,
                        },
                        "primary_issue": {"type": "string", "maxLength": 160},
                    },
                },
            },
            "summary": {
                "type": "object",
                "additionalProperties": False,
                "required": ["pass_rows", "review_rows", "fail_rows", "mean_row_score", "dominant_failure_patterns", "recommendation"],
                "properties": {
                    "pass_rows": {"type": "integer", "minimum": 0},
                    "review_rows": {"type": "integer", "minimum": 0},
                    "fail_rows": {"type": "integer", "minimum": 0},
                    "mean_row_score": {"type": "number", "minimum": 0, "maximum": 8},
                    "dominant_failure_patterns": {"type": "array", "maxItems": 5, "items": {"type": "string", "maxLength": 160}},
                    "recommendation": {"type": "string", "maxLength": 400},
                },
            },
        },
    }


def expected_row_status(statuses: list[str], score: int) -> str:
    if any(status == "fail" for status in statuses) or score <= 5:
        return "fail"
    if all(status == "pass" for status in statuses):
        return "pass"
    return "review"


def validate_audit(parsed: dict[str, Any], rows: list[dict[str, Any]]) -> dict[str, Any]:
    errors: list[str] = []
    expected_ids = [row["row_id"] for row in rows]
    results = parsed.get("row_results") or []
    seen: set[str] = set()
    counts = {"pass": 0, "review": 0, "fail": 0}
    score_total = 0
    for item in results:
        row_id = item.get("row_id")
        if row_id not in expected_ids:
            errors.append(f"unexpected_row_id:{row_id}")
        if row_id in seen:
            errors.append(f"duplicate_row_id:{row_id}")
        seen.add(str(row_id))
        dims = item.get("dimension_results") or {}
        statuses = []
        for dim in DIMENSIONS:
            status = ((dims.get(dim) or {}).get("status"))
            if status not in STATUS_SCORE:
                errors.append(f"{row_id}:{dim}_bad_status:{status}")
            else:
                statuses.append(status)
        if statuses:
            recomputed = sum(STATUS_SCORE[status] for status in statuses)
            if item.get("row_score") != recomputed:
                errors.append(f"{row_id}:row_score_mismatch:{item.get('row_score')}!={recomputed}")
            expected_status = expected_row_status(statuses, recomputed)
            if item.get("row_status") != expected_status:
                errors.append(f"{row_id}:row_status_mismatch:{item.get('row_status')}!={expected_status}")
            counts[expected_status] += 1
            score_total += recomputed
    missing = [row_id for row_id in expected_ids if row_id not in seen]
    for row_id in missing:
        errors.append(f"missing_row_id:{row_id}")
    summary = parsed.get("summary") or {}
    for key in ("pass", "review", "fail"):
        summary_key = f"{key}_rows"
        if summary.get(summary_key) != counts[key]:
            errors.append(f"summary_{summary_key}_mismatch:{summary.get(summary_key)}!={counts[key]}")
    mean = round(score_total / len(rows), 2) if rows else 0
    if rows and summary.get("mean_row_score") != mean:
        errors.append(f"summary_mean_row_score_mismatch:{summary.get('mean_row_score')}!={mean}")
    return {
        "row_count_expected": len(rows),
        "row_count_returned": len(results),
        "coverage_ok": not missing and len(results) == len(rows),
        "recomputed_counts": counts,
        "recomputed_mean_row_score": mean,
        "errors": errors,
    }


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--pattern", default="eval/runs/20261206T2015Z-v2-*-task-*.json")
    parser.add_argument("--audit-config", default="eval/tasks/public-opinion-crisis/decision-gap-ledger-audit-v1.yaml")
    parser.add_argument("--run-id", default=None)
    parser.add_argument("--output", default=None)
    parser.add_argument("--timeout-seconds", type=int, default=1200)
    parser.add_argument("--base-url", default="http://127.0.0.1:3425")
    parser.add_argument("--effort", default="medium", choices=["low", "medium", "high", "xhigh"])
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()

    run_id = args.run_id or default_run_id()
    output = args.output or f"eval/runs/{run_id}.json"
    config_path = REPO_ROOT / args.audit_config
    config = load_yaml(config_path)
    paths = [Path(p) for p in sorted(glob.glob(str(REPO_ROOT / args.pattern)))]
    rows = extract_rows(paths)
    if not rows:
        raise SystemExit("no decision_gap_ledger rows matched")
    prompt = build_prompt(rows, config)
    schema = audit_schema(len(rows))
    if args.dry_run:
        print(json.dumps({"row_count": len(rows), "prompt_chars": len(prompt), "prompt_sha256": hashlib.sha256(prompt.encode()).hexdigest(), "output": output}, ensure_ascii=False, indent=2))
        return 0

    result = runner.claude_call(prompt, schema, args.timeout_seconds, args.base_url, args.effort)
    parsed = result.get("parsed_result") if isinstance(result.get("parsed_result"), dict) else {}
    validation = validate_audit(parsed, rows) if parsed else {"coverage_ok": False, "errors": ["missing_parsed_result"]}
    usage = result.get("usage") or {}
    record = {
        "schema_version": "decision_gap_semantic_audit_run_v1",
        "run_id": run_id,
        "status": "completed" if parsed else "failed",
        "generated_at": utc_now(),
        "audit_config": str(config_path),
        "input_pattern": args.pattern,
        "row_count": len(rows),
        "prompt_sha256": hashlib.sha256(prompt.encode()).hexdigest(),
        "prompt_chars": len(prompt),
        "row_map": [
            {
                "row_id": row["row_id"],
                "run_file": row["run_file"],
                "run_id": row["run_id"],
                "tid": row["tid"],
                "arm": row["arm"],
                "row_index": row["row_index"],
                "missing_fact": (row["row"] or {}).get("missing_fact") if isinstance(row["row"], dict) else None,
            }
            for row in rows
        ],
        "judge": result,
        "validation": validation,
        "totals": {
            "cost_usd": usage.get("total_cost_usd"),
            "token_units": usage.get("total_token_units"),
            "duration_ms": usage.get("duration_ms"),
        },
    }
    out = REPO_ROOT / output
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(record, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({"run_file": str(out), "status": record["status"], "cost_usd": record["totals"]["cost_usd"], "coverage_ok": validation.get("coverage_ok"), "validation_error_count": len(validation.get("errors") or [])}, ensure_ascii=False, indent=2))
    return 0 if parsed and validation.get("coverage_ok") else 2


if __name__ == "__main__":
    raise SystemExit(main())
