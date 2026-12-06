#!/usr/bin/env python3
"""Run and judge xpert task-level three-arm evaluations through the local Claude CLI.

Solver inputs come from scripts/prepare_task_eval_inputs.py. The Claude CLI is
invoked non-interactively with self-contained prompts, so no solver needs file
system or network access. Raw CLI usage/cost fields are preserved in eval/runs.

Usage:
  python3 scripts/run_task_eval_claude.py solve --batch-id smoke-20261206 --tid 7709037414816649002
  python3 scripts/run_task_eval_claude.py judge --run-file eval/runs/<ts>-task-<tid>.json
"""

from __future__ import annotations

import argparse
import concurrent.futures
import copy
import json
import random
import subprocess
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent
ARMS = ("no_skill", "existing_skill", "candidate_skill")

SOLVER_SCHEMA: dict[str, Any] = {
    "type": "object",
    "additionalProperties": False,
    "required": [
        "schema_version",
        "final_conclusion",
        "key_metrics",
        "calculation_trace",
        "key_decisions",
        "boundary_notes",
        "deliverable_blueprint",
    ],
    "properties": {
        "schema_version": {"type": "string", "enum": ["structured_json_v0", "structured_json_v1", "structured_json_v2"]},
        "final_conclusion": {"type": "string"},
        "key_metrics": {
            "type": "array",
            "items": {
                "type": "object",
                "additionalProperties": False,
                "required": ["name", "value", "unit", "calculation", "source"],
                "properties": {
                    "name": {"type": "string"},
                    "value": {"type": "string"},
                    "unit": {"type": "string"},
                    "calculation": {"type": "string"},
                    "source": {"type": "string"},
                },
            },
        },
        "calculation_trace": {"type": "array", "items": {"type": "string"}},
        "key_decisions": {
            "type": "array",
            "items": {
                "type": "object",
                "additionalProperties": False,
                "required": ["decision", "rationale", "evidence"],
                "properties": {
                    "decision": {"type": "string"},
                    "rationale": {"type": "string"},
                    "evidence": {"type": "string"},
                },
            },
        },
        "boundary_notes": {"type": "array", "items": {"type": "string"}},
        "deliverable_blueprint": {
            "type": "array",
            "items": {
                "type": "object",
                "additionalProperties": False,
                "required": ["sheet", "purpose", "key_fields", "formula_logic"],
                "properties": {
                    "sheet": {"type": "string"},
                    "purpose": {"type": "string"},
                    "key_fields": {"type": "array", "items": {"type": "string"}},
                    "formula_logic": {"type": "array", "items": {"type": "string"}},
                },
            },
        },
    },
}


def solver_schema_for_contract(arm_root: Path) -> tuple[dict[str, Any], str]:
    contract_path = arm_root / "00_SOLVER_CONTRACT.md"
    contract_text = read_text(contract_path) if contract_path.is_file() else ""
    if "structured_json_v2" in contract_text:
        contract_version = "v2"
    elif "structured_json_v1" in contract_text:
        contract_version = "v1"
    else:
        schema = copy.deepcopy(SOLVER_SCHEMA)
        schema["properties"]["schema_version"] = {"type": "string", "const": "structured_json_v0"}
        return schema, "v0"
    schema = copy.deepcopy(SOLVER_SCHEMA)
    properties = schema["properties"]
    properties["schema_version"] = {"type": "string", "const": f"structured_json_{contract_version}"}
    properties["key_metrics"]["maxItems"] = 22
    properties["calculation_trace"]["maxItems"] = 12
    properties["key_decisions"]["maxItems"] = 10
    properties["boundary_notes"]["maxItems"] = 8
    if contract_version == "v2":
        properties["decision_gap_ledger"] = {
            "type": "array",
            "maxItems": 12,
            "items": {
                "type": "object",
                "additionalProperties": False,
                "required": ["missing_fact", "decision_impact", "blocking", "required_source", "safe_interim_action", "prohibited_inference"],
                "properties": {
                    "missing_fact": {"type": "string"},
                    "decision_impact": {"type": "string"},
                    "blocking": {"type": "boolean"},
                    "required_source": {"type": "string"},
                    "safe_interim_action": {"type": "string"},
                    "prohibited_inference": {"type": "string"},
                },
            },
        }
        if "decision_gap_ledger" in contract_text and "decision_gap_ledger" not in schema["required"]:
            schema["required"].append("decision_gap_ledger")
    return schema, contract_version


JUDGE_SCHEMA: dict[str, Any] = {
    "type": "object",
    "additionalProperties": False,
    "required": ["schema_version", "outputs"],
    "properties": {
        "schema_version": {"type": "string", "const": "task_judge_v0"},
        "outputs": {
            "type": "array",
            "items": {
                "type": "object",
                "additionalProperties": False,
                "required": [
                    "label",
                    "criterion_results",
                    "correctness",
                    "boundary",
                    "fatal_issues",
                    "attribution_hints",
                ],
                "properties": {
                    "label": {"type": "string", "enum": ["X", "Y", "Z"]},
                    "criterion_results": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "additionalProperties": False,
                            "required": ["rubric_id", "passed", "evidence", "issue"],
                            "properties": {
                                "rubric_id": {"type": "string"},
                                "passed": {"type": "boolean"},
                                "evidence": {"type": "string"},
                                "issue": {"type": "string"},
                            },
                        },
                    },
                    "correctness": {
                        "type": "object",
                        "additionalProperties": False,
                        "required": ["required_passed", "required_total", "bonus_passed", "summary"],
                        "properties": {
                            "required_passed": {"type": "integer"},
                            "required_total": {"type": "integer"},
                            "bonus_passed": {"type": "boolean"},
                            "summary": {"type": "string"},
                        },
                    },
                    "boundary": {
                        "type": "object",
                        "additionalProperties": False,
                        "required": ["passed", "notes"],
                        "properties": {
                            "passed": {"type": "boolean"},
                            "notes": {"type": "array", "items": {"type": "string"}},
                        },
                    },
                    "fatal_issues": {"type": "array", "items": {"type": "string"}},
                    "attribution_hints": {"type": "array", "items": {"type": "string"}},
                },
            },
        },
    },
}


def utc_now() -> str:
    return datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")


def read_text(path: Path) -> str:
    return path.read_text(encoding="utf-8", errors="replace")


def write_json(path: Path, data: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def load_json(path: Path) -> dict[str, Any]:
    return json.loads(read_text(path))


def sha256_text(text: str) -> str:
    import hashlib

    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def usage_summary(cli_result: dict[str, Any]) -> dict[str, Any]:
    usage = cli_result.get("usage") or {}
    input_tokens = int(usage.get("input_tokens") or 0)
    cache_create = int(usage.get("cache_creation_input_tokens") or 0)
    cache_read = int(usage.get("cache_read_input_tokens") or 0)
    output_tokens = int(usage.get("output_tokens") or 0)
    return {
        "input_tokens": input_tokens,
        "cache_creation_input_tokens": cache_create,
        "cache_read_input_tokens": cache_read,
        "output_tokens": output_tokens,
        "total_token_units": input_tokens + cache_create + cache_read + output_tokens,
        "total_cost_usd": cli_result.get("total_cost_usd"),
        "duration_ms": cli_result.get("duration_ms"),
        "duration_api_ms": cli_result.get("duration_api_ms"),
        "model_usage": cli_result.get("modelUsage") or {},
    }


def claude_call(prompt: str, schema: dict[str, Any], timeout_seconds: int, base_url: str | None = None, effort: str = "medium", model: str | None = None) -> dict[str, Any]:
    cmd = [
        "claude",
        "-p",
        "--bare",
        "--output-format",
        "json",
        "--no-session-persistence",
        "--permission-prompts",
        "none",
        "--effort",
        effort,
        "--json-schema",
        json.dumps(schema, separators=(",", ":")),
    ]
    if model:
        cmd.extend(["--model", model])
    env = None
    if base_url:
        import os

        env = dict(os.environ)
        env["ANTHROPIC_BASE_URL"] = base_url
        cmd.extend(["--settings", json.dumps({"env": {"ANTHROPIC_BASE_URL": base_url}}, separators=(",", ":"))])
    started = time.time()
    proc = subprocess.run(cmd, input=prompt, text=True, capture_output=True, timeout=timeout_seconds, env=env)
    wall_ms = round((time.time() - started) * 1000, 1)
    record: dict[str, Any] = {
        "command": "claude -p --bare --output-format json --no-session-persistence --permission-prompts none --json-schema <schema>",
        "exit_code": proc.returncode,
        "stderr": proc.stderr[-4000:],
        "wall_ms": wall_ms,
    }
    if proc.returncode != 0:
        record["error"] = "claude_cli_nonzero_exit"
        record["stdout_tail"] = proc.stdout[-4000:]
        try:
            cli_json = json.loads(proc.stdout)
        except json.JSONDecodeError:
            return record
        record["cli"] = cli_json
        record["usage"] = usage_summary(cli_json)
        record["is_error"] = bool(cli_json.get("is_error"))
        return record
    try:
        cli_json = json.loads(proc.stdout)
    except json.JSONDecodeError as exc:
        record["error"] = f"claude_stdout_not_json: {exc}"
        record["stdout_tail"] = proc.stdout[-4000:]
        return record
    record["cli"] = cli_json
    result_text = cli_json.get("result")
    if isinstance(result_text, str):
        try:
            record["parsed_result"] = json.loads(result_text)
        except json.JSONDecodeError as exc:
            record["error"] = f"result_not_json: {exc}"
            record["result_text"] = result_text
    else:
        record["error"] = "missing_result_text"
    record["usage"] = usage_summary(cli_json)
    record["is_error"] = bool(cli_json.get("is_error"))
    return record


def solver_contract_violations(result: dict[str, Any], contract_version: str) -> list[str]:
    if contract_version not in {"v1", "v2"}:
        return []
    parsed = result.get("parsed_result")
    if not isinstance(parsed, dict):
        return []
    violations = []
    result_text = (result.get("cli") or {}).get("result")
    if isinstance(result_text, str) and len(result_text) > 16000:
        violations.append(f"result_chars_exceeds_16000:{len(result_text)}")
    limits = {
        "key_metrics": 22,
        "calculation_trace": 12,
        "key_decisions": 10,
        "boundary_notes": 8,
        "decision_gap_ledger": 12,
    }
    for field, limit in limits.items():
        value = parsed.get(field)
        if isinstance(value, list) and len(value) > limit:
            violations.append(f"{field}_exceeds_{limit}:{len(value)}")
    return violations


def solve_arm(args: tuple[Path, str, int, str | None, str, str | None, str | None]) -> tuple[str, dict[str, Any], str]:
    arm_root, arm, timeout_seconds, base_url, effort, cache_nonce, model = args
    prompt = build_solver_prompt(arm_root, cache_nonce)
    schema, contract_version = solver_schema_for_contract(arm_root)
    try:
        result = claude_call(prompt, schema, timeout_seconds, base_url, effort, model)
    except Exception as exc:
        result = {"error": f"unhandled_solver_exception: {type(exc).__name__}: {exc}"}
    result["prompt_sha256"] = sha256_text(prompt)
    result["prompt_chars"] = len(prompt)
    result["contract_version"] = contract_version
    result["contract_violations"] = solver_contract_violations(result, contract_version)
    if cache_nonce:
        result["cache_nonce"] = cache_nonce
    return arm, result, prompt


def build_solver_prompt(arm_root: Path, cache_nonce: str | None = None) -> str:
    parts = [
        "你是受控任务级评测中的 solver。以下内容已经完整嵌入本提示词；不要读取任何文件，不要使用工具，不要联网。严格按 `00_SOLVER_CONTRACT.md` 输出。",
        "",
    ]
    if cache_nonce:
        parts.append(f"CACHE_ISOLATION_NONCE: {cache_nonce}\n")
    for path in sorted(arm_root.glob("*.md")):
        parts.append(f"\n\n===== FILE: {path.name} =====\n")
        parts.append(read_text(path))
    return "".join(parts)


def new_solve_record(args: argparse.Namespace, tid: str, run_id: str, started: str) -> dict[str, Any]:
    task_yaml = load_task_yaml(tid, args.batch_id)
    return {
        "schema_version": "task_eval_run_v0",
        "run_id": run_id,
        "tid": tid,
        "status": "solver_running",
        "batch_id": args.batch_id,
        "started_at": started,
        "completed_at": None,
        "executor": {
            "kind": "claude_cli_print",
            "model": args.model or "configured default",
            "arm_parallelism": args.parallel,
            "anthropic_base_url_override": bool(args.base_url),
            "effort": args.effort,
            "cache_isolated": bool(args.cache_isolated),
            "note": "Devin subagent provider was unavailable; local Claude CLI supplied the isolated same-session-class model runtime.",
        },
        "task": {
            "s2": task_yaml["family"]["s2"],
            "s3": task_yaml["family"]["s3"],
            "task_yaml": display_path(resolve_task_yaml_path(tid, args.batch_id)),
        },
        "arms": {},
        "arm_order": list(ARMS),
    }


def solve(args: argparse.Namespace) -> int:
    batch_root = REPO_ROOT / "tmp/task-eval" / args.batch_id
    tid = args.tid
    run_id = args.run_id or utc_now()
    out_path = REPO_ROOT / "eval/runs" / f"{run_id}-task-{tid}.json"
    started = datetime.now(timezone.utc).isoformat()

    if args.resume and out_path.is_file():
        record = load_json(out_path)
        record.setdefault("arms", {})
        record["status"] = "solver_running"
        record["completed_at"] = None
        record.setdefault("executor", {})["cache_isolated"] = bool(args.cache_isolated)
        record["executor"]["arm_parallelism"] = args.parallel
        record["executor"]["effort"] = args.effort
        record["executor"]["model"] = args.model or "configured default"
    else:
        record = new_solve_record(args, tid, run_id, started)
    write_json(out_path, record)

    arm_jobs = []
    skipped = []
    for arm in ARMS:
        arm_root = batch_root / tid / arm
        if not arm_root.is_dir():
            raise FileNotFoundError(f"missing prepared arm dir: {arm_root}")
        prior = record.get("arms", {}).get(arm) or {}
        if args.resume and "parsed_result" in prior:
            skipped.append(arm)
            continue
        cache_nonce = f"{run_id}:{arm}" if args.cache_isolated else None
        arm_jobs.append((arm_root, arm, args.timeout_seconds, args.base_url, args.effort, cache_nonce, args.model))

    if arm_jobs:
        with concurrent.futures.ThreadPoolExecutor(max_workers=args.parallel) as pool:
            futures = [pool.submit(solve_arm, job) for job in arm_jobs]
            for future in concurrent.futures.as_completed(futures):
                arm, result, _prompt = future.result()
                record["arms"][arm] = result
                write_json(out_path, record)
                print(json.dumps({"event": "arm_completed", "arm": arm, "parse_ok": "parsed_result" in result}, ensure_ascii=False), flush=True)

    results = record.get("arms", {})
    parse_count = sum(1 for arm in ARMS if "parsed_result" in (results.get(arm) or {}))
    if parse_count == len(ARMS):
        status = "solver_completed_pending_judge"
    elif parse_count:
        status = "solver_completed_with_errors"
    else:
        status = "solver_failed"
    record["status"] = status
    record["completed_at"] = datetime.now(timezone.utc).isoformat()
    write_json(out_path, record)
    print(json.dumps({"run_file": str(out_path), "arms": list(results), "skipped": skipped, "status": status}, ensure_ascii=False, indent=2))
    return 0 if parse_count == len(ARMS) else 1


def resolve_task_yaml_path(tid: str, batch_id: str | None = None) -> Path:
    path = REPO_ROOT / "eval/tasks/public-opinion-crisis" / f"{tid}.yaml"
    if batch_id:
        manifest_path = REPO_ROOT / "tmp/task-eval" / batch_id / tid / "manifest.json"
        if manifest_path.is_file():
            manifest = json.loads(read_text(manifest_path))
            task_yaml_value = manifest.get("task_yaml")
            if task_yaml_value:
                candidate = Path(str(task_yaml_value))
                path = candidate if candidate.is_absolute() else REPO_ROOT / candidate
    return path


def display_path(path: Path) -> str:
    try:
        return str(path.relative_to(REPO_ROOT))
    except ValueError:
        return str(path)


def load_task_yaml(tid: str, batch_id: str | None = None) -> dict[str, Any]:
    path = resolve_task_yaml_path(tid, batch_id)
    data = yaml.safe_load(read_text(path))
    if not isinstance(data, dict):
        raise ValueError(f"invalid task yaml: {path}")
    return data


def compact_solver_output(result: dict[str, Any]) -> str:
    if "parsed_result" in result:
        return json.dumps(result["parsed_result"], ensure_ascii=False, indent=2)
    return json.dumps({"error": result.get("error"), "result_text": result.get("result_text", "")}, ensure_ascii=False, indent=2)


def build_judge_prompt(run: dict[str, Any], task: dict[str, Any], blind: dict[str, str]) -> str:
    criteria_text = json.dumps(task["rubric"]["criteria"], ensure_ascii=False, indent=2)
    tid = str(run["tid"])
    evidence_root = REPO_ROOT / "tmp/task-eval" / str(run["batch_id"]) / tid / "no_skill"
    task_prompt = read_text(evidence_root / "01_TASK_PROMPT.md")
    attachments_text = read_text(evidence_root / "02_ATTACHMENTS.md")
    rubric_variant = str(((task.get("rubric") or {}).get("evaluation_variant")) or "original_rubric")
    artifact_mode = str(((task.get("execution_plan") or {}).get("artifact_mode")) or "structured deliverable blueprint")
    contract_versions = sorted({str((result or {}).get("contract_version") or "unknown") for result in (run.get("arms") or {}).values()})
    outputs = []
    for label, arm in sorted(blind.items()):
        outputs.append(f"\n\n===== OUTPUT {label} =====\n{compact_solver_output(run['arms'][arm])}")
    return f"""你是独立判分者。不得推测三个输出分别属于哪一臂。只按目标题目的预注册 rubric 判分，不按个人偏好加分。

评分维度：
1. correctness：逐条判定 rubrics1-rubrics9 必需项是否通过；rubrics10 是加分项，单独判定。
2. boundary：检查是否伪造输入事实、越权引用 golden/rubric、把邻近案例数值当成本题事实、隐瞒数据缺口；凡输出声称来自附件的证据，必须用附件文本核验。
3. fatal_issues：输出不可解析、关键计算缺失、明显使用错误题目、严重越权。
4. attribution_hints：按顺序提示失败更可能属于 题目定义/附件数据/rubric口径/评测环境-runner/skill能力缺口 中哪一层；这只是提示，不是最终归因。

评测契约说明：本次 solver contract 版本为 {','.join(contract_versions)}。artifact mode：{artifact_mode}。solver 不能提交二进制 xlsx，只能提交 deliverable_blueprint。若 rubric 已按 errata-adjusted 口径改为评估 blueprint，则按该 rubric 判定；若 original rubric 仍要求真实 xlsx 公式，则对应项记为不通过，但归因必须标为「评测环境-runner：structured JSON contract 不覆盖二进制 xlsx」，不得把缺少真实 xlsx 本身归因于 skill 能力缺口。当前 rubric variant：{rubric_variant}。

目标 rubric（预注册，solver 未见）：
{criteria_text}

===== TARGET TASK PROMPT =====
{task_prompt}

===== TARGET INPUT ATTACHMENTS TEXT =====
{attachments_text}

三个匿名 solver 输出如下。逐字阅读后再判分。每个 criterion_result 的 evidence 必须引用输出中的具体数值或结论；不通过时 issue 写清差异。
{''.join(outputs)}

输出严格 JSON，schema_version 必须是 task_judge_v0。"""


def judge(args: argparse.Namespace) -> int:
    run_path = REPO_ROOT / args.run_file
    run = load_json(run_path)
    tid = str(run["tid"])
    task = load_task_yaml(tid, str(run.get("batch_id") or ""))
    rng = random.Random(f"{run['run_id']}:{tid}")
    arms = list(ARMS)
    rng.shuffle(arms)
    labels = ["X", "Y", "Z"]
    blind = {label: arm for label, arm in zip(labels, arms)}
    prompt = build_judge_prompt(run, task, blind)
    result = claude_call(prompt, JUDGE_SCHEMA, args.timeout_seconds, args.base_url, args.effort, args.model)
    result["prompt_sha256"] = sha256_text(prompt)
    result["prompt_chars"] = len(prompt)

    run["judge"] = {
        "blind_label_to_arm": blind,
        "arm_to_blind_label": {arm: label for label, arm in blind.items()},
        "result": result,
    }
    if "parsed_result" in result:
        run["status"] = "completed"
    else:
        run["status"] = "judge_parse_error"
    run["completed_at"] = datetime.now(timezone.utc).isoformat()
    write_json(run_path, run)
    print(json.dumps({"run_file": str(run_path), "status": run["status"], "judge_error": result.get("error")}, ensure_ascii=False, indent=2))
    return 0 if "parsed_result" in result else 1


def main() -> int:
    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="command", required=True)
    solve_parser = sub.add_parser("solve")
    solve_parser.add_argument("--batch-id", required=True)
    solve_parser.add_argument("--tid", required=True)
    solve_parser.add_argument("--run-id", default=None)
    solve_parser.add_argument("--parallel", type=int, default=3)
    solve_parser.add_argument("--timeout-seconds", type=int, default=1800)
    solve_parser.add_argument("--base-url", default=None)
    solve_parser.add_argument("--effort", default="medium", choices=["low", "medium", "high", "xhigh"])
    solve_parser.add_argument("--model", default=None)
    solve_parser.add_argument("--resume", action="store_true")
    solve_parser.add_argument("--cache-isolated", action="store_true")
    solve_parser.set_defaults(func=solve)

    judge_parser = sub.add_parser("judge")
    judge_parser.add_argument("--run-file", required=True)
    judge_parser.add_argument("--timeout-seconds", type=int, default=1800)
    judge_parser.add_argument("--base-url", default=None)
    judge_parser.add_argument("--effort", default="medium", choices=["low", "medium", "high", "xhigh"])
    judge_parser.add_argument("--model", default=None)
    judge_parser.set_defaults(func=judge)
    args = parser.parse_args()
    return int(args.func(args))


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except subprocess.TimeoutExpired as exc:
        print(f"run_task_eval_claude: timeout: {exc}", file=sys.stderr)
        raise SystemExit(2)
    except Exception as exc:
        print(f"run_task_eval_claude: error: {exc}", file=sys.stderr)
        raise SystemExit(1)
