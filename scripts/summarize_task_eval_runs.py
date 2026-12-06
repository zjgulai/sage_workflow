#!/usr/bin/env python3
"""Summarize task-level three-arm evaluation run JSON files."""

from __future__ import annotations

import argparse
import glob
import json
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent
ARMS = ("no_skill", "existing_skill", "candidate_skill")


def load_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def norm_label(label: str) -> str:
    return label.replace("OUTPUT", "").strip()


def summarize_run(path: Path) -> dict[str, Any]:
    run = load_json(path)
    out: dict[str, Any] = {
        "run_file": str(path),
        "run_id": run.get("run_id"),
        "tid": str(run.get("tid")),
        "status": run.get("status"),
        "arms": {},
    }
    judge_outputs: dict[str, dict[str, Any]] = {}
    judge = run.get("judge") or {}
    judge_result = judge.get("result") or {}
    parsed = judge_result.get("parsed_result") or {}
    blind = judge.get("blind_label_to_arm") or {}
    for item in parsed.get("outputs") or []:
        label = norm_label(str(item.get("label", "")))
        arm = blind.get(label)
        if arm:
            judge_outputs[arm] = item

    for arm in ARMS:
        arm_result = (run.get("arms") or {}).get(arm) or {}
        usage = arm_result.get("usage") or {}
        judged = judge_outputs.get(arm) or {}
        correctness = judged.get("correctness") or {}
        boundary = judged.get("boundary") or {}
        failed = [
            item.get("rubric_id")
            for item in judged.get("criterion_results") or []
            if not item.get("passed")
        ]
        parsed_solver = arm_result.get("parsed_result") or {}
        result_text = (arm_result.get("cli") or {}).get("result") or ""
        out["arms"][arm] = {
            "parse_ok": "parsed_result" in arm_result,
            "error": arm_result.get("error"),
            "contract_version": arm_result.get("contract_version"),
            "contract_violations": arm_result.get("contract_violations"),
            "result_chars": len(result_text) if isinstance(result_text, str) else None,
            "decision_gap_count": len(parsed_solver.get("decision_gap_ledger") or []) if isinstance(parsed_solver, dict) else None,
            "input_tokens": usage.get("input_tokens"),
            "cache_creation_input_tokens": usage.get("cache_creation_input_tokens"),
            "cache_read_input_tokens": usage.get("cache_read_input_tokens"),
            "output_tokens": usage.get("output_tokens"),
            "total_token_units": usage.get("total_token_units"),
            "cost_usd": usage.get("total_cost_usd"),
            "duration_ms": usage.get("duration_ms"),
            "required_passed": correctness.get("required_passed"),
            "required_total": correctness.get("required_total"),
            "bonus_passed": correctness.get("bonus_passed"),
            "boundary_passed": boundary.get("passed"),
            "failed_criteria": failed,
            "fatal_issues": judged.get("fatal_issues"),
            "attribution_hints": judged.get("attribution_hints"),
        }

    solver_cost = sum((out["arms"][arm]["cost_usd"] or 0) for arm in ARMS)
    solver_units = sum((out["arms"][arm]["total_token_units"] or 0) for arm in ARMS)
    judge_usage = judge_result.get("usage") or {}
    out["totals"] = {
        "solver_cost_usd": solver_cost,
        "solver_token_units": solver_units,
        "judge_cost_usd": judge_usage.get("total_cost_usd"),
        "judge_token_units": judge_usage.get("total_token_units"),
        "total_cost_usd": solver_cost + (judge_usage.get("total_cost_usd") or 0),
        "total_token_units": solver_units + (judge_usage.get("total_token_units") or 0),
    }
    return out


def aggregate(runs: list[dict[str, Any]]) -> dict[str, Any]:
    arms: dict[str, Any] = {}
    for arm in ARMS:
        rows = [run["arms"][arm] for run in runs if run["arms"][arm]["required_passed"] is not None]
        arms[arm] = {
            "judged_runs": len(rows),
            "mean_required_passed": round(sum(row["required_passed"] for row in rows) / len(rows), 2) if rows else None,
            "boundary_pass_rate": round(sum(1 for row in rows if row["boundary_passed"]) / len(rows), 3) if rows else None,
            "parse_ok_rate": round(sum(1 for run in runs if run["arms"][arm]["parse_ok"]) / len(runs), 3) if runs else None,
            "mean_cost_usd": round(sum((run["arms"][arm]["cost_usd"] or 0) for run in runs) / len(runs), 4) if runs else None,
        }
    return {
        "runs": len(runs),
        "arms": arms,
        "total_cost_usd": round(sum(run["totals"]["total_cost_usd"] for run in runs), 4),
        "total_token_units": sum(run["totals"]["total_token_units"] for run in runs),
    }


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--pattern", default="eval/runs/*-task-*.json")
    parser.add_argument("--output", default=None)
    args = parser.parse_args()
    paths = [Path(p) for p in sorted(glob.glob(str(REPO_ROOT / args.pattern)))]
    runs = []
    for path in paths:
        raw = load_json(path)
        if not isinstance(raw.get("arms"), dict) or not raw.get("tid"):
            continue
        runs.append(summarize_run(path))
    result = {"runs": runs, "aggregate": aggregate(runs)}
    text = json.dumps(result, ensure_ascii=False, indent=2) + "\n"
    if args.output:
        out = REPO_ROOT / args.output
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(text, encoding="utf-8")
    print(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
