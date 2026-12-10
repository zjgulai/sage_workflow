#!/usr/bin/env python3
"""Run two-arm (no_skill vs candidate_skill) evals for under-review checklist skills.

Reads examples/evals.json plus attachments, executes solvers through the local
Claude CLI, judges each expectation blind with lightweight cached verdicts, and
writes incremental per-run artifacts to eval/runs/checklist/.

Usage:
  python3 scripts/run_checklist_eval_claude.py run --skill crisis-statement-approval-checklist
  python3 scripts/run_checklist_eval_claude.py summary
"""

from __future__ import annotations

import argparse
import concurrent.futures
import json
import subprocess
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT))

from skills._shared.xpert_eval_harness import FingerprintCache, sha256_text  # noqa: E402

ARMS = ("no_skill", "candidate_skill")
MODEL = "vod/gpt-6-astra[1m]"
BASE_URL = "http://127.0.0.1:3425"
RUNS_DIR = REPO_ROOT / "eval" / "runs" / "checklist"
CACHE = FingerprintCache(REPO_ROOT / "eval" / "runs" / ".cache")

JUDGE_SCHEMA: dict[str, Any] = {
    "type": "object",
    "additionalProperties": False,
    "required": ["verdict", "reason"],
    "properties": {
        "verdict": {"type": "string", "enum": ["pass", "fail", "partial"]},
        "reason": {"type": "string", "description": "不超过50字的判定理由"},
    },
}


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def claude_text_call(prompt: str, timeout_seconds: int = 600, effort: str = "medium") -> dict[str, Any]:
    """Free-form solver call: no json-schema constraint, preserving structural discrimination."""
    cmd = [
        "claude", "-p", "--bare", "--output-format", "json",
        "--no-session-persistence", "--permission-prompts", "none",
        "--effort", effort,
        "--model", MODEL,
        "--settings", json.dumps({"env": {"ANTHROPIC_BASE_URL": BASE_URL}}, separators=(",", ":")),
    ]
    started = time.time()
    proc = subprocess.run(cmd, input=prompt, text=True, capture_output=True, timeout=timeout_seconds)
    wall_ms = round((time.time() - started) * 1000, 1)
    record: dict[str, Any] = {"exit_code": proc.returncode, "wall_ms": wall_ms, "stderr": proc.stderr[-2000:]}
    try:
        cli_json = json.loads(proc.stdout)
    except json.JSONDecodeError:
        record["error"] = "cli_output_not_json"
        record["stdout_tail"] = proc.stdout[-2000:]
        return record
    record["result_text"] = cli_json.get("result", "")
    record["is_error"] = bool(cli_json.get("is_error"))
    usage = cli_json.get("usage") or {}
    record["usage"] = {
        "input_tokens": usage.get("input_tokens"),
        "output_tokens": usage.get("output_tokens"),
        "cache_read_input_tokens": usage.get("cache_read_input_tokens"),
        "total_cost_usd": cli_json.get("total_cost_usd"),
    }
    return record


def claude_judge_call(prompt: str, timeout_seconds: int = 300) -> dict[str, Any]:
    cmd = [
        "claude", "-p", "--bare", "--output-format", "json",
        "--no-session-persistence", "--permission-prompts", "none",
        "--effort", "low",
        "--model", MODEL,
        "--settings", json.dumps({"env": {"ANTHROPIC_BASE_URL": BASE_URL}}, separators=(",", ":")),
        "--json-schema", json.dumps(JUDGE_SCHEMA, separators=(",", ":")),
    ]
    started = time.time()
    proc = subprocess.run(cmd, input=prompt, text=True, capture_output=True, timeout=timeout_seconds)
    wall_ms = round((time.time() - started) * 1000, 1)
    record: dict[str, Any] = {"exit_code": proc.returncode, "wall_ms": wall_ms}
    try:
        cli_json = json.loads(proc.stdout)
        structured = cli_json.get("structured_output") or json.loads(cli_json.get("result", "{}"))
        record["verdict"] = structured.get("verdict")
        record["reason"] = structured.get("reason", "")
        usage = cli_json.get("usage") or {}
        record["usage"] = {"total_cost_usd": cli_json.get("total_cost_usd"), "output_tokens": usage.get("output_tokens")}
    except (json.JSONDecodeError, AttributeError) as exc:
        record["error"] = f"judge_parse_failure: {exc}"
        record["stdout_tail"] = proc.stdout[-1500:]
    return record


def load_skill_eval(skill: str) -> tuple[dict[str, Any], str, Path]:
    skill_dir = REPO_ROOT / "under_review_skill" / skill
    evals = json.loads((skill_dir / "examples" / "evals.json").read_text(encoding="utf-8"))
    skill_md = (skill_dir / "SKILL.md").read_text(encoding="utf-8")
    return evals, skill_md, skill_dir


def build_solver_prompt(skill_md: str, arm: str, ev: dict[str, Any], skill_dir: Path) -> str:
    parts: list[str] = []
    if arm == "candidate_skill":
        parts.append(
            "以下是一项工作技能的完整说明。请在完成任务时严格遵循该技能定义的方法、结构与输出要求。\n\n"
            "<skill>\n" + skill_md + "\n</skill>\n"
        )
    parts.append("<task>\n" + ev["prompt"] + "\n</task>")
    attachment_texts: list[str] = []
    for rel in ev.get("files", []):
        fpath = skill_dir / "examples" / rel
        if fpath.is_file():
            attachment_texts.append(f"<attachment name=\"{rel}\">\n{fpath.read_text(encoding='utf-8')}\n</attachment>")
    if attachment_texts:
        parts.append("\n".join(attachment_texts))
    parts.append("请完成上述任务，输出完整结果。")
    return "\n\n".join(parts)


def run_one_solve(skill: str, skill_md: str, ev: dict[str, Any], arm: str, skill_dir: Path) -> dict[str, Any]:
    prompt = build_solver_prompt(skill_md, arm, ev, skill_dir)
    key = sha256_text(f"{skill}|{ev['id']}|{arm}|{prompt}")
    cached = CACHE.get("checklist_solver", key)
    if cached:
        cached["cache_hit"] = True
        return cached
    result = claude_text_call(prompt)
    result.update({
        "skill": skill, "eval_id": ev["id"], "arm": arm,
        "prompt_sha256": key, "solved_at": utc_now_iso(), "cache_hit": False,
    })
    CACHE.put("checklist_solver", key, result, cost_usd=(result.get("usage") or {}).get("total_cost_usd") or 0.0)
    return result


def run_one_judge(skill: str, ev: dict[str, Any], arm: str, output_text: str, expectation: str) -> dict[str, Any]:
    prompt = (
        "评估以下任务输出是否满足指定要求。只根据输出文本本身判断，不要引入外部假设。\n\n"
        f"[要求]\n{expectation}\n\n[任务输出]\n{output_text}\n\n"
        "判定 pass（明确满足）、fail（明确不满足或缺失）或 partial（部分满足），reason 不超过 50 字。"
    )
    key = sha256_text(f"judge|{skill}|{ev['id']}|{arm}|{expectation}|{sha256_text(output_text)}")
    cached = CACHE.get("checklist_judge", key)
    if cached:
        return cached
    result = claude_judge_call(prompt)
    result.update({"skill": skill, "eval_id": ev["id"], "arm": arm, "expectation": expectation, "judged_at": utc_now_iso()})
    CACHE.put("checklist_judge", key, result, cost_usd=(result.get("usage") or {}).get("total_cost_usd") or 0.0)
    return result


def cmd_run(skill: str, workers: int, eval_id: int = 0) -> int:
    evals, skill_md, skill_dir = load_skill_eval(skill)
    if eval_id:
        evals = dict(evals, evals=[e for e in evals["evals"] if e["id"] == eval_id])
        if not evals["evals"]:
            print(f"eval id {eval_id} not found")
            return 1
    RUNS_DIR.mkdir(parents=True, exist_ok=True)
    out_path = RUNS_DIR / f"{skill}-{datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%SZ')}.json"
    state: dict[str, Any] = {"skill": skill, "started_at": utc_now_iso(), "evals": {}}

    def persist() -> None:
        out_path.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")

    for ev in evals["evals"]:
        eval_state: dict[str, Any] = {"arms": {}, "expectations": ev.get("expectations", [])}
        state["evals"][str(ev["id"])] = eval_state
        with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as pool:
            futures = {pool.submit(run_one_solve, skill, skill_md, ev, arm, skill_dir): arm for arm in ARMS}
            for fut in concurrent.futures.as_completed(futures):
                arm = futures[fut]
                solve = fut.result()
                eval_state["arms"][arm] = {"solve": solve, "judged": []}
                persist()
                output_text = solve.get("result_text") or ""
                if not output_text:
                    continue
                for expectation in ev.get("expectations", []):
                    judged = run_one_judge(skill, ev, arm, output_text, expectation)
                    eval_state["arms"][arm]["judged"].append(judged)
                    persist()
    state["finished_at"] = utc_now_iso()
    persist()
    print(f"run_file={out_path}")
    return 0


def verdict_score(verdict: str | None) -> float:
    return {"pass": 1.0, "partial": 0.5}.get(verdict or "", 0.0)


def cmd_summary() -> int:
    files = sorted(RUNS_DIR.glob("*.json"))
    if not files:
        print("no checklist runs found")
        return 1
    latest: dict[str, str] = {}
    for f in files:
        try:
            data = json.loads(f.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            continue
        latest[data.get("skill", "")] = str(f)
    for skill, path in sorted(latest.items()):
        data = json.loads(Path(path).read_text(encoding="utf-8"))
        print(f"\n=== {skill} ({Path(path).name})")
        rows: dict[str, dict[str, list[float]]] = {}
        for eval_id, eval_state in sorted((data.get("evals") or {}).items(), key=lambda kv: int(kv[0])):
            for arm in ARMS:
                judged = ((eval_state.get("arms") or {}).get(arm) or {}).get("judged") or []
                scores = [verdict_score(j.get("verdict")) for j in judged]
                rows.setdefault(eval_id, {})[arm] = scores
        total = {"no_skill": [], "candidate_skill": []}
        for eval_id, arms in rows.items():
            line = f"  eval {eval_id}: "
            for arm in ARMS:
                scores = arms.get(arm) or []
                avg = sum(scores) / len(scores) if scores else 0.0
                total[arm].append(avg)
                line += f"{arm}={avg:.2f}({len(scores)}项) "
            print(line)
        for arm in ARMS:
            overall = sum(total[arm]) / len(total[arm]) if total[arm] else 0.0
            print(f"  overall {arm}: {overall:.2f}")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    run_p = sub.add_parser("run")
    run_p.add_argument("--skill", required=True)
    run_p.add_argument("--workers", type=int, default=2)
    run_p.add_argument("--eval-id", type=int, default=0, help="run only one eval id (smoke test)")
    sub.add_parser("summary")
    args = parser.parse_args()
    if args.command == "run":
        return cmd_run(args.skill, args.workers, args.eval_id)
    return cmd_summary()


if __name__ == "__main__":
    raise SystemExit(main())
