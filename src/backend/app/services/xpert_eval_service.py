"""xpert L2 exam planning and execution orchestration for the refinery.

The service writes runtime-only cohorts under data/refinery and delegates the
actual model calls to scripts/run_task_eval_claude.py, which owns the content
fingerprint cache and USD/token hard lock. Tests can therefore validate the
orchestration contract without invoking a live paid model.
"""

from __future__ import annotations

import hashlib
import json
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import yaml

from app.core.config import get_settings


def repo_root() -> Path:
    root = get_settings().repository_root
    if str(root) not in sys.path:
        sys.path.insert(0, str(root))
    return root


def _shared():
    root = repo_root()
    if str(root) not in sys.path:
        sys.path.insert(0, str(root))
    from skills._shared import xpert_eval_harness

    return xpert_eval_harness


def _rel(root: Path, path: Path) -> str:
    try:
        return path.relative_to(root).as_posix()
    except ValueError:
        return str(path)


def load_exam_packs() -> dict[str, Any]:
    root = repo_root()
    return json.loads((root / "eval" / "tasks" / "xpert_exam_packs.json").read_text(encoding="utf-8"))


def choose_existing_skill_path(scenario_key: str, preferred_skill_names: list[str] | None = None) -> str:
    """Choose the current production baseline skill for the existing arm."""
    root = repo_root()
    for name in preferred_skill_names or []:
        candidate = root / "skills" / name / "SKILL.md"
        if candidate.is_file():
            return _rel(root, candidate)
    taxonomy = json.loads((root / "src/backend/app/data/org_taxonomy.json").read_text(encoding="utf-8"))
    for item in taxonomy.get("lute_skills") or []:
        if item.get("scenario") != scenario_key:
            continue
        candidate = root / "skills" / str(item.get("name")) / "SKILL.md"
        if candidate.is_file():
            return _rel(root, candidate)
    raise ValueError(f"scenario {scenario_key} has no production existing-skill baseline")


def build_exam_plan(
    *,
    scenario_key: str,
    candidate_bundle_dir: Path,
    preferred_existing_skill_names: list[str] | None = None,
    exam_tid: str | None = None,
    max_budget_usd: float = 0.50,
    max_token_units: int = 200_000,
) -> dict[str, Any]:
    harness = _shared()
    root = repo_root()
    packs = load_exam_packs()
    family = (packs.get("families") or {}).get(scenario_key)
    if not family:
        raise ValueError(f"未找到场景家族 {scenario_key} 的 xpert 考卷映射")
    benchmarks = family.get("benchmarks") or []
    exam = next((item for item in benchmarks if str(item["tid"]) == str(exam_tid)), None) if exam_tid else None
    if exam_tid and not exam:
        raise ValueError(f"tid {exam_tid} 不在 {scenario_key} 精选考卷内")
    exam = exam or benchmarks[0]
    answer_rubric = root / str(exam["answer_path"]) / "tmp" / "rubrics_fill.json"
    criteria = harness.parse_rubrics_fill(answer_rubric)
    skill_md = candidate_bundle_dir / "SKILL.md"
    if not skill_md.is_file():
        raise ValueError(f"candidate bundle missing SKILL.md: {candidate_bundle_dir}")
    existing_path = choose_existing_skill_path(scenario_key, preferred_existing_skill_names)
    candidate_sha = hashlib.sha256(skill_md.read_bytes()).hexdigest()
    return {
        "schema_version": "xpert-l2-exam-plan-v1",
        "scenario_key": scenario_key,
        "scenario_title": family.get("title"),
        "exam": exam,
        "alternative_benchmark_tids": [str(item["tid"]) for item in benchmarks if str(item["tid"]) != str(exam["tid"])],
        "hard_negative": family.get("hard_negative"),
        "rubric_criteria_count": len(criteria),
        "judge_schema_version": harness.LIGHT_JUDGE_SCHEMA_VERSION,
        "fingerprint_contract": {
            "required_parts": ["skill_sha256", "task_id", "model", "criterion_id", "prompt_sha256"],
            "skill_sha256": candidate_sha,
            "task_id": str(exam["tid"]),
        },
        "budget_contract": {
            "max_cost_usd": max_budget_usd,
            "max_token_units": max_token_units,
            "hard_lock": True,
            "cache_errors": True,
            "cache_hits_zero_marginal_cost": True,
        },
        "arms": {
            "no_skill": {"kind": "baseline", "skill_path": None},
            "existing_skill": {"kind": "production_baseline", "skill_path": existing_path},
            "candidate_skill": {"kind": "revision_under_test", "skill_path": str(candidate_bundle_dir)},
        },
    }


def _write_json(path: Path, data: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def write_runtime_cohort(plan: dict[str, Any], work_dir: Path) -> tuple[Path, Path]:
    """Write a one-task cohort YAML plus candidate overlay for prepare_task_eval_inputs."""
    harness = _shared()
    root = repo_root()
    exam = plan["exam"]
    tid = str(exam["tid"])
    pack_root = root / str(exam["xpert_skill_path"])
    answer_rubric = root / str(exam["answer_path"]) / "tmp" / "rubrics_fill.json"
    input_files = sorted((pack_root / "assets" / "inputs").glob("*.xlsx"))
    task = {
        "schema_version": "xpert-task-eval-v1",
        "status": "ready",
        "tid": tid,
        "family": {"s2": exam["s2"], "s3": exam["s3"], "scenario_key": plan["scenario_key"]},
        "source": {
            "xpert_skill_path": exam["xpert_skill_path"],
            "xpert_answer_path": exam["answer_path"],
            "exam_pack": "eval/tasks/xpert_exam_packs.json",
        },
        "input_profile": {"attachments": [{"file": path.name, "bytes": path.stat().st_size} for path in input_files]},
        "rubric": {"evaluation_variant": "original_rubric", "criteria": harness.parse_rubrics_fill(answer_rubric)},
        "arms": {
            "existing_skill": {"skill_path": plan["arms"]["existing_skill"]["skill_path"]},
            "candidate_skill": {"skill_path": plan["arms"]["candidate_skill"]["skill_path"], "source_tid": "refinery-revision-under-test"},
        },
        "execution_plan": {"artifact_mode": "structured deliverable blueprint", "solver_contract_version": "v2"},
    }
    cohort_dir = work_dir / "cohort"
    cohort_dir.mkdir(parents=True, exist_ok=True)
    task_path = cohort_dir / f"{tid}.yaml"
    task_path.write_text(yaml.safe_dump(task, allow_unicode=True, sort_keys=False), encoding="utf-8")
    overlay_path = work_dir / "candidate-overlay.yaml"
    overlay_path.write_text(
        yaml.safe_dump({"tasks": {tid: {"skill_path": plan["arms"]["candidate_skill"]["skill_path"]}}}, allow_unicode=True, sort_keys=False),
        encoding="utf-8",
    )
    return task_path, overlay_path


def _run_command(cmd: list[str], *, timeout_seconds: int, allow_nonzero: bool = False) -> dict[str, Any]:
    proc = subprocess.run(cmd, cwd=str(repo_root()), capture_output=True, text=True, timeout=timeout_seconds)
    if proc.returncode != 0 and not allow_nonzero:
        tail = (proc.stderr or proc.stdout or "")[-2000:]
        raise RuntimeError(f"command failed ({proc.returncode}): {' '.join(cmd[:3])} ...\n{tail}")
    return {"cmd": cmd, "exit_code": proc.returncode, "stdout_tail": proc.stdout[-2000:], "stderr_tail": proc.stderr[-1000:]}


def execute_exam_plan(
    plan: dict[str, Any],
    *,
    submission_id: str,
    revision_number: int,
    timeout_seconds: int = 1800,
    work_root: Path | None = None,
    cache_root: Path | None = None,
) -> dict[str, Any]:
    """Execute prepare → solve → judge-light and return machine-readable metrics."""
    harness = _shared()
    root = repo_root()
    exam = plan["exam"]
    tid = str(exam["tid"])
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    batch_id = f"refinery-{submission_id[:8]}-r{revision_number}-{stamp}"
    run_id = f"{stamp}-refinery-{submission_id[:8]}"
    work_dir = (work_root or (root / "data" / "refinery" / submission_id / "xpert-l2")) / batch_id
    cohort_path, overlay_path = write_runtime_cohort(plan, work_dir)
    prepared_root = work_dir / "prepared"
    runs_root = work_dir / "runs"
    # Cross-run content cache: identical revision/question/model fingerprints are never billed twice.
    cache_dir = cache_root or (root / "data" / "xpert-eval-cache")
    ledger_path = work_dir / "budget-ledger.json"
    max_budget = float(plan["budget_contract"]["max_cost_usd"])
    max_tokens = int(plan["budget_contract"]["max_token_units"])

    commands: list[dict[str, Any]] = []
    commands.append(
        _run_command(
            [
                sys.executable,
                "scripts/prepare_task_eval_inputs.py",
                "--cohort",
                str(cohort_path.parent),
                "--output-root",
                str(prepared_root),
                "--batch-id",
                batch_id,
                "--tid",
                tid,
                "--contract-version",
                "v2",
                "--candidate-skills-overlay",
                str(overlay_path),
            ],
            timeout_seconds=300,
        )
    )
    commands.append(
        _run_command(
            [
                sys.executable,
                "scripts/run_task_eval_claude.py",
                "solve",
                "--batch-id",
                batch_id,
                "--tid",
                tid,
                "--run-id",
                run_id,
                "--parallel",
                "1",
                "--input-root",
                str(prepared_root),
                "--output-root",
                str(runs_root),
                "--cache-dir",
                str(cache_dir),
                "--budget-ledger",
                str(ledger_path),
                "--max-cost-usd",
                str(max_budget),
                "--max-token-units",
                str(max_tokens),
                "--timeout-seconds",
                str(timeout_seconds),
            ],
            timeout_seconds=timeout_seconds * 3 + 60,
        )
    )
    run_file = runs_root / f"{run_id}-task-{tid}.json"
    commands.append(
        _run_command(
            [
                sys.executable,
                "scripts/run_task_eval_claude.py",
                "judge-light",
                "--run-file",
                str(run_file),
                "--cache-dir",
                str(cache_dir),
                "--budget-ledger",
                str(ledger_path),
                "--max-cost-usd",
                str(max_budget),
                "--max-token-units",
                str(max_tokens),
                "--timeout-seconds",
                str(timeout_seconds),
            ],
            timeout_seconds=timeout_seconds * 12 + 60,
            allow_nonzero=True,
        )
    )
    if not run_file.is_file():
        raise RuntimeError(f"judge-light did not write run file: {run_file}")
    run = json.loads(run_file.read_text(encoding="utf-8"))
    summary = harness.summarize_light_judge(run)
    return {
        "execution_mode": "live_claude_cli",
        "run_file": _rel(root, run_file),
        "run_status": run.get("status"),
        "batch_id": batch_id,
        "cohort_task_yaml": _rel(root, cohort_path),
        "commands": [{"cmd_tail": " ".join(item["cmd"][-8:]), "stdout_tail": item["stdout_tail"][-500:]} for item in commands],
        "three_arm_summary": summary,
        "budget": (run.get("judge_light") or {}).get("budget") or run.get("budget"),
        "cache": (run.get("judge_light") or {}).get("cache"),
    }
