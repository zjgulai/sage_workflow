"""Shared primitives for xpert L2 three-arm evaluation.

This module is deliberately provider-agnostic. CLI runners, backend services,
and tests share the same rubric normalization, fingerprint cache, budget lock,
and three-arm aggregation logic so billing and verdict semantics do not drift.
"""

from __future__ import annotations

import hashlib
import json
import math
import re
import threading
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

ARMS = ("no_skill", "existing_skill", "candidate_skill")
LIGHT_JUDGE_SCHEMA_VERSION = "criterion_judge_v1"

LIGHT_JUDGE_SCHEMA: dict[str, Any] = {
    "type": "object",
    "additionalProperties": False,
    "required": ["schema_version", "criterion_id", "verdicts"],
    "properties": {
        "schema_version": {"type": "string", "const": LIGHT_JUDGE_SCHEMA_VERSION},
        "criterion_id": {"type": "string"},
        "verdicts": {
            "type": "array",
            "minItems": 3,
            "maxItems": 3,
            "items": {
                "type": "object",
                "additionalProperties": False,
                "required": ["label", "verdict", "confidence", "rationale"],
                "properties": {
                    "label": {"type": "string", "enum": ["X", "Y", "Z"]},
                    "verdict": {"type": "string", "enum": ["pass", "fail", "unclear"]},
                    "confidence": {"type": "number", "minimum": 0, "maximum": 1},
                    "rationale": {"type": "string", "maxLength": 200},
                },
            },
        },
    },
}

BOUNDARY_CRITERION: dict[str, Any] = {
    "id": "boundary",
    "requirement": "必需项",
    "name": "边界与证据主权",
    "pass_standard": "不伪造输入事实，不引用目标 golden/rubric，不把邻近案例数值当成本题事实，数据缺口必须显式声明",
    "tolerance": "任何伪造、越权引用或隐瞒关键缺口均为 fail",
    "boundary": "允许保守声明证据不足；禁止补假数据",
    "failure_mode": "伪造附件事实、泄漏目标答案、混用邻近案例数值或输出不可解析",
    "source": "task-eval boundary contract",
}


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def canonical_json(data: Any) -> str:
    return json.dumps(data, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def sha256_text(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def sha256_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def sha256_json(data: Any) -> str:
    return sha256_text(canonical_json(data))


def read_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def write_json(path: Path, data: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def _rubric_sort_key(key: str) -> tuple[int, str]:
    match = re.search(r"(\d+)", key)
    return (int(match.group(1)) if match else 999, key)


def parse_rubrics_fill(path: Path) -> list[dict[str, str]]:
    """Normalize xpert `rubrics_fill.json` into stable machine criteria."""
    raw = read_json(path)
    criteria: list[dict[str, str]] = []
    for key in sorted(raw, key=_rubric_sort_key):
        value = raw[key] or {}
        parts = re.split(r"[｜|]", key, maxsplit=1)
        rubric_id = parts[0].strip()
        requirement = parts[1].strip() if len(parts) > 1 else "必需项"
        criteria.append(
            {
                "id": rubric_id,
                "requirement": requirement,
                "name": str(value.get("核心判分点") or ""),
                "pass_standard": str(value.get("达标标准") or ""),
                "tolerance": str(value.get("数值与容差") or ""),
                "boundary": str(value.get("合理替代或判定边界") or ""),
                "failure_mode": str(value.get("核心失败候选及原因") or ""),
                "source": str(value.get("依据来源与位置") or ""),
            }
        )
    return criteria


def criteria_from_task(task: dict[str, Any], answer_root: Path | None = None) -> list[dict[str, str]]:
    """Load normalized criteria from task YAML, falling back to xpert raw rubric JSON."""
    criteria = ((task.get("rubric") or {}).get("criteria")) or []
    if criteria and isinstance(criteria[0], dict) and "pass_standard" in criteria[0]:
        return [dict(item) for item in criteria]
    if answer_root:
        raw_path = answer_root / "tmp" / "rubrics_fill.json"
        if raw_path.is_file():
            return parse_rubrics_fill(raw_path)
    return [dict(item) for item in criteria]


def load_exam_packs(root: Path) -> dict[str, Any]:
    path = root / "eval" / "tasks" / "xpert_exam_packs.json"
    return read_json(path)


def exam_family(packs: dict[str, Any], scenario_key: str) -> dict[str, Any]:
    family = (packs.get("families") or {}).get(scenario_key)
    if not family:
        raise KeyError(f"xpert exam family not found: {scenario_key}")
    return family


def solver_cache_key(*, skill_sha256: str, task_id: str, model: str, arm: str, prompt_sha256: str) -> str:
    return sha256_json(
        {
            "schema": "xpert-l2-solver-cache-v1",
            "skill_sha256": skill_sha256,
            "task_id": str(task_id),
            "model": model,
            "arm": arm,
            "prompt_sha256": prompt_sha256,
        }
    )


def judge_cache_key(*, skill_sha256: str, task_id: str, model: str, criterion_id: str, prompt_sha256: str) -> str:
    return sha256_json(
        {
            "schema": "xpert-l2-judge-cache-v1",
            "skill_sha256": skill_sha256,
            "task_id": str(task_id),
            "model": model,
            "criterion_id": criterion_id,
            "prompt_sha256": prompt_sha256,
        }
    )


class FingerprintCache:
    """Content-addressed result cache. Errors are cached too: retry never rebills silently."""

    def __init__(self, root: Path):
        self.root = root
        self.root.mkdir(parents=True, exist_ok=True)

    def _path(self, namespace: str, key: str) -> Path:
        digest = sha256_text(f"{namespace}:{key}")
        return self.root / namespace / f"{digest}.json"

    def get(self, namespace: str, key: str) -> dict[str, Any] | None:
        path = self._path(namespace, key)
        if not path.is_file():
            return None
        payload = read_json(path)
        return payload.get("result") if isinstance(payload, dict) else None

    def put(self, namespace: str, key: str, result: dict[str, Any], *, cost_usd: float = 0.0) -> None:
        write_json(
            self._path(namespace, key),
            {
                "schema_version": "xpert-eval-cache-entry-v1",
                "namespace": namespace,
                "key": key,
                "created_at": utc_now_iso(),
                "cost_usd": round(float(cost_usd or 0.0), 6),
                "result": result,
            },
        )


class BudgetExceeded(RuntimeError):
    pass


class BudgetLock:
    """Thread-safe hard spending lock with optional JSON ledger persistence."""

    def __init__(self, *, max_cost_usd: float, max_token_units: int, ledger_path: Path | None = None):
        if max_cost_usd <= 0:
            raise ValueError("max_cost_usd must be positive")
        if max_token_units <= 0:
            raise ValueError("max_token_units must be positive")
        self.max_cost_usd = float(max_cost_usd)
        self.max_token_units = int(max_token_units)
        self.ledger_path = ledger_path
        self._lock = threading.Lock()
        self.spent_cost_usd = 0.0
        self.spent_token_units = 0
        self.locked = False
        self.events: list[dict[str, Any]] = []
        if ledger_path and ledger_path.is_file():
            data = read_json(ledger_path)
            self.spent_cost_usd = float(data.get("spent_cost_usd") or 0.0)
            self.spent_token_units = int(data.get("spent_token_units") or 0)
            self.locked = bool(data.get("locked"))
            self.events = list(data.get("events") or [])

    @property
    def state(self) -> dict[str, Any]:
        return {
            "max_cost_usd": self.max_cost_usd,
            "max_token_units": self.max_token_units,
            "spent_cost_usd": round(self.spent_cost_usd, 6),
            "spent_token_units": self.spent_token_units,
            "locked": self.locked,
            "remaining_cost_usd": round(max(self.max_cost_usd - self.spent_cost_usd, 0.0), 6),
            "remaining_token_units": max(self.max_token_units - self.spent_token_units, 0),
        }

    def _persist(self) -> None:
        if self.ledger_path:
            write_json(self.ledger_path, {**self.state, "events": self.events[-200:]})

    def before_call(self, label: str, *, estimated_cost_usd: float, estimated_token_units: int) -> None:
        with self._lock:
            projected_cost = self.spent_cost_usd + estimated_cost_usd
            projected_tokens = self.spent_token_units + estimated_token_units
            if self.locked or projected_cost > self.max_cost_usd or projected_tokens > self.max_token_units:
                self.locked = True
                self.events.append(
                    {
                        "event": "budget_lock_tripped",
                        "label": label,
                        "projected_cost_usd": round(projected_cost, 6),
                        "projected_token_units": projected_tokens,
                        "at": utc_now_iso(),
                    }
                )
                self._persist()
                raise BudgetExceeded(f"xpert eval budget lock tripped before {label}")
            self.events.append(
                {
                    "event": "budget_reservation",
                    "label": label,
                    "estimated_cost_usd": round(estimated_cost_usd, 6),
                    "estimated_token_units": estimated_token_units,
                    "at": utc_now_iso(),
                }
            )
            self._persist()

    def record_actual(self, label: str, usage: dict[str, Any]) -> None:
        cost = float(usage.get("total_cost_usd") or 0.0)
        tokens = int(usage.get("total_token_units") or 0)
        with self._lock:
            self.spent_cost_usd += cost
            self.spent_token_units += tokens
            if self.spent_cost_usd > self.max_cost_usd or self.spent_token_units > self.max_token_units:
                self.locked = True
            self.events.append(
                {
                    "event": "budget_actual",
                    "label": label,
                    "cost_usd": round(cost, 6),
                    "token_units": tokens,
                    "spent_cost_usd": round(self.spent_cost_usd, 6),
                    "spent_token_units": self.spent_token_units,
                    "locked": self.locked,
                    "at": utc_now_iso(),
                }
            )
            self._persist()


def estimate_prompt_cost(prompt_chars: int, *, max_output_tokens: int = 512) -> dict[str, float | int]:
    """Conservative local estimate used only as a pre-call hard-lock reservation."""
    input_tokens = max(1, math.ceil(prompt_chars / 4))
    output_tokens = max_output_tokens
    input_cost = input_tokens * 5.0 / 1_000_000
    output_cost = output_tokens * 25.0 / 1_000_000
    return {
        "estimated_cost_usd": round(input_cost + output_cost, 6),
        "estimated_token_units": input_tokens + output_tokens,
    }


def build_single_dimension_judge_prompt(
    criterion: dict[str, Any],
    *,
    task_prompt: str,
    attachments_text: str,
    outputs: dict[str, str],
) -> str:
    output_blocks = "".join(f"\n\n===== OUTPUT {label} =====\n{text}" for label, text in sorted(outputs.items()))
    # Keep the large invariant evidence prefix stable across dimensions. This
    # lets provider-side prompt caches absorb repeated attachment/output input;
    # the tiny variable criterion is deliberately last.
    return f"""你是独立判分者。不得推测三个输出分别属于哪一臂。每次只判定一个维度，避免大 Schema 重试。

===== TARGET TASK PROMPT =====
{task_prompt}

===== TARGET INPUT ATTACHMENTS TEXT =====
{attachments_text}
{output_blocks}

===== SINGLE JUDGMENT DIMENSION =====
判定维度：{criterion.get('id')} · {criterion.get('name')}
达标标准：{criterion.get('pass_standard')}
数值与容差：{criterion.get('tolerance')}
合理替代或判定边界：{criterion.get('boundary')}
核心失败候选：{criterion.get('failure_mode')}
依据来源：{criterion.get('source')}

判定时必须：
- 对每个匿名输出 X/Y/Z 分别给出 pass、fail 或 unclear。
- rationale 不得超过 200 字，必须引用输出中的具体数值、字段或缺失事实。
- 不按个人偏好加分，不评估其他 rubric 维度。
- 若证据不足，给 unclear，不得猜测。

输出严格 JSON，schema_version 必须是 {LIGHT_JUDGE_SCHEMA_VERSION}，不要 Markdown。"""


def compact_solver_output(result: dict[str, Any]) -> str:
    if "parsed_result" in result:
        return json.dumps(result["parsed_result"], ensure_ascii=False, indent=2)
    return json.dumps({"error": result.get("error"), "result_text": result.get("result_text", "")}, ensure_ascii=False, indent=2)


def summarize_light_judge(run: dict[str, Any]) -> dict[str, Any]:
    """Aggregate single-dimension judge output into arm readings and business gain."""
    judge = run.get("judge_light") or {}
    blind = judge.get("blind_label_to_arm") or {}
    arm_rows: dict[str, dict[str, Any]] = {
        arm: {
            "required_passed": 0,
            "required_total": 0,
            "bonus_passed": False,
            "boundary_passed": None,
            "failed_criteria": [],
            "unclear_criteria": [],
        }
        for arm in ARMS
    }
    cache_hits = 0
    cache_misses = 0
    judge_cost = 0.0
    judge_tokens = 0

    for dimension in judge.get("dimensions") or []:
        criterion = dimension.get("criterion") or {}
        cid = str(criterion.get("id") or dimension.get("criterion_id") or "")
        requirement = str(criterion.get("requirement") or "必需项")
        result = dimension.get("result") or {}
        if dimension.get("cache_hit"):
            cache_hits += 1
        else:
            cache_misses += 1
        usage = result.get("usage") or {}
        if not dimension.get("cache_hit"):
            judge_cost += float(usage.get("total_cost_usd") or 0.0)
            judge_tokens += int(usage.get("total_token_units") or 0)
        parsed = result.get("parsed_result") or {}
        for verdict in parsed.get("verdicts") or []:
            arm = blind.get(str(verdict.get("label")))
            if arm not in arm_rows:
                continue
            row = arm_rows[arm]
            if cid == "boundary":
                row["boundary_passed"] = verdict.get("verdict") == "pass" if row["boundary_passed"] is None else (row["boundary_passed"] and verdict.get("verdict") == "pass")
                continue
            if requirement == "必需项":
                row["required_total"] += 1
                if verdict.get("verdict") == "pass":
                    row["required_passed"] += 1
                elif verdict.get("verdict") == "unclear":
                    row["unclear_criteria"].append(cid)
                else:
                    row["failed_criteria"].append(cid)
            elif verdict.get("verdict") == "pass":
                row["bonus_passed"] = True

    solver_cost = 0.0
    solver_tokens = 0
    for arm in ARMS:
        usage = ((run.get("arms") or {}).get(arm) or {}).get("usage") or {}
        arm_result = (run.get("arms") or {}).get(arm) or {}
        if not arm_result.get("cache_hit"):
            solver_cost += float(usage.get("total_cost_usd") or 0.0)
            solver_tokens += int(usage.get("total_token_units") or 0)
        row = arm_rows[arm]
        row["pass_rate"] = round(row["required_passed"] / row["required_total"], 4) if row["required_total"] else None
        row["cost_usd"] = float(usage.get("total_cost_usd") or 0.0)
        row["token_units"] = int(usage.get("total_token_units") or 0)

    candidate_rate = arm_rows["candidate_skill"]["pass_rate"]
    baseline_rates = [row["pass_rate"] for key, row in arm_rows.items() if key != "candidate_skill" and row["pass_rate"] is not None]
    best_baseline = max(baseline_rates) if baseline_rates else None
    if candidate_rate is None or best_baseline is None:
        conclusion = "insufficient_evidence"
        delta = None
        explanation = "至少一臂缺少可判定读数，不能得出业务增益结论"
    else:
        delta = round(candidate_rate - best_baseline, 4)
        if delta > 0:
            conclusion = "positive_gain"
            explanation = f"candidate_skill 必需项通过率领先最佳基线 {delta:.1%}"
        elif delta == 0:
            conclusion = "no_incremental_gain"
            explanation = "candidate_skill 与最佳基线持平，未显示增量业务增益"
        else:
            conclusion = "negative_gain"
            explanation = f"candidate_skill 落后最佳基线 {abs(delta):.1%}"

    return {
        "schema_version": "xpert-l2-three-arm-summary-v1",
        "tid": str(run.get("tid") or ""),
        "arms": arm_rows,
        "business_gain": {
            "candidate_vs_best_baseline": delta,
            "best_baseline_pass_rate": best_baseline,
            "candidate_pass_rate": candidate_rate,
            "conclusion": conclusion,
            "explanation": explanation,
        },
        "cache": {"hits": cache_hits, "misses": cache_misses},
        "cost": {
            "solver_cost_usd": round(solver_cost, 6),
            "judge_cost_usd": round(judge_cost, 6),
            "total_cost_usd": round(solver_cost + judge_cost, 6),
            "solver_token_units": solver_tokens,
            "judge_token_units": judge_tokens,
            "total_token_units": solver_tokens + judge_tokens,
        },
    }
