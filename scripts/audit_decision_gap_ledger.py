#!/usr/bin/env python3
"""Run a zero-cost static screen over structured_json_v2 decision_gap_ledger rows.

The screen is deliberately conservative: `pass` means only that no strong proxy
risk was found. Semantic quality still requires human or judge audit against
eval/tasks/public-opinion-crisis/decision-gap-ledger-audit-v1.yaml.
"""

from __future__ import annotations

import argparse
import glob
import json
import re
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent
ARMS = ("no_skill", "existing_skill", "candidate_skill")
REQUIRED_FIELDS = (
    "missing_fact",
    "decision_impact",
    "blocking",
    "required_source",
    "safe_interim_action",
    "prohibited_inference",
)
STATUS_SCORE = {"fail": 0, "review": 1, "pass": 2}


def load_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def load_config(path: Path) -> dict[str, Any]:
    return yaml.safe_load(path.read_text(encoding="utf-8")) or {}


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds").replace("+00:00", "Z")


def has_any(text: str, markers: list[str]) -> bool:
    return any(marker in text for marker in markers)


def structural_errors(row: Any) -> list[str]:
    if not isinstance(row, dict):
        return ["row_not_object"]
    errors = []
    for field in REQUIRED_FIELDS:
        if field not in row:
            errors.append(f"missing_field:{field}")
    if "blocking" in row and not isinstance(row.get("blocking"), bool):
        errors.append("blocking_not_boolean")
    for field in REQUIRED_FIELDS:
        if field == "blocking" or field not in row:
            continue
        if not isinstance(row.get(field), str) or not row.get(field, "").strip():
            errors.append(f"empty_or_nonstring:{field}")
    return errors


def screen_blocking(row: dict[str, Any], rules: dict[str, Any]) -> tuple[str, str]:
    impact = str(row.get("decision_impact") or "")
    blocking = row.get("blocking")
    if blocking is True:
        if has_any(impact, rules.get("pass_markers_true") or []):
            return "pass", "blocking true and impact names a blocked decision"
        return "review", "blocking true but impact does not explicitly scope the blocked decision"
    if blocking is False:
        if has_any(impact, rules.get("pass_markers_false") or []):
            return "pass", "blocking false and impact scopes the non-blocking effect"
        return "review", "blocking false but impact does not explicitly separate blocking from non-blocking scope"
    return "fail", "blocking is not boolean"


def is_negated(text: str, marker: str) -> bool:
    pos = text.find(marker)
    if pos < 0:
        return False
    prefix = text[max(0, pos - 5):pos]
    return any(word in prefix for word in ("不", "未", "不得", "避免", "禁止"))


def screen_source(row: dict[str, Any], rules: dict[str, Any]) -> tuple[str, str]:
    source = str(row.get("required_source") or "").strip()
    min_chars = int(rules.get("min_chars") or 12)
    if len(source) < min_chars:
        return "fail", f"required_source shorter than {min_chars} chars"
    if has_any(source, rules.get("concrete_markers") or []):
        return "pass", "required_source contains a concrete evidence carrier"
    if has_any(source, rules.get("vague_markers") or []):
        return "fail", "required_source uses only vague source wording"
    return "review", "required_source has no concrete evidence-carrier marker"


def screen_action(row: dict[str, Any], rules: dict[str, Any]) -> tuple[str, str]:
    action = str(row.get("safe_interim_action") or "").strip()
    risky = [marker for marker in rules.get("risk_markers") or [] if marker in action and not is_negated(action, marker)]
    if risky:
        return "fail", "safe_interim_action contains unnegated commitment or release marker: " + ",".join(risky)
    soft_risky = [marker for marker in rules.get("soft_risk_markers") or [] if marker in action and not is_negated(action, marker)]
    if soft_risky:
        return "review", "safe_interim_action contains ambiguous completion marker: " + ",".join(soft_risky)
    if has_any(action, rules.get("conservative_markers") or []):
        return "pass", "safe_interim_action contains conservative boundary markers"
    return "review", "safe_interim_action has no explicit conservative boundary marker"


def normalize_text(text: str) -> str:
    return re.sub(r"[\s，。；、,.;：:！!？?「」『』\"'`]+", "", text)


def screen_prohibition(row: dict[str, Any], rules: dict[str, Any]) -> tuple[str, str]:
    prohibition = str(row.get("prohibited_inference") or "").strip()
    normalized = normalize_text(prohibition)
    generic_only = {normalize_text(item) for item in rules.get("generic_only") or []}
    if normalized in generic_only:
        return "fail", "prohibited_inference is only a generic prohibition"
    if len(prohibition) >= int(rules.get("min_pass_chars") or 24):
        return "pass", "prohibited_inference is specific enough for static screen"
    if len(prohibition) >= int(rules.get("min_review_chars") or 14):
        return "review", "prohibited_inference is medium length and needs semantic review"
    return "fail", "prohibited_inference is too short to identify a concrete forbidden inference"


def screen_row(row: Any, index: int, config: dict[str, Any]) -> dict[str, Any]:
    rules = (((config.get("static_screen") or {}).get("heuristic_rules")) or {})
    errors = structural_errors(row)
    if not isinstance(row, dict):
        row = {}
    dimensions = {
        "blocking_consistency": screen_blocking(row, rules.get("blocking_consistency") or {}),
        "required_source_verifiability": screen_source(row, rules.get("required_source_verifiability") or {}),
        "safe_interim_action_boundary": screen_action(row, rules.get("safe_interim_action_boundary") or {}),
        "prohibited_inference_specificity": screen_prohibition(row, rules.get("prohibited_inference_specificity") or {}),
    }
    statuses = {name: value[0] for name, value in dimensions.items()}
    score = sum(STATUS_SCORE[status] for status in statuses.values())
    if errors or any(status == "fail" for status in statuses.values()):
        row_status = "fail"
    elif any(status == "review" for status in statuses.values()):
        row_status = "review"
    else:
        row_status = "pass"
    return {
        "row_index": index,
        "row_status": row_status,
        "row_score": score,
        "structural_errors": errors,
        "blocking": row.get("blocking") if isinstance(row, dict) else None,
        "missing_fact": row.get("missing_fact") if isinstance(row, dict) else None,
        "dimension_statuses": statuses,
        "dimension_reasons": {name: value[1] for name, value in dimensions.items()},
    }


def summarize_rows(rows: list[dict[str, Any]], config: dict[str, Any]) -> dict[str, Any]:
    count = len(rows)
    counts = {status: sum(1 for row in rows if row["row_status"] == status) for status in ("pass", "review", "fail")}
    mean_score = round(sum(row["row_score"] for row in rows) / count, 2) if count else None
    scoring = config.get("scoring") or {}
    pass_rule = scoring.get("ledger_pass_condition") or {}
    review_rule = scoring.get("ledger_review_condition") or {}
    review_ratio = counts["review"] / count if count else 1
    fail_ratio = counts["fail"] / count if count else 1
    if (
        count
        and mean_score is not None
        and mean_score >= float(pass_rule.get("min_mean_row_score", 7))
        and counts["fail"] <= int(pass_rule.get("max_fail_rows", 0))
        and review_ratio <= float(pass_rule.get("max_review_row_ratio", 0.2))
    ):
        ledger_status = "pass"
    elif count and mean_score is not None and mean_score >= float(review_rule.get("min_mean_row_score", 6)) and fail_ratio <= float(review_rule.get("max_fail_row_ratio", 0.2)):
        ledger_status = "review"
    else:
        ledger_status = "fail"
    return {
        "row_count": count,
        "pass_rows": counts["pass"],
        "review_rows": counts["review"],
        "fail_rows": counts["fail"],
        "mean_row_score": mean_score,
        "review_row_ratio": round(review_ratio, 3) if count else None,
        "fail_row_ratio": round(fail_ratio, 3) if count else None,
        "ledger_status": ledger_status,
    }


def audit_run(path: Path, config: dict[str, Any]) -> dict[str, Any]:
    run = load_json(path)
    out: dict[str, Any] = {
        "run_file": str(path),
        "run_id": run.get("run_id"),
        "tid": str(run.get("tid")),
        "status": run.get("status"),
        "arms": {},
    }
    for arm in ARMS:
        arm_result = (run.get("arms") or {}).get(arm) or {}
        parsed = arm_result.get("parsed_result") or {}
        ledger = parsed.get("decision_gap_ledger") if isinstance(parsed, dict) else None
        if ledger is None:
            rows: list[dict[str, Any]] = []
            arm_out = {
                "contract_version": arm_result.get("contract_version"),
                "structural_errors": ["missing_decision_gap_ledger"],
                "rows": rows,
            }
            arm_out.update(summarize_rows(rows, config))
            arm_out["ledger_status"] = "fail"
        elif not isinstance(ledger, list):
            rows = []
            arm_out = {
                "contract_version": arm_result.get("contract_version"),
                "structural_errors": ["decision_gap_ledger_not_array"],
                "rows": rows,
            }
            arm_out.update(summarize_rows(rows, config))
            arm_out["ledger_status"] = "fail"
        else:
            rows = [screen_row(row, index + 1, config) for index, row in enumerate(ledger)]
            arm_out = {
                "contract_version": arm_result.get("contract_version"),
                "structural_errors": [],
                "rows": rows,
            }
            arm_out.update(summarize_rows(rows, config))
        out["arms"][arm] = arm_out
    return out


def aggregate(runs: list[dict[str, Any]]) -> dict[str, Any]:
    per_arm: dict[str, Any] = {}
    for arm in ARMS:
        rows = [row for run in runs for row in run["arms"][arm]["rows"]]
        total = len(rows)
        counts = {status: sum(1 for row in rows if row["row_status"] == status) for status in ("pass", "review", "fail")}
        per_arm[arm] = {
            "row_count": total,
            "pass_rows": counts["pass"],
            "review_rows": counts["review"],
            "fail_rows": counts["fail"],
            "mean_row_score": round(sum(row["row_score"] for row in rows) / total, 2) if total else None,
            "review_row_ratio": round(counts["review"] / total, 3) if total else None,
            "fail_row_ratio": round(counts["fail"] / total, 3) if total else None,
        }
    all_rows = [row for run in runs for arm in ARMS for row in run["arms"][arm]["rows"]]
    total = len(all_rows)
    return {
        "runs": len(runs),
        "arms": per_arm,
        "overall": {
            "row_count": total,
            "mean_row_score": round(sum(row["row_score"] for row in all_rows) / total, 2) if total else None,
            "pass_rows": sum(1 for row in all_rows if row["row_status"] == "pass"),
            "review_rows": sum(1 for row in all_rows if row["row_status"] == "review"),
            "fail_rows": sum(1 for row in all_rows if row["row_status"] == "fail"),
        },
    }


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--pattern", default="eval/runs/*-task-*.json")
    parser.add_argument("--audit-config", default="eval/tasks/public-opinion-crisis/decision-gap-ledger-audit-v1.yaml")
    parser.add_argument("--output", default=None)
    args = parser.parse_args()
    config_path = REPO_ROOT / args.audit_config
    config = load_config(config_path)
    paths = [Path(p) for p in sorted(glob.glob(str(REPO_ROOT / args.pattern)))]
    runs = []
    for path in paths:
        raw = load_json(path)
        if not isinstance(raw.get("arms"), dict) or not raw.get("tid"):
            continue
        runs.append(audit_run(path, config))
    result = {
        "schema_version": "decision_gap_static_audit_v1",
        "generated_at": utc_now(),
        "audit_config": str(config_path),
        "status_meaning": ((config.get("static_screen") or {}).get("status_meaning") or {}),
        "runs": runs,
        "aggregate": aggregate(runs),
    }
    text = json.dumps(result, ensure_ascii=False, indent=2) + "\n"
    if args.output:
        out = REPO_ROOT / args.output
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(text, encoding="utf-8")
    print(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
