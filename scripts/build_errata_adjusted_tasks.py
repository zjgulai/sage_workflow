#!/usr/bin/env python3
"""Build reproducible errata-adjusted task definitions for task-level evaluation."""

from __future__ import annotations

import argparse
import copy
import json
import sys
from pathlib import Path
from typing import Any

import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_OVERLAY = "eval/tasks/public-opinion-crisis/errata-adjustments-v1.yaml"
DEFAULT_ERRATA = "eval/tasks/public-opinion-crisis/consistency-errata-v1.yaml"


def read_yaml(path: Path) -> dict[str, Any]:
    data = yaml.safe_load(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError(f"invalid yaml mapping: {path}")
    return data


def dump_yaml(data: dict[str, Any]) -> str:
    return yaml.safe_dump(data, allow_unicode=True, sort_keys=False, width=120)


def repo_path(value: str | Path) -> Path:
    path = Path(value)
    return path if path.is_absolute() else REPO_ROOT / path


def rel_path(path: Path) -> str:
    try:
        return str(path.relative_to(REPO_ROOT))
    except ValueError:
        return str(path)


def load_errata(path: Path) -> dict[str, dict[str, Any]]:
    data = read_yaml(path)
    return {str(item.get("errata_id")): item for item in data.get("items") or [] if item.get("errata_id")}


def validate_overlay(overlay: dict[str, Any], overlay_path: Path, errata_by_id: dict[str, dict[str, Any]]) -> list[str]:
    errors: list[str] = []
    generation = overlay.get("generation") or {}
    cohort_root = repo_path(str(generation.get("source_cohort") or ""))
    if not cohort_root.is_dir():
        errors.append(f"source_cohort_missing:{cohort_root}")
    tasks = overlay.get("tasks") or {}
    if not tasks:
        errors.append("tasks_empty")
    for tid, spec in tasks.items():
        tid = str(tid)
        source_path = cohort_root / f"{tid}.yaml"
        if not source_path.is_file():
            errors.append(f"{tid}:source_task_missing:{source_path}")
            continue
        source = read_yaml(source_path)
        criterion_ids = {str(item.get("id")) for item in (source.get("rubric") or {}).get("criteria") or []}
        override_ids = set((spec.get("rubric_overrides") or {}).keys())
        missing = sorted(override_ids - criterion_ids)
        for rubric_id in missing:
            errors.append(f"{tid}:override_target_missing:{rubric_id}")
        errata_ids = [str(item) for item in spec.get("errata_ids") or []]
        for errata_id in errata_ids:
            errata = errata_by_id.get(errata_id)
            if errata is None:
                errors.append(f"{tid}:errata_missing:{errata_id}")
                continue
            errata_tid = str(errata.get("tid"))
            affected_tids = {str(item) for item in errata.get("affected_tids") or []}
            if errata_tid not in {tid, "ALL_XLSX_FORMULA_TASKS"} and tid not in affected_tids:
                errors.append(f"{tid}:errata_tid_mismatch:{errata_id}:{errata_tid}")
        for rubric_id, override in (spec.get("rubric_overrides") or {}).items():
            for field in ("rationale", "pass_standard", "tolerance", "boundary", "failure_mode", "source"):
                if not (override or {}).get(field):
                    errors.append(f"{tid}:{rubric_id}:missing_{field}")
    return errors


def build_adjusted_task(source_path: Path, spec: dict[str, Any], overlay: dict[str, Any], overlay_path: Path, errata_by_id: dict[str, dict[str, Any]]) -> dict[str, Any]:
    source = read_yaml(source_path)
    task = copy.deepcopy(source)
    tid = str(task["tid"])
    generation = overlay.get("generation") or {}
    variant = str(generation.get("variant") or "errata_adjusted_v1")
    overrides = copy.deepcopy(spec.get("rubric_overrides") or {})
    rationales: dict[str, str] = {}
    for rubric_id, override in overrides.items():
        rationales[rubric_id] = str(override.pop("rationale", ""))

    criteria = (task.get("rubric") or {}).get("criteria") or []
    for criterion in criteria:
        rubric_id = str(criterion.get("id"))
        if rubric_id not in overrides:
            continue
        criterion.update(overrides[rubric_id])
        related_errata_ids = []
        for errata_id in [str(item) for item in spec.get("errata_ids") or []]:
            errata = errata_by_id.get(errata_id) or {}
            affected = {str(item) for item in errata.get("affected_criteria") or []}
            if rubric_id in affected:
                related_errata_ids.append(errata_id)
        criterion["errata_adjustment"] = {
            "variant": variant,
            "errata_ids": related_errata_ids or [str(item) for item in spec.get("errata_ids") or []],
            "rationale": rationales[rubric_id],
        }

    task["status"] = "errata_adjusted_ready"
    task["evaluation_variant"] = {
        "kind": "errata_adjusted_rubric",
        "variant": variant,
        "base_task_yaml": rel_path(source_path),
        "overlay": rel_path(overlay_path),
        "builder": str(generation.get("builder") or "scripts/build_errata_adjusted_tasks.py"),
        "errata_ids": [str(item) for item in spec.get("errata_ids") or []],
        "principle": "只修不可复算或与附件冲突的判据；不回填首轮成绩；不向 solver 泄露 rubric/golden。",
    }
    task.setdefault("rubric", {})["evaluation_variant"] = variant
    task["rubric"]["base_task_yaml"] = rel_path(source_path)
    return task


def render_outputs(overlay: dict[str, Any], overlay_path: Path, errata_by_id: dict[str, dict[str, Any]]) -> dict[str, str]:
    generation = overlay.get("generation") or {}
    cohort_root = repo_path(str(generation.get("source_cohort")))
    outputs: dict[str, str] = {}
    for tid, spec in (overlay.get("tasks") or {}).items():
        tid = str(tid)
        source_path = cohort_root / f"{tid}.yaml"
        task = build_adjusted_task(source_path, spec, overlay, overlay_path, errata_by_id)
        outputs[tid] = dump_yaml(task)
    return outputs


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--overlay", default=DEFAULT_OVERLAY)
    parser.add_argument("--errata", default=DEFAULT_ERRATA)
    parser.add_argument("--check", action="store_true", help="verify generated files are current without writing")
    args = parser.parse_args()

    overlay_path = repo_path(args.overlay)
    errata_path = repo_path(args.errata)
    overlay = read_yaml(overlay_path)
    errata_by_id = load_errata(errata_path)
    errors = validate_overlay(overlay, overlay_path, errata_by_id)
    if errors:
        print(json.dumps({"status": "invalid", "errors": errors}, ensure_ascii=False, indent=2))
        return 1

    generation = overlay.get("generation") or {}
    output_dir = repo_path(str(generation.get("output_dir")))
    outputs = render_outputs(overlay, overlay_path, errata_by_id)
    drift: list[str] = []
    written: list[str] = []
    for tid, text in outputs.items():
        path = output_dir / f"{tid}.yaml"
        if args.check:
            if not path.is_file() or path.read_text(encoding="utf-8") != text:
                drift.append(rel_path(path))
        else:
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(text, encoding="utf-8")
            written.append(rel_path(path))

    if args.check:
        status = "ok" if not drift else "drift"
        print(json.dumps({"status": status, "checked": sorted(outputs), "drift": drift}, ensure_ascii=False, indent=2))
        return 0 if not drift else 1
    print(json.dumps({"status": "written", "written": written, "task_count": len(written)}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"build_errata_adjusted_tasks: error: {exc}", file=sys.stderr)
        raise SystemExit(2)
