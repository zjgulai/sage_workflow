#!/usr/bin/env python3
"""Plan legacy Momcozy execution backups without mutating files."""

import argparse
import json
from collections import Counter
from pathlib import Path
from typing import Any


EXECUTION_PLAN_DATE = "2026-06-12"
DEFAULT_PLAN_PATH = Path(
    "docs/workflows/workflow-legacy-momcozy-remediation-plan-data-stable.json"
)
DEFAULT_PREFLIGHT_PATH = Path(
    "docs/workflows/workflow-legacy-momcozy-remediation-preflight-data-stable.json"
)
EXECUTION_PLAN_DATA_PATH = Path(
    "docs/workflows/workflow-legacy-momcozy-execution-plan-data-stable.json"
)
SAFE_BACKUP_ROOT_TEMPLATE = "~/.Codex/file-history/{run_id}"


def load_json(root: Path, path: Path) -> dict[str, Any]:
    resolved_path = path if path.is_absolute() else root / path
    return json.loads(resolved_path.read_text(encoding="utf-8"))


def flat_backup_name(source_path: str) -> str:
    return "{run_id}_" + Path(source_path).name


def safe_backup_path(source_path: str) -> str:
    return f"{SAFE_BACKUP_ROOT_TEMPLATE}/{source_path}"


def collision_summary(source_paths: list[str]) -> dict[str, Any]:
    basename_counts = Counter(Path(path).name for path in source_paths)
    collision_groups = {
        name: count for name, count in sorted(basename_counts.items()) if count > 1
    }
    colliding_entry_count = sum(collision_groups.values())
    duplicate_entry_count = sum(count - 1 for count in collision_groups.values())
    return {
        "flat_backup_collision_group_count": len(collision_groups),
        "flat_backup_colliding_entry_count": colliding_entry_count,
        "flat_backup_duplicate_entry_count": duplicate_entry_count,
        "flat_backup_collision_groups": collision_groups,
    }


def add_issue(
    issues: list[dict[str, str]],
    *,
    severity: str,
    code: str,
    path: str,
    message: str,
) -> None:
    issues.append(
        {
            "severity": severity,
            "code": code,
            "path": path,
            "message": message,
        }
    )


def validate_inputs(
    plan: dict[str, Any],
    preflight: dict[str, Any],
    issues: list[dict[str, str]],
) -> None:
    if plan.get("mutation_mode") != "plan-only":
        add_issue(
            issues,
            severity="error",
            code="EXE001",
            path="plan.mutation_mode",
            message="plan must remain plan-only before execution is explicitly confirmed",
        )
    if plan.get("confirmation_required_before_mutation") is not True:
        add_issue(
            issues,
            severity="error",
            code="EXE002",
            path="plan.confirmation_required_before_mutation",
            message="plan must require explicit confirmation before mutation",
        )
    if preflight.get("preflight_status") != "pass":
        add_issue(
            issues,
            severity="error",
            code="EXE003",
            path="preflight.preflight_status",
            message="preflight must pass before execution planning can proceed",
        )
    if preflight.get("mutation_authorized") is not False:
        add_issue(
            issues,
            severity="error",
            code="EXE004",
            path="preflight.mutation_authorized",
            message="preflight must not authorize mutation",
        )
    if preflight.get("blocking_issue_count", 0) != 0:
        add_issue(
            issues,
            severity="error",
            code="EXE005",
            path="preflight.blocking_issue_count",
            message="preflight blocking issues must be zero",
        )

    plan_path_b_count = plan.get("path_b", {}).get("entry_count")
    preflight_path_b_count = preflight.get("path_b_preflight", {}).get("entry_count")
    if plan_path_b_count != preflight_path_b_count:
        add_issue(
            issues,
            severity="error",
            code="EXE006",
            path="path_b.entry_count",
            message="plan and preflight Path B entry counts differ",
        )

    plan_path_c_count = plan.get("path_c", {}).get("entry_count")
    preflight_path_c_count = preflight.get("path_c_preflight", {}).get("entry_count")
    if plan_path_c_count != preflight_path_c_count:
        add_issue(
            issues,
            severity="error",
            code="EXE007",
            path="path_c.entry_count",
            message="plan and preflight Path C entry counts differ",
        )


def build_path_b_operations(plan: dict[str, Any]) -> list[dict[str, Any]]:
    operations: list[dict[str, Any]] = []
    for index, entry in enumerate(plan.get("path_b", {}).get("entries", []), start=1):
        source_path = entry["path"]
        operations.append(
            {
                "operation_id": f"path-b-{index:04d}",
                "operation_type": "add_frontmatter",
                "source_path": source_path,
                "backup_required": True,
                "flat_backup_name_template": flat_backup_name(source_path),
                "safe_backup_path_template": safe_backup_path(source_path),
                "frontmatter": entry["frontmatter"],
                "execution_status": "planned_not_executed",
            }
        )
    return operations


def build_path_c_operations(plan: dict[str, Any]) -> list[dict[str, Any]]:
    operations: list[dict[str, Any]] = []
    for index, entry in enumerate(plan.get("path_c", {}).get("entries", []), start=1):
        source_path = entry["source_path"]
        operations.append(
            {
                "operation_id": f"path-c-{index:04d}",
                "operation_type": "archive_move",
                "source_path": source_path,
                "archive_path": entry["archive_path"],
                "file_kind": entry["file_kind"],
                "backup_required": True,
                "flat_backup_name_template": flat_backup_name(source_path),
                "safe_backup_path_template": safe_backup_path(source_path),
                "execution_status": "planned_not_executed",
            }
        )
    return operations


def build_execution_plan(
    root: Path,
    plan_path: Path,
    preflight_path: Path,
) -> dict[str, Any]:
    plan = load_json(root, plan_path)
    preflight = load_json(root, preflight_path)
    issues: list[dict[str, str]] = []
    validate_inputs(plan, preflight, issues)

    path_b_operations = build_path_b_operations(plan)
    path_c_operations = build_path_c_operations(plan)
    path_b_sources = [operation["source_path"] for operation in path_b_operations]
    path_c_sources = [operation["source_path"] for operation in path_c_operations]
    all_sources = sorted(set(path_b_sources + path_c_sources))

    all_backup_summary = collision_summary(all_sources)
    if all_backup_summary["flat_backup_collision_group_count"] > 0:
        add_issue(
            issues,
            severity="warning",
            code="EXE101",
            path="backup.flat_backup_name_template",
            message="flat timestamp_original_filename backups collide; use safe per-run relative-path backups",
        )

    blocking_issue_count = sum(1 for issue in issues if issue["severity"] == "error")
    warning_count = sum(1 for issue in issues if issue["severity"] == "warning")

    return {
        "execution_plan_date": EXECUTION_PLAN_DATE,
        "mutation_mode": "execution-plan-only",
        "evidence_grade": "L2-fixture-or-dry-run",
        "mutation_authorized": False,
        "confirmation_required_before_mutation": True,
        "plan_data_path": plan_path.as_posix(),
        "preflight_data_path": preflight_path.as_posix(),
        "machine_readable_execution_plan_path": EXECUTION_PLAN_DATA_PATH.as_posix(),
        "execution_readiness_status": "ready_for_explicit_confirmation"
        if blocking_issue_count == 0
        else "blocked_until_execution_plan_issues_fixed",
        "required_confirmation_scope": [
            "path_b_bulk_frontmatter_addition",
            "path_c_archive_migration",
        ],
        "forbidden_without_confirmation": [
            "bulk_frontmatter_addition",
            "archive_migration",
            "delete_legacy_momcozy",
        ],
        "backup_strategy": {
            "backup_required_before_mutation": True,
            "safe_backup_root_template": SAFE_BACKUP_ROOT_TEMPLATE,
            "safe_backup_path_strategy": "preserve_repo_relative_path_under_run_id",
            "flat_backup_name_template_status": "unsafe_for_bulk_duplicate_basenames",
            "unique_source_file_count": len(all_sources),
            **all_backup_summary,
        },
        "path_b_execution": {
            "operation_count": len(path_b_operations),
            "backup_source_count": len(path_b_sources),
            **collision_summary(path_b_sources),
            "operations": path_b_operations,
        },
        "path_c_execution": {
            "operation_count": len(path_c_operations),
            "backup_source_count": len(path_c_sources),
            **collision_summary(path_c_sources),
            "operations": path_c_operations,
        },
        "blocking_issue_count": blocking_issue_count,
        "warning_count": warning_count,
        "issues": issues,
    }


def render_markdown(execution_plan: dict[str, Any], *, include_frontmatter: bool) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: 旧 Momcozy 债务清偿备份与执行清单\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: legacy-momcozy-execution-plan\n"
            "status: stable\n"
            f"created: {EXECUTION_PLAN_DATE}\n"
            f"updated: {EXECUTION_PLAN_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    issue_rows = "\n".join(
        "| {severity} | `{code}` | `{path}` | {message} |".format(**issue)
        for issue in execution_plan["issues"][:30]
    )
    if not issue_rows:
        issue_rows = "| none | `none` | `none` | none |"

    path_b_samples = "\n".join(
        "- `{source_path}` -> `{safe_backup_path_template}`".format(**operation)
        for operation in execution_plan["path_b_execution"]["operations"][:8]
    )
    if not path_b_samples:
        path_b_samples = "- none"

    path_c_samples = "\n".join(
        "- `{source_path}` -> `{archive_path}`; backup `{safe_backup_path_template}`".format(
            **operation
        )
        for operation in execution_plan["path_c_execution"]["operations"][:8]
    )
    if not path_c_samples:
        path_c_samples = "- none"

    return (
        frontmatter
        + "# 旧 Momcozy 债务清偿备份与执行清单\n\n"
        + "## 1. 证据边界\n\n"
        + "本清单由 `layout/scripts/plan_legacy_momcozy_execution.py` 读取本地 plan/preflight JSON 生成。\n\n"
        + f"证据等级：`{execution_plan['evidence_grade']}`。\n\n"
        + f"Mutation authorized: `{execution_plan['mutation_authorized']}`。本清单只用于执行前审阅，不执行批量修改。\n\n"
        + "## 2. 汇总\n\n"
        + f"- Execution readiness: `{execution_plan['execution_readiness_status']}`\n"
        + f"- Blocking issues: {execution_plan['blocking_issue_count']}\n"
        + f"- Warnings: {execution_plan['warning_count']}\n"
        + f"- Path B operations: {execution_plan['path_b_execution']['operation_count']}\n"
        + f"- Path C operations: {execution_plan['path_c_execution']['operation_count']}\n"
        + f"- Unique backup sources: {execution_plan['backup_strategy']['unique_source_file_count']}\n"
        + f"- Machine-readable execution plan: `{execution_plan['machine_readable_execution_plan_path']}`\n\n"
        + "## 3. 备份策略\n\n"
        + f"- Backup required before mutation: {execution_plan['backup_strategy']['backup_required_before_mutation']}\n"
        + f"- Safe backup root template: `{execution_plan['backup_strategy']['safe_backup_root_template']}`\n"
        + f"- Safe backup path strategy: `{execution_plan['backup_strategy']['safe_backup_path_strategy']}`\n"
        + f"- Flat backup template status: `{execution_plan['backup_strategy']['flat_backup_name_template_status']}`\n"
        + f"- Flat backup collision groups: {execution_plan['backup_strategy']['flat_backup_collision_group_count']}\n"
        + f"- Flat backup colliding entries: {execution_plan['backup_strategy']['flat_backup_colliding_entry_count']}\n\n"
        + "## 4. Path B 样例\n\n"
        + f"{path_b_samples}\n\n"
        + "## 5. Path C 样例\n\n"
        + f"{path_c_samples}\n\n"
        + "## 6. Issues\n\n"
        + "| Severity | Code | Path | Message |\n"
        + "|---|---|---|---|\n"
        + f"{issue_rows}\n\n"
        + "## 7. 结论\n\n"
        + "当前只允许审阅执行清单、准备备份和等待显式确认。Path B / Path C 批量执行仍未授权；直接删除旧证据仍禁止。\n"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--plan", type=Path, default=DEFAULT_PLAN_PATH)
    parser.add_argument("--preflight", type=Path, default=DEFAULT_PREFLIGHT_PATH)
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    execution_plan = build_execution_plan(args.root, args.plan, args.preflight)
    if args.json:
        output = json.dumps(execution_plan, ensure_ascii=False, indent=2) + "\n"
    else:
        output = render_markdown(execution_plan, include_frontmatter=args.frontmatter)

    if args.output:
        args.output.write_text(output, encoding="utf-8")
    else:
        print(output, end="")

    if args.strict and execution_plan["blocking_issue_count"] > 0:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
