#!/usr/bin/env python3
"""Plan cleanup for empty legacy Momcozy directories without deleting them."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any


PLAN_DATE = "2026-06-12"
ARCHIVE_ROOT = Path("archive/experiments/legacy-momcozy")
DEFAULT_EXECUTION_RESULT_PATH = Path(
    "docs/workflows/workflow-legacy-momcozy-execution-result-data-stable.json"
)
PLAN_DATA_PATH = Path(
    "docs/workflows/workflow-empty-momcozy-directory-cleanup-plan-data-stable.json"
)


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


def load_json(root: Path, path: Path, issues: list[dict[str, str]]) -> dict[str, Any]:
    resolved_path = path if path.is_absolute() else root / path
    if not resolved_path.exists():
        add_issue(
            issues,
            severity="error",
            code="EMC001",
            path=path.as_posix(),
            message="execution result data is required before planning empty directory cleanup",
        )
        return {}
    return json.loads(resolved_path.read_text(encoding="utf-8"))


def list_momcozy_dirs(root: Path) -> list[Path]:
    return sorted((root / "skills").glob("*/tests/momcozy"))


def relative(path: Path, root: Path) -> str:
    return path.relative_to(root).as_posix()


def inspect_directories(root: Path) -> tuple[list[Path], list[Path], dict[str, list[str]]]:
    dirs = list_momcozy_dirs(root)
    empty_dirs: list[Path] = []
    non_empty_files: dict[str, list[str]] = {}
    for directory in dirs:
        children = sorted(directory.iterdir())
        file_children = [child for child in children if child.is_file()]
        dir_children = [child for child in children if child.is_dir()]
        if not children:
            empty_dirs.append(directory)
            continue
        non_empty_files[relative(directory, root)] = [
            relative(child, root) for child in file_children + dir_children
        ]
    return dirs, empty_dirs, non_empty_files


def validate_execution_result(
    execution_result: dict[str, Any],
    issues: list[dict[str, str]],
) -> None:
    if not execution_result:
        return

    if execution_result.get("decision") != "executed_path_b_then_path_c":
        add_issue(
            issues,
            severity="error",
            code="EMC002",
            path="execution_result.decision",
            message="Path B/C execution must be complete before empty directory cleanup",
        )
    if execution_result.get("case_evidence_grade") != "L2-fixture-or-dry-run":
        add_issue(
            issues,
            severity="error",
            code="EMC003",
            path="execution_result.case_evidence_grade",
            message="cleanup plan must not promote case evidence beyond L2",
        )
    if execution_result.get("backup_count", 0) <= 0:
        add_issue(
            issues,
            severity="error",
            code="EMC004",
            path="execution_result.backup_count",
            message="legacy files must be backed up before considering empty directory cleanup",
        )

    post_state = execution_result.get("post_execution_state", {})
    if post_state.get("legacy_momcozy_remaining_file_count") != 0:
        add_issue(
            issues,
            severity="error",
            code="EMC005",
            path="execution_result.post_execution_state.legacy_momcozy_remaining_file_count",
            message="legacy Momcozy directories still contain files",
        )
    if post_state.get("archive_file_count", 0) <= 0:
        add_issue(
            issues,
            severity="error",
            code="EMC006",
            path="execution_result.post_execution_state.archive_file_count",
            message="archive files must exist before cleanup can be considered",
        )


def build_cleanup_entries(root: Path, empty_dirs: list[Path]) -> list[dict[str, str]]:
    entries: list[dict[str, str]] = []
    for index, directory in enumerate(empty_dirs, start=1):
        skill = directory.parents[1].name
        entries.append(
            {
                "operation_id": f"empty-momcozy-dir-{index:04d}",
                "operation_type": "remove_empty_directory",
                "skill": skill,
                "directory_path": relative(directory, root),
                "execution_status": "planned_not_executed",
            }
        )
    return entries


def build_plan(root: Path, execution_result_path: Path) -> dict[str, Any]:
    issues: list[dict[str, str]] = []
    execution_result = load_json(root, execution_result_path, issues)
    validate_execution_result(execution_result, issues)
    all_dirs, empty_dirs, non_empty_files = inspect_directories(root)

    for directory, children in non_empty_files.items():
        add_issue(
            issues,
            severity="error",
            code="EMC007",
            path=directory,
            message=f"directory is not empty: {len(children)} child entries",
        )

    archive_files = sorted(path for path in (root / ARCHIVE_ROOT).glob("*/*") if path.is_file())
    execution_archive_count = (
        execution_result.get("post_execution_state", {}).get("archive_file_count", 0)
        if execution_result
        else 0
    )
    if execution_archive_count and len(archive_files) != execution_archive_count:
        add_issue(
            issues,
            severity="error",
            code="EMC008",
            path=ARCHIVE_ROOT.as_posix(),
            message="current archive file count differs from recorded execution result",
        )

    blocking_issue_count = sum(1 for issue in issues if issue["severity"] == "error")
    warning_count = sum(1 for issue in issues if issue["severity"] == "warning")
    cleanup_entries = build_cleanup_entries(root, empty_dirs)
    readiness = "ready_for_explicit_confirmation"
    if blocking_issue_count:
        readiness = "blocked_until_cleanup_plan_issues_fixed"
    elif not cleanup_entries:
        readiness = "no_empty_directories_to_clean"

    return {
        "plan_date": PLAN_DATE,
        "mutation_mode": "plan-only",
        "evidence_grade": "L2-fixture-or-dry-run",
        "deletion_authorized": False,
        "confirmation_required_before_deletion": True,
        "execution_result_path": execution_result_path.as_posix(),
        "machine_readable_plan_path": PLAN_DATA_PATH.as_posix(),
        "cleanup_readiness_status": readiness,
        "directory_summary": {
            "momcozy_directory_count": len(all_dirs),
            "empty_momcozy_directory_count": len(empty_dirs),
            "non_empty_momcozy_directory_count": len(non_empty_files),
            "archive_file_count": len(archive_files),
            "recorded_execution_archive_file_count": execution_archive_count,
            "recorded_backup_count": execution_result.get("backup_count", 0)
            if execution_result
            else 0,
        },
        "cleanup_scope": {
            "operation_count": len(cleanup_entries),
            "operations": cleanup_entries,
        },
        "forbidden_without_confirmation": [
            "remove_empty_tests_momcozy_directories",
            "delete_archive_experiments_legacy_momcozy",
            "delete_file_history_backups",
        ],
        "blocking_issue_count": blocking_issue_count,
        "warning_count": warning_count,
        "issues": issues,
    }


def render_markdown(plan: dict[str, Any], *, include_frontmatter: bool) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: 空 Momcozy 目录清理预案\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: empty-momcozy-directory-cleanup-plan\n"
            "status: stable\n"
            f"created: {PLAN_DATE}\n"
            f"updated: {PLAN_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    summary = plan["directory_summary"]
    samples = "\n".join(
        "- `{directory_path}`".format(**operation)
        for operation in plan["cleanup_scope"]["operations"][:20]
    )
    if not samples:
        samples = "- none"

    issue_rows = "\n".join(
        "| {severity} | `{code}` | `{path}` | {message} |".format(**issue)
        for issue in plan["issues"][:30]
    )
    if not issue_rows:
        issue_rows = "| none | `none` | `none` | none |"

    return (
        frontmatter
        + "# 空 Momcozy 目录清理预案\n\n"
        + "## 1. 证据边界\n\n"
        + "本预案只读取本地仓库、执行结果 JSON 和文件系统状态，不删除目录。\n\n"
        + f"证据等级：`{plan['evidence_grade']}`。\n\n"
        + f"Deletion authorized: `{plan['deletion_authorized']}`。本文件只表示可进入显式确认，不表示允许删除。\n\n"
        + "禁止将本地空目录清理表述为生产验证、客户证据或真实业务效果证明。\n\n"
        + "## 2. 汇总\n\n"
        + f"- Cleanup readiness: `{plan['cleanup_readiness_status']}`\n"
        + f"- Momcozy directories: {summary['momcozy_directory_count']}\n"
        + f"- Empty Momcozy directories: {summary['empty_momcozy_directory_count']}\n"
        + f"- Non-empty Momcozy directories: {summary['non_empty_momcozy_directory_count']}\n"
        + f"- Archive files: {summary['archive_file_count']}\n"
        + f"- Recorded archive files: {summary['recorded_execution_archive_file_count']}\n"
        + f"- Recorded backup files: {summary['recorded_backup_count']}\n"
        + f"- Planned cleanup operations: {plan['cleanup_scope']['operation_count']}\n"
        + f"- Blocking issues: {plan['blocking_issue_count']}\n"
        + f"- Warnings: {plan['warning_count']}\n\n"
        + "## 3. 清理样例\n\n"
        + f"{samples}\n\n"
        + "## 4. Issues\n\n"
        + "| Severity | Code | Path | Message |\n"
        + "|---|---|---|---|\n"
        + f"{issue_rows}\n\n"
        + "## 5. 结论\n\n"
        + "当前只允许审阅空目录清理预案。删除 69 个空 `tests/momcozy` 目录必须获得单独明确授权；archive 和 file-history 备份不得删除。\n"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument(
        "--execution-result",
        type=Path,
        default=DEFAULT_EXECUTION_RESULT_PATH,
    )
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    plan = build_plan(args.root, args.execution_result)
    if args.json:
        output = json.dumps(plan, ensure_ascii=False, indent=2) + "\n"
    else:
        output = render_markdown(plan, include_frontmatter=args.frontmatter)

    if args.output:
        args.output.write_text(output, encoding="utf-8")
    else:
        print(output, end="")

    if args.strict and plan["blocking_issue_count"] > 0:
        sys.exit(1)


if __name__ == "__main__":
    main()
