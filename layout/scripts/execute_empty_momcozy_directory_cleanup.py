#!/usr/bin/env python3
"""Execute authorized cleanup for empty legacy Momcozy directories."""

from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any


DEFAULT_CLEANUP_PLAN_PATH = Path(
    "docs/workflows/workflow-empty-momcozy-directory-cleanup-plan-data-stable.json"
)
RESULT_DATA_PATH = Path(
    "docs/workflows/workflow-empty-momcozy-directory-cleanup-result-data-stable.json"
)
RESULT_MARKDOWN_PATH = Path(
    "docs/workflows/workflow-empty-momcozy-directory-cleanup-result-stable.md"
)
RESULT_DATE = "2026-06-12"
EVIDENCE_GRADE = "L2-fixture-or-dry-run"


def utc_run_id() -> str:
    return datetime.now(timezone.utc).strftime(
        "%Y%m%dT%H%M%SZ_empty-momcozy-directory-cleanup"
    )


def load_json(root: Path, path: Path) -> dict[str, Any]:
    resolved_path = path if path.is_absolute() else root / path
    return json.loads(resolved_path.read_text(encoding="utf-8"))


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


def safe_cleanup_directory(path: str) -> bool:
    parts = Path(path).parts
    return (
        len(parts) == 4
        and parts[0] == "skills"
        and parts[2] == "tests"
        and parts[3] == "momcozy"
        and ".." not in parts
    )


def validate_plan(
    root: Path,
    plan: dict[str, Any],
    issues: list[dict[str, str]],
    *,
    authorized: bool,
) -> None:
    if not authorized:
        add_issue(
            issues,
            severity="error",
            code="EDC001",
            path="authorization",
            message="explicit --authorize-empty-momcozy-directory-deletion flag is required",
        )
    if plan.get("cleanup_readiness_status") != "ready_for_explicit_confirmation":
        add_issue(
            issues,
            severity="error",
            code="EDC002",
            path="cleanup_readiness_status",
            message="cleanup plan is not ready for explicit confirmation",
        )
    if plan.get("blocking_issue_count", 0) != 0:
        add_issue(
            issues,
            severity="error",
            code="EDC003",
            path="blocking_issue_count",
            message="cleanup plan has blocking issues",
        )
    if plan.get("evidence_grade") != EVIDENCE_GRADE:
        add_issue(
            issues,
            severity="error",
            code="EDC004",
            path="evidence_grade",
            message="cleanup must not promote evidence beyond L2",
        )

    summary = plan.get("directory_summary", {})
    if summary.get("non_empty_momcozy_directory_count") != 0:
        add_issue(
            issues,
            severity="error",
            code="EDC005",
            path="directory_summary.non_empty_momcozy_directory_count",
            message="non-empty Momcozy directories cannot be deleted by this executor",
        )
    if summary.get("archive_file_count") != summary.get(
        "recorded_execution_archive_file_count"
    ):
        add_issue(
            issues,
            severity="error",
            code="EDC006",
            path="directory_summary.archive_file_count",
            message="archive file count must match recorded execution result",
        )
    if summary.get("recorded_backup_count", 0) <= 0:
        add_issue(
            issues,
            severity="error",
            code="EDC007",
            path="directory_summary.recorded_backup_count",
            message="recorded file backup count is required before directory deletion",
        )

    for operation in plan.get("cleanup_scope", {}).get("operations", []):
        directory_path = str(operation.get("directory_path", ""))
        path = root / directory_path
        if operation.get("operation_type") != "remove_empty_directory":
            add_issue(
                issues,
                severity="error",
                code="EDC008",
                path=directory_path,
                message="unsupported cleanup operation type",
            )
            continue
        if not safe_cleanup_directory(directory_path):
            add_issue(
                issues,
                severity="error",
                code="EDC009",
                path=directory_path,
                message="cleanup path is outside skills/*/tests/momcozy",
            )
            continue
        if not path.exists():
            add_issue(
                issues,
                severity="error",
                code="EDC010",
                path=directory_path,
                message="cleanup directory does not exist",
            )
            continue
        if not path.is_dir():
            add_issue(
                issues,
                severity="error",
                code="EDC011",
                path=directory_path,
                message="cleanup path is not a directory",
            )
            continue
        if any(path.iterdir()):
            add_issue(
                issues,
                severity="error",
                code="EDC012",
                path=directory_path,
                message="cleanup directory is not empty",
            )


def write_empty_directory_backup_manifest(
    backup_root: Path,
    operations: list[dict[str, Any]],
) -> list[dict[str, str]]:
    manifest: list[dict[str, str]] = []
    backup_root.mkdir(parents=True, exist_ok=True)
    for operation in operations:
        directory_path = str(operation["directory_path"])
        backup_directory_path = backup_root / directory_path
        backup_directory_path.mkdir(parents=True, exist_ok=True)
        manifest.append(
            {
                "directory_path": directory_path,
                "backup_directory_path": backup_directory_path.as_posix(),
            }
        )

    manifest_path = backup_root / "empty-momcozy-directory-manifest.json"
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return manifest


def post_execution_state(root: Path) -> dict[str, int]:
    momcozy_dirs = sorted((root / "skills").glob("*/tests/momcozy"))
    momcozy_files = [
        path for directory in momcozy_dirs for path in directory.iterdir() if path.is_file()
    ]
    archive_files = [
        path
        for path in (root / "archive/experiments/legacy-momcozy").glob("*/*")
        if path.is_file()
    ]
    return {
        "momcozy_directory_count": len(momcozy_dirs),
        "momcozy_remaining_file_count": len(momcozy_files),
        "archive_file_count": len(archive_files),
    }


def execute_cleanup(
    root: Path,
    cleanup_plan_path: Path,
    *,
    authorized: bool,
    backup_base: Path | None = None,
    run_id: str | None = None,
) -> dict[str, Any]:
    plan = load_json(root, cleanup_plan_path)
    run_id = run_id or utc_run_id()
    backup_base = backup_base or Path.home() / ".Codex" / "file-history"
    backup_root = backup_base / run_id
    issues: list[dict[str, str]] = []
    validate_plan(root, plan, issues, authorized=authorized)
    blocking_issue_count = sum(1 for issue in issues if issue["severity"] == "error")

    operations = plan.get("cleanup_scope", {}).get("operations", [])
    result: dict[str, Any] = {
        "execution_result_date": RESULT_DATE,
        "run_id": run_id,
        "cleanup_plan_path": cleanup_plan_path.as_posix(),
        "evidence_grade": EVIDENCE_GRADE,
        "deletion_authorization_status": "explicit_user_authorized"
        if authorized
        else "not_authorized",
        "decision": "blocked_before_deletion"
        if blocking_issue_count
        else "executed_empty_directory_cleanup",
        "backup_root": backup_root.as_posix(),
        "planned_delete_count": len(operations),
        "deleted_directory_count": 0,
        "backup_manifest": [],
        "backup_manifest_count": 0,
        "blocking_issue_count": blocking_issue_count,
        "issues": issues,
        "post_execution_state": post_execution_state(root),
    }
    if blocking_issue_count:
        return result

    result["backup_manifest"] = write_empty_directory_backup_manifest(
        backup_root,
        operations,
    )
    result["backup_manifest_count"] = len(result["backup_manifest"])
    deleted_count = 0
    for operation in operations:
        directory_path = root / str(operation["directory_path"])
        directory_path.rmdir()
        deleted_count += 1

    result["deleted_directory_count"] = deleted_count
    result["post_execution_state"] = post_execution_state(root)
    return result


def render_markdown(result: dict[str, Any], *, include_frontmatter: bool) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: 空 Momcozy 目录清理执行结果\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: empty-momcozy-directory-cleanup-result\n"
            "status: stable\n"
            f"created: {RESULT_DATE}\n"
            f"updated: {RESULT_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    issue_rows = "\n".join(
        "| {severity} | `{code}` | `{path}` | {message} |".format(**issue)
        for issue in result["issues"][:30]
    )
    if not issue_rows:
        issue_rows = "| none | `none` | `none` | none |"

    state = result["post_execution_state"]
    return (
        frontmatter
        + "# 空 Momcozy 目录清理执行结果\n\n"
        + "## 1. 证据边界\n\n"
        + "本报告记录本地仓库内的授权空目录删除结果，不提升 skill 成功案例的证据等级。\n\n"
        + f"Evidence grade remains `{result['evidence_grade']}`。\n\n"
        + f"Deletion authorization: `{result['deletion_authorization_status']}`。\n\n"
        + "本次执行只删除空 `skills/*/tests/momcozy` 目录，不删除 archive 或 file-history 备份。\n\n"
        + "## 2. 执行汇总\n\n"
        + f"- Decision: `{result['decision']}`\n"
        + f"- Run ID: `{result['run_id']}`\n"
        + f"- Cleanup plan: `{result['cleanup_plan_path']}`\n"
        + f"- Backup root: `{result['backup_root']}`\n"
        + f"- Planned deletions: {result['planned_delete_count']}\n"
        + f"- Deleted directories: {result['deleted_directory_count']}\n"
        + f"- Backup manifest entries: {result['backup_manifest_count']}\n"
        + f"- Blocking issues: {result['blocking_issue_count']}\n\n"
        + "## 3. 执行后状态\n\n"
        + f"- Momcozy directories remaining: {state['momcozy_directory_count']}\n"
        + f"- Momcozy files remaining: {state['momcozy_remaining_file_count']}\n"
        + f"- Archive files retained: {state['archive_file_count']}\n\n"
        + "## 4. Issues\n\n"
        + "| Severity | Code | Path | Message |\n"
        + "|---|---|---|---|\n"
        + f"{issue_rows}\n"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--cleanup-plan", type=Path, default=DEFAULT_CLEANUP_PLAN_PATH)
    parser.add_argument("--authorize-empty-momcozy-directory-deletion", action="store_true")
    parser.add_argument("--run-id")
    parser.add_argument("--backup-base", type=Path)
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--write-reports", action="store_true")
    parser.add_argument("--result-data", type=Path, default=RESULT_DATA_PATH)
    parser.add_argument("--result-markdown", type=Path, default=RESULT_MARKDOWN_PATH)
    args = parser.parse_args()

    result = execute_cleanup(
        args.root,
        args.cleanup_plan,
        authorized=args.authorize_empty_momcozy_directory_deletion,
        backup_base=args.backup_base,
        run_id=args.run_id,
    )

    if args.write_reports:
        data_path = args.result_data if args.result_data.is_absolute() else args.root / args.result_data
        markdown_path = (
            args.result_markdown
            if args.result_markdown.is_absolute()
            else args.root / args.result_markdown
        )
        data_path.write_text(
            json.dumps(result, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        markdown_path.write_text(
            render_markdown(result, include_frontmatter=True),
            encoding="utf-8",
        )

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(render_markdown(result, include_frontmatter=False), end="")

    if result["blocking_issue_count"] > 0:
        sys.exit(1)


if __name__ == "__main__":
    main()
