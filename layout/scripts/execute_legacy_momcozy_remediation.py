#!/usr/bin/env python3
"""Execute authorized legacy Momcozy remediation with backups."""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any


DEFAULT_EXECUTION_PLAN_PATH = Path(
    "docs/workflows/workflow-legacy-momcozy-execution-plan-data-stable.json"
)
RESULT_DATA_PATH = Path(
    "docs/workflows/workflow-legacy-momcozy-execution-result-data-stable.json"
)
RESULT_MARKDOWN_PATH = Path(
    "docs/workflows/workflow-legacy-momcozy-execution-result-stable.md"
)
ARCHIVE_PREFIX = "archive/experiments/legacy-momcozy/"
CASE_EVIDENCE_GRADE = "L2-fixture-or-dry-run"
RESULT_DATE = "2026-06-12"
FRONTMATTER_ORDER = (
    "title",
    "doc_type",
    "module",
    "topic",
    "status",
    "created",
    "updated",
    "owner",
    "source",
)


def utc_run_id() -> str:
    return datetime.now(timezone.utc).strftime(
        "%Y%m%dT%H%M%SZ_legacy-momcozy-remediation"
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


def duplicate_values(values: list[str]) -> list[str]:
    seen: set[str] = set()
    duplicates: set[str] = set()
    for value in values:
        if value in seen:
            duplicates.add(value)
        seen.add(value)
    return sorted(duplicates)


def split_frontmatter(markdown: str) -> tuple[dict[str, str], str]:
    if not markdown.startswith("---\n"):
        return {}, markdown
    end = markdown.find("\n---\n", 4)
    if end == -1:
        return {}, markdown

    frontmatter: dict[str, str] = {}
    raw = markdown[4:end]
    for line in raw.splitlines():
        if ":" not in line:
            continue
        key, value = line.split(":", 1)
        frontmatter[key.strip()] = value.strip()
    return frontmatter, markdown[end + 5 :]


def render_frontmatter(frontmatter: dict[str, str]) -> str:
    ordered_keys = [key for key in FRONTMATTER_ORDER if key in frontmatter]
    ordered_keys.extend(key for key in frontmatter if key not in FRONTMATTER_ORDER)
    lines = ["---"]
    lines.extend(f"{key}: {frontmatter[key]}" for key in ordered_keys)
    lines.append("---")
    return "\n".join(lines) + "\n\n"


def path_is_safe_relative(path: str) -> bool:
    rel_path = Path(path)
    return not rel_path.is_absolute() and ".." not in rel_path.parts


def validate_execution_plan(
    plan: dict[str, Any],
    issues: list[dict[str, str]],
    *,
    authorized: bool,
) -> None:
    if not authorized:
        add_issue(
            issues,
            severity="error",
            code="RUN001",
            path="authorization",
            message="explicit --authorize-path-b-path-c flag is required",
        )
    if plan.get("execution_readiness_status") != "ready_for_explicit_confirmation":
        add_issue(
            issues,
            severity="error",
            code="RUN002",
            path="execution_readiness_status",
            message="execution plan is not ready for explicit confirmation",
        )
    if plan.get("blocking_issue_count", 0) != 0:
        add_issue(
            issues,
            severity="error",
            code="RUN003",
            path="blocking_issue_count",
            message="execution plan has blocking issues",
        )
    if plan.get("evidence_grade") != CASE_EVIDENCE_GRADE:
        add_issue(
            issues,
            severity="error",
            code="RUN004",
            path="evidence_grade",
            message="case evidence grade must remain L2 before remediation execution",
        )

    required_scope = set(plan.get("required_confirmation_scope", []))
    expected_scope = {
        "path_b_bulk_frontmatter_addition",
        "path_c_archive_migration",
    }
    if not expected_scope.issubset(required_scope):
        add_issue(
            issues,
            severity="error",
            code="RUN005",
            path="required_confirmation_scope",
            message="execution plan does not include the expected Path B and Path C scope",
        )


def validate_operations(
    root: Path,
    plan: dict[str, Any],
    issues: list[dict[str, str]],
) -> None:
    path_b_operations = plan.get("path_b_execution", {}).get("operations", [])
    path_c_operations = plan.get("path_c_execution", {}).get("operations", [])
    archive_targets = [
        str(operation.get("archive_path", "")) for operation in path_c_operations
    ]

    for duplicate in duplicate_values(archive_targets):
        add_issue(
            issues,
            severity="error",
            code="RUN006",
            path=duplicate,
            message="duplicate archive target in execution plan",
        )

    for operation in path_b_operations:
        source_rel = str(operation.get("source_path", ""))
        source_path = root / source_rel
        if not path_is_safe_relative(source_rel):
            add_issue(
                issues,
                severity="error",
                code="RUN007",
                path=source_rel,
                message="Path B source path must be repo-relative",
            )
            continue
        if not source_rel.endswith(".md"):
            add_issue(
                issues,
                severity="error",
                code="RUN008",
                path=source_rel,
                message="Path B can only add frontmatter to Markdown files",
            )
        if not source_path.exists():
            add_issue(
                issues,
                severity="error",
                code="RUN009",
                path=source_rel,
                message="Path B source file does not exist",
            )

    for operation in path_c_operations:
        source_rel = str(operation.get("source_path", ""))
        target_rel = str(operation.get("archive_path", ""))
        source_path = root / source_rel
        target_path = root / target_rel
        if not path_is_safe_relative(source_rel):
            add_issue(
                issues,
                severity="error",
                code="RUN010",
                path=source_rel,
                message="Path C source path must be repo-relative",
            )
            continue
        if not path_is_safe_relative(target_rel):
            add_issue(
                issues,
                severity="error",
                code="RUN011",
                path=target_rel,
                message="Path C archive path must be repo-relative",
            )
        if not target_rel.startswith(ARCHIVE_PREFIX):
            add_issue(
                issues,
                severity="error",
                code="RUN012",
                path=target_rel,
                message="Path C archive target is outside the legacy Momcozy archive prefix",
            )
        if not source_path.exists():
            add_issue(
                issues,
                severity="error",
                code="RUN013",
                path=source_rel,
                message="Path C source file does not exist",
            )
        if target_path.exists():
            add_issue(
                issues,
                severity="error",
                code="RUN014",
                path=target_rel,
                message="Path C archive target already exists",
            )


def unique_sources(plan: dict[str, Any]) -> list[str]:
    path_b_sources = [
        str(operation.get("source_path", ""))
        for operation in plan.get("path_b_execution", {}).get("operations", [])
    ]
    path_c_sources = [
        str(operation.get("source_path", ""))
        for operation in plan.get("path_c_execution", {}).get("operations", [])
    ]
    return sorted(set(path_b_sources + path_c_sources))


def backup_sources(
    root: Path,
    source_paths: list[str],
    backup_root: Path,
) -> list[dict[str, str]]:
    manifest: list[dict[str, str]] = []
    for source_rel in source_paths:
        source_path = root / source_rel
        backup_path = backup_root / source_rel
        backup_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source_path, backup_path)
        manifest.append(
            {
                "source_path": source_rel,
                "backup_path": backup_path.as_posix(),
            }
        )
    return manifest


def apply_path_b(root: Path, operations: list[dict[str, Any]]) -> dict[str, int]:
    updated_count = 0
    skipped_existing_frontmatter_count = 0
    for operation in operations:
        source_path = root / str(operation["source_path"])
        text = source_path.read_text(encoding="utf-8")
        frontmatter, _ = split_frontmatter(text)
        if frontmatter:
            skipped_existing_frontmatter_count += 1
            continue

        source_path.write_text(
            render_frontmatter(operation["frontmatter"]) + text,
            encoding="utf-8",
        )
        updated_count += 1

    return {
        "updated_count": updated_count,
        "skipped_existing_frontmatter_count": skipped_existing_frontmatter_count,
    }


def apply_path_c(root: Path, operations: list[dict[str, Any]]) -> dict[str, int]:
    moved_count = 0
    for operation in operations:
        source_path = root / str(operation["source_path"])
        target_path = root / str(operation["archive_path"])
        target_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(source_path), str(target_path))
        moved_count += 1

    return {"moved_count": moved_count}


def post_execution_state(root: Path) -> dict[str, int]:
    momcozy_dirs = sorted((root / "skills").glob("*/tests/momcozy"))
    legacy_files = [
        path
        for directory in momcozy_dirs
        for path in directory.iterdir()
        if path.is_file()
    ]
    empty_dirs = [
        directory
        for directory in momcozy_dirs
        if directory.is_dir() and not any(directory.iterdir())
    ]
    archive_files = sorted((root / ARCHIVE_PREFIX).glob("*/*"))
    return {
        "legacy_momcozy_dir_count": len(momcozy_dirs),
        "legacy_momcozy_remaining_file_count": len(legacy_files),
        "legacy_momcozy_empty_dir_count": len(empty_dirs),
        "archive_file_count": len([path for path in archive_files if path.is_file()]),
    }


def execute_remediation(
    root: Path,
    execution_plan_path: Path,
    *,
    authorized: bool,
    backup_base: Path | None = None,
    run_id: str | None = None,
) -> dict[str, Any]:
    run_id = run_id or utc_run_id()
    backup_base = backup_base or Path.home() / ".Codex" / "file-history"
    backup_root = backup_base / run_id
    plan = load_json(root, execution_plan_path)
    issues: list[dict[str, str]] = []

    validate_execution_plan(plan, issues, authorized=authorized)
    validate_operations(root, plan, issues)
    blocking_issue_count = sum(1 for issue in issues if issue["severity"] == "error")

    result: dict[str, Any] = {
        "execution_result_date": RESULT_DATE,
        "run_id": run_id,
        "execution_plan_path": execution_plan_path.as_posix(),
        "case_evidence_grade": CASE_EVIDENCE_GRADE,
        "mutation_authorization_status": "explicit_user_authorized"
        if authorized
        else "not_authorized",
        "decision": "blocked_before_mutation"
        if blocking_issue_count
        else "executed_path_b_then_path_c",
        "backup_root": backup_root.as_posix(),
        "blocking_issue_count": blocking_issue_count,
        "issues": issues,
        "backup_manifest": [],
        "backup_count": 0,
        "path_b_result": {
            "updated_count": 0,
            "skipped_existing_frontmatter_count": 0,
        },
        "path_c_result": {"moved_count": 0},
        "post_execution_state": post_execution_state(root),
    }

    if blocking_issue_count:
        return result

    source_paths = unique_sources(plan)
    result["backup_manifest"] = backup_sources(root, source_paths, backup_root)
    result["backup_count"] = len(result["backup_manifest"])
    result["path_b_result"] = apply_path_b(
        root,
        plan.get("path_b_execution", {}).get("operations", []),
    )
    result["path_c_result"] = apply_path_c(
        root,
        plan.get("path_c_execution", {}).get("operations", []),
    )
    result["post_execution_state"] = post_execution_state(root)
    return result


def render_markdown(result: dict[str, Any], *, include_frontmatter: bool) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: 旧 Momcozy 债务清偿执行结果\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: legacy-momcozy-remediation-execution-result\n"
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
        + "# 旧 Momcozy 债务清偿执行结果\n\n"
        + "## 1. 证据边界\n\n"
        + "本报告记录本地仓库内的授权归档迁移结果，不提升 skill 成功案例的证据等级。\n\n"
        + f"Skill case evidence grade remains `{result['case_evidence_grade']}`。\n\n"
        + f"Mutation authorization: `{result['mutation_authorization_status']}`。\n\n"
        + "禁止将本次结果表述为生产验证、客户证据或真实业务效果证明。\n\n"
        + "## 2. 执行汇总\n\n"
        + f"- Decision: `{result['decision']}`\n"
        + f"- Run ID: `{result['run_id']}`\n"
        + f"- Execution plan: `{result['execution_plan_path']}`\n"
        + f"- Backup root: `{result['backup_root']}`\n"
        + f"- Backup count: {result['backup_count']}\n"
        + f"- Path B frontmatter updates: {result['path_b_result']['updated_count']}\n"
        + f"- Path B skipped existing frontmatter: {result['path_b_result']['skipped_existing_frontmatter_count']}\n"
        + f"- Path C archive moves: {result['path_c_result']['moved_count']}\n"
        + f"- Blocking issues: {result['blocking_issue_count']}\n\n"
        + "## 3. 执行后状态\n\n"
        + f"- Legacy Momcozy dirs retained: {state['legacy_momcozy_dir_count']}\n"
        + f"- Legacy Momcozy remaining files: {state['legacy_momcozy_remaining_file_count']}\n"
        + f"- Legacy Momcozy empty dirs: {state['legacy_momcozy_empty_dir_count']}\n"
        + f"- Archive files under `{ARCHIVE_PREFIX}`: {state['archive_file_count']}\n\n"
        + "空 legacy 目录本轮保留；本次授权范围是补 frontmatter 和归档迁移，不包含删除空目录。\n\n"
        + "## 4. Issues\n\n"
        + "| Severity | Code | Path | Message |\n"
        + "|---|---|---|---|\n"
        + f"{issue_rows}\n"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--execution-plan", type=Path, default=DEFAULT_EXECUTION_PLAN_PATH)
    parser.add_argument("--authorize-path-b-path-c", action="store_true")
    parser.add_argument("--run-id")
    parser.add_argument("--backup-base", type=Path)
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--write-reports", action="store_true")
    parser.add_argument("--result-data", type=Path, default=RESULT_DATA_PATH)
    parser.add_argument("--result-markdown", type=Path, default=RESULT_MARKDOWN_PATH)
    args = parser.parse_args()

    result = execute_remediation(
        args.root,
        args.execution_plan,
        authorized=args.authorize_path_b_path_c,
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
