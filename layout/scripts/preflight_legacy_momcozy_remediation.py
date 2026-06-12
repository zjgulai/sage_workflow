#!/usr/bin/env python3
"""Preflight legacy Momcozy remediation plans without mutating files."""

import argparse
import json
import sys
from pathlib import Path
from typing import Any


PREFLIGHT_DATE = "2026-06-12"
DEFAULT_PLAN_PATH = Path(
    "docs/workflows/workflow-legacy-momcozy-remediation-plan-data-stable.json"
)
EXPECTED_ARCHIVE_PREFIX = "archive/experiments/legacy-momcozy/"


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


def has_frontmatter(path: Path) -> bool:
    frontmatter, _ = split_frontmatter(path.read_text(encoding="utf-8"))
    return bool(frontmatter)


def duplicate_values(values: list[str]) -> list[str]:
    seen: set[str] = set()
    duplicates: set[str] = set()
    for value in values:
        if value in seen:
            duplicates.add(value)
        seen.add(value)
    return sorted(duplicates)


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


def validate_plan_header(plan: dict[str, Any], issues: list[dict[str, str]]) -> None:
    if plan.get("mutation_mode") != "plan-only":
        add_issue(
            issues,
            severity="error",
            code="PRE001",
            path="plan.mutation_mode",
            message="plan mutation_mode must remain plan-only before explicit execution",
        )
    if plan.get("confirmation_required_before_mutation") is not True:
        add_issue(
            issues,
            severity="error",
            code="PRE002",
            path="plan.confirmation_required_before_mutation",
            message="plan must require explicit confirmation before mutation",
        )
    if plan.get("evidence_grade") != "L2-fixture-or-dry-run":
        add_issue(
            issues,
            severity="error",
            code="PRE003",
            path="plan.evidence_grade",
            message="plan evidence grade must not be promoted beyond L2",
        )

    integrity = plan.get("plan_integrity", {})
    if integrity.get("status") != "pass":
        add_issue(
            issues,
            severity="error",
            code="PRE004",
            path="plan.plan_integrity",
            message="plan integrity status must be pass",
        )


def validate_entry_counts(plan: dict[str, Any], issues: list[dict[str, str]]) -> None:
    path_b = plan.get("path_b", {})
    path_c = plan.get("path_c", {})
    path_b_entries = path_b.get("entries", [])
    path_c_entries = path_c.get("entries", [])

    if path_b.get("entry_count") != len(path_b_entries):
        add_issue(
            issues,
            severity="error",
            code="PRE005",
            path="plan.path_b.entry_count",
            message="path_b entry_count does not match entries length",
        )
    if path_c.get("entry_count") != len(path_c_entries):
        add_issue(
            issues,
            severity="error",
            code="PRE006",
            path="plan.path_c.entry_count",
            message="path_c entry_count does not match entries length",
        )

    frontmatter_paths = [str(entry.get("path", "")) for entry in path_b_entries]
    archive_sources = [str(entry.get("source_path", "")) for entry in path_c_entries]
    archive_targets = [str(entry.get("archive_path", "")) for entry in path_c_entries]

    for duplicate in duplicate_values(frontmatter_paths):
        add_issue(
            issues,
            severity="error",
            code="PRE007",
            path=duplicate,
            message="duplicate path_b frontmatter target",
        )
    for duplicate in duplicate_values(archive_sources):
        add_issue(
            issues,
            severity="error",
            code="PRE008",
            path=duplicate,
            message="duplicate path_c source path",
        )
    for duplicate in duplicate_values(archive_targets):
        add_issue(
            issues,
            severity="error",
            code="PRE009",
            path=duplicate,
            message="duplicate path_c archive target",
        )


def inspect_path_b(
    root: Path,
    entries: list[dict[str, Any]],
    issues: list[dict[str, str]],
) -> dict[str, int]:
    existing_count = 0
    ready_count = 0
    already_frontmatter_count = 0

    for entry in entries:
        rel_path = str(entry.get("path", ""))
        action = str(entry.get("action", ""))
        path = root / rel_path

        if not path.exists():
            add_issue(
                issues,
                severity="error",
                code="PRE010",
                path=rel_path,
                message="path_b markdown source does not exist",
            )
            continue

        existing_count += 1
        has_yaml = has_frontmatter(path)
        if has_yaml:
            already_frontmatter_count += 1

        if action == "add_frontmatter" and has_yaml:
            add_issue(
                issues,
                severity="error",
                code="PRE011",
                path=rel_path,
                message="path_b expected missing frontmatter but file already has frontmatter",
            )
            continue
        if action == "review_existing_frontmatter" and not has_yaml:
            add_issue(
                issues,
                severity="error",
                code="PRE012",
                path=rel_path,
                message="path_b expected existing frontmatter but file has none",
            )
            continue

        ready_count += 1

    return {
        "entry_count": len(entries),
        "existing_source_count": existing_count,
        "ready_entry_count": ready_count,
        "already_frontmatter_count": already_frontmatter_count,
    }


def inspect_path_c(
    root: Path,
    entries: list[dict[str, Any]],
    issues: list[dict[str, str]],
) -> dict[str, int]:
    existing_source_count = 0
    available_target_count = 0
    existing_target_count = 0

    for entry in entries:
        source_rel = str(entry.get("source_path", ""))
        target_rel = str(entry.get("archive_path", ""))
        source_path = root / source_rel
        target_path = root / target_rel

        if not source_path.exists():
            add_issue(
                issues,
                severity="error",
                code="PRE013",
                path=source_rel,
                message="path_c source file does not exist",
            )
        else:
            existing_source_count += 1

        if not target_rel.startswith(EXPECTED_ARCHIVE_PREFIX):
            add_issue(
                issues,
                severity="error",
                code="PRE014",
                path=target_rel,
                message="path_c archive target is outside expected archive prefix",
            )

        if target_path.exists():
            existing_target_count += 1
            add_issue(
                issues,
                severity="error",
                code="PRE015",
                path=target_rel,
                message="path_c archive target already exists",
            )
        else:
            available_target_count += 1

    return {
        "entry_count": len(entries),
        "existing_source_count": existing_source_count,
        "available_target_count": available_target_count,
        "existing_target_count": existing_target_count,
    }


def build_preflight(root: Path, plan_path: Path) -> dict[str, Any]:
    resolved_plan_path = plan_path if plan_path.is_absolute() else root / plan_path
    issues: list[dict[str, str]] = []

    if not resolved_plan_path.exists():
        add_issue(
            issues,
            severity="error",
            code="PRE000",
            path=resolved_plan_path.as_posix(),
            message="preflight plan data file does not exist",
        )
        return finalize_preflight(plan_path, {}, issues, {}, {})

    plan = json.loads(resolved_plan_path.read_text(encoding="utf-8"))
    validate_plan_header(plan, issues)
    validate_entry_counts(plan, issues)

    path_b_entries = plan.get("path_b", {}).get("entries", [])
    path_c_entries = plan.get("path_c", {}).get("entries", [])
    path_b_summary = inspect_path_b(root, path_b_entries, issues)
    path_c_summary = inspect_path_c(root, path_c_entries, issues)

    return finalize_preflight(plan_path, plan, issues, path_b_summary, path_c_summary)


def finalize_preflight(
    plan_path: Path,
    plan: dict[str, Any],
    issues: list[dict[str, str]],
    path_b_summary: dict[str, int],
    path_c_summary: dict[str, int],
) -> dict[str, Any]:
    blocking_issue_count = sum(1 for issue in issues if issue["severity"] == "error")
    warning_count = sum(1 for issue in issues if issue["severity"] == "warning")

    return {
        "preflight_date": PREFLIGHT_DATE,
        "plan_data_path": plan_path.as_posix(),
        "evidence_grade": "L2-fixture-or-dry-run",
        "preflight_status": "pass" if blocking_issue_count == 0 else "fail",
        "mutation_authorized": False,
        "confirmation_required_before_mutation": True,
        "decision": "ready_for_explicit_confirmation"
        if blocking_issue_count == 0
        else "blocked_until_preflight_issues_fixed",
        "forbidden_without_confirmation": [
            "bulk_frontmatter_addition",
            "archive_migration",
            "delete_legacy_momcozy",
        ],
        "plan_summary": {
            "mutation_mode": plan.get("mutation_mode"),
            "total_legacy_skills": plan.get("total_legacy_skills", 0),
            "frontmatter_addition_count": plan.get("frontmatter_addition_count", 0),
            "archive_file_count": plan.get("archive_file_count", 0),
            "plan_integrity_status": plan.get("plan_integrity", {}).get("status"),
        },
        "path_b_preflight": path_b_summary,
        "path_c_preflight": path_c_summary,
        "blocking_issue_count": blocking_issue_count,
        "warning_count": warning_count,
        "issues": issues,
    }


def render_markdown(preflight: dict[str, Any], *, include_frontmatter: bool) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: 旧 Momcozy 债务清偿执行前门禁报告\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: legacy-momcozy-remediation-preflight\n"
            "status: stable\n"
            f"created: {PREFLIGHT_DATE}\n"
            f"updated: {PREFLIGHT_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    issue_rows = "\n".join(
        "| {severity} | `{code}` | `{path}` | {message} |".format(**issue)
        for issue in preflight["issues"][:30]
    )
    if not issue_rows:
        issue_rows = "| none | `none` | `none` | none |"

    return (
        frontmatter
        + "# 旧 Momcozy 债务清偿执行前门禁报告\n\n"
        + "## 1. 证据边界\n\n"
        + "本报告由 `layout/scripts/preflight_legacy_momcozy_remediation.py` 读取本地 JSON 预案和文件系统生成。\n\n"
        + f"证据等级：`{preflight['evidence_grade']}`。\n\n"
        + f"Preflight status: `{preflight['preflight_status']}`。\n\n"
        + f"Mutation authorized: `{preflight['mutation_authorized']}`。即使 preflight 通过，也只表示可以进入显式确认，不表示允许批量执行。\n\n"
        + "## 2. 汇总\n\n"
        + f"- Plan data path: `{preflight['plan_data_path']}`\n"
        + f"- Decision: `{preflight['decision']}`\n"
        + f"- Blocking issues: {preflight['blocking_issue_count']}\n"
        + f"- Warnings: {preflight['warning_count']}\n"
        + f"- Confirmation required before mutation: {preflight['confirmation_required_before_mutation']}\n\n"
        + "## 3. Plan 摘要\n\n"
        + f"- Mutation mode: `{preflight['plan_summary']['mutation_mode']}`\n"
        + f"- Legacy skills: {preflight['plan_summary']['total_legacy_skills']}\n"
        + f"- Frontmatter additions: {preflight['plan_summary']['frontmatter_addition_count']}\n"
        + f"- Archive file mappings: {preflight['plan_summary']['archive_file_count']}\n"
        + f"- Plan integrity status: `{preflight['plan_summary']['plan_integrity_status']}`\n\n"
        + "## 4. Path B Preflight\n\n"
        + f"- Entries: {preflight['path_b_preflight'].get('entry_count', 0)}\n"
        + f"- Existing sources: {preflight['path_b_preflight'].get('existing_source_count', 0)}\n"
        + f"- Ready entries: {preflight['path_b_preflight'].get('ready_entry_count', 0)}\n"
        + f"- Already has frontmatter: {preflight['path_b_preflight'].get('already_frontmatter_count', 0)}\n\n"
        + "## 5. Path C Preflight\n\n"
        + f"- Entries: {preflight['path_c_preflight'].get('entry_count', 0)}\n"
        + f"- Existing sources: {preflight['path_c_preflight'].get('existing_source_count', 0)}\n"
        + f"- Available targets: {preflight['path_c_preflight'].get('available_target_count', 0)}\n"
        + f"- Existing targets: {preflight['path_c_preflight'].get('existing_target_count', 0)}\n\n"
        + "## 6. Issues\n\n"
        + "| Severity | Code | Path | Message |\n"
        + "|---|---|---|---|\n"
        + f"{issue_rows}\n\n"
        + "## 7. 结论\n\n"
        + "当前只允许继续审阅预案和准备备份。Path B / Path C 批量执行仍需单独确认；直接删除旧证据仍禁止。\n"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--plan", type=Path, default=DEFAULT_PLAN_PATH)
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    preflight = build_preflight(args.root, args.plan)
    if args.json:
        output = json.dumps(preflight, ensure_ascii=False, indent=2) + "\n"
    else:
        output = render_markdown(preflight, include_frontmatter=args.frontmatter)

    if args.output:
        args.output.write_text(output, encoding="utf-8")
    else:
        print(output, end="")

    if args.strict and preflight["blocking_issue_count"] > 0:
        sys.exit(1)


if __name__ == "__main__":
    main()
