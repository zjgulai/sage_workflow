#!/usr/bin/env python3
"""Audit skill markdown document debt and legacy Momcozy evidence status."""

import argparse
import csv
import json
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any


REQUIRED_FRONTMATTER_KEYS = (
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


@dataclass(frozen=True)
class DocumentIssue:
    severity: str
    code: str
    path: str
    message: str


@dataclass(frozen=True)
class SkillDocumentDebt:
    name: str
    formal_markdown_count: int
    formal_frontmatter_issue_count: int
    legacy_momcozy_markdown_count: int
    legacy_momcozy_json_count: int
    legacy_momcozy_missing_frontmatter_count: int
    legacy_state: str


def load_catalog(root: Path) -> list[dict[str, str]]:
    catalog_path = root / "layout" / "skills_structure.csv"
    with catalog_path.open(newline="", encoding="utf-8") as csv_file:
        return list(csv.DictReader(csv_file))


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


def frontmatter_issues(path: Path, root: Path, *, severity: str) -> list[DocumentIssue]:
    text = path.read_text(encoding="utf-8")
    frontmatter, _ = split_frontmatter(text)
    rel_path = path.relative_to(root).as_posix()
    issues: list[DocumentIssue] = []

    if not frontmatter:
        return [
            DocumentIssue(
                severity=severity,
                code="DOC001",
                path=rel_path,
                message="missing markdown frontmatter",
            )
        ]

    for key in REQUIRED_FRONTMATTER_KEYS:
        if not frontmatter.get(key):
            issues.append(
                DocumentIssue(
                    severity=severity,
                    code="DOC002",
                    path=rel_path,
                    message=f"missing frontmatter key: {key}",
                )
            )
    return issues


def iter_formal_markdown(skill_dir: Path) -> list[Path]:
    success_cases = sorted((skill_dir / "examples").glob("*success-case*stable.md"))
    case_markdown = sorted((skill_dir / "tests" / "cases").glob("*/*.md"))
    return success_cases + case_markdown


def iter_legacy_momcozy_markdown(skill_dir: Path) -> list[Path]:
    return sorted((skill_dir / "tests" / "momcozy").glob("*.md"))


def iter_legacy_momcozy_json(skill_dir: Path) -> list[Path]:
    return sorted((skill_dir / "tests" / "momcozy").glob("*.json"))


def legacy_state(skill_dir: Path) -> str:
    has_momcozy = (skill_dir / "tests" / "momcozy" / "scenario-output.md").exists()
    has_cases = any((skill_dir / "tests" / "cases").glob("*/scenario-output.md"))
    if has_momcozy and has_cases:
        return "legacy_superseded_by_cases"
    if has_momcozy:
        return "legacy_only_needs_case"
    if has_cases:
        return "cases_only"
    return "no_case_evidence"


def case_state_issues(skill_dir: Path, root: Path, state: str) -> list[DocumentIssue]:
    rel_skill_dir = skill_dir.relative_to(root).as_posix()
    if state == "legacy_only_needs_case":
        return [
            DocumentIssue(
                severity="error",
                code="DOC003",
                path=f"{rel_skill_dir}/tests/momcozy",
                message="legacy momcozy evidence is not superseded by tests/cases",
            )
        ]
    if state == "no_case_evidence":
        return [
            DocumentIssue(
                severity="error",
                code="DOC004",
                path=rel_skill_dir,
                message="missing current case evidence",
            )
        ]
    return []


def inspect_skill(root: Path, row: dict[str, str]) -> tuple[SkillDocumentDebt, list[DocumentIssue]]:
    name = row["name"]
    skill_dir = root / "skills" / name
    formal_markdown = iter_formal_markdown(skill_dir)
    legacy_markdown = iter_legacy_momcozy_markdown(skill_dir)
    legacy_json = iter_legacy_momcozy_json(skill_dir)

    formal_issues: list[DocumentIssue] = []
    for markdown_path in formal_markdown:
        formal_issues.extend(frontmatter_issues(markdown_path, root, severity="error"))
    legacy_issues: list[DocumentIssue] = []
    for markdown_path in legacy_markdown:
        legacy_issues.extend(frontmatter_issues(markdown_path, root, severity="debt"))

    state = legacy_state(skill_dir)
    state_issues = case_state_issues(skill_dir, root, state)
    issues = formal_issues + legacy_issues + state_issues

    return (
        SkillDocumentDebt(
            name=name,
            formal_markdown_count=len(formal_markdown),
            formal_frontmatter_issue_count=len(formal_issues),
            legacy_momcozy_markdown_count=len(legacy_markdown),
            legacy_momcozy_json_count=len(legacy_json),
            legacy_momcozy_missing_frontmatter_count=sum(
                1 for issue in legacy_issues if issue.code in {"DOC001", "DOC002"}
            ),
            legacy_state=state,
        ),
        issues,
    )


def build_report(root: Path) -> dict[str, Any]:
    rows = load_catalog(root)
    skills: list[SkillDocumentDebt] = []
    issues: list[DocumentIssue] = []

    for row in rows:
        debt, skill_issues = inspect_skill(root, row)
        skills.append(debt)
        issues.extend(skill_issues)

    formal_frontmatter_issue_count = sum(
        skill.formal_frontmatter_issue_count for skill in skills
    )
    blocking_issue_count = sum(1 for issue in issues if issue.severity == "error")
    legacy_debt_count = sum(1 for issue in issues if issue.severity == "debt")
    legacy_only_needs_case_count = sum(
        1 for skill in skills if skill.legacy_state == "legacy_only_needs_case"
    )
    no_case_evidence_count = sum(
        1 for skill in skills if skill.legacy_state == "no_case_evidence"
    )
    if blocking_issue_count > 0:
        recommended_action = "repair_blocking_case_or_frontmatter_issues"
    elif legacy_debt_count > 0:
        recommended_action = "retain_legacy_momcozy_in_place_and_track_debt"
    else:
        recommended_action = "no_document_debt_action_required"

    return {
        "total_skills": len(skills),
        "formal_markdown_count": sum(skill.formal_markdown_count for skill in skills),
        "formal_frontmatter_issue_count": formal_frontmatter_issue_count,
        "legacy_momcozy_skill_count": sum(
            1 for skill in skills if skill.legacy_momcozy_markdown_count > 0
        ),
        "legacy_momcozy_markdown_count": sum(
            skill.legacy_momcozy_markdown_count for skill in skills
        ),
        "legacy_momcozy_json_count": sum(skill.legacy_momcozy_json_count for skill in skills),
        "legacy_momcozy_missing_frontmatter_count": sum(
            skill.legacy_momcozy_missing_frontmatter_count for skill in skills
        ),
        "legacy_only_needs_case_count": legacy_only_needs_case_count,
        "no_case_evidence_count": no_case_evidence_count,
        "blocking_issue_count": blocking_issue_count,
        "debt_issue_count": legacy_debt_count,
        "strict_gate_status": "pass" if blocking_issue_count == 0 else "fail",
        "legacy_debt_policy": "non_blocking_when_superseded_by_tests_cases",
        "recommended_legacy_action": recommended_action,
        "issues": [asdict(issue) for issue in issues],
        "skills": [asdict(skill) for skill in skills],
    }


def render_markdown(report: dict[str, Any], *, include_frontmatter: bool) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: Skill 文档债务与旧证据关系审计报告\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: skill-document-debt-audit\n"
            "status: stable\n"
            "created: 2026-06-11\n"
            "updated: 2026-06-12\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    legacy_rows = "\n".join(
        "| `{name}` | {legacy_momcozy_markdown_count} | {legacy_momcozy_json_count} | {legacy_momcozy_missing_frontmatter_count} | `{legacy_state}` |".format(
            **skill
        )
        for skill in report["skills"]
        if skill["legacy_momcozy_markdown_count"] > 0
    )
    if not legacy_rows:
        legacy_rows = "| none | 0 | 0 | 0 | `none` |"

    debt_examples = "\n".join(
        f"- `{issue['path']}`: {issue['message']}"
        for issue in report["issues"]
        if issue["severity"] == "debt"
    )
    if not debt_examples:
        debt_examples = "- none"

    return (
        frontmatter
        + "# Skill 文档债务与旧证据关系审计报告\n\n"
        + "## 1. 证据边界\n\n"
        + "本报告由 `layout/scripts/audit_skill_document_debt.py` 读取仓库本地文件生成。\n\n"
        + "证据等级：`L2-fixture-or-dry-run`。\n\n"
        + "本报告证明本地 Markdown 元信息、正式案例资产和旧 `tests/momcozy` 证据关系的结构状态；不证明真实外部平台执行、真实客户收益、生产恢复或生产写入已经发生。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Total skills: {report['total_skills']}\n"
        + f"- Formal markdown files: {report['formal_markdown_count']}\n"
        + f"- Formal frontmatter issues: {report['formal_frontmatter_issue_count']}\n"
        + f"- Legacy Momcozy skills: {report['legacy_momcozy_skill_count']}\n"
        + f"- Legacy Momcozy markdown files: {report['legacy_momcozy_markdown_count']}\n"
        + f"- Legacy Momcozy JSON files: {report['legacy_momcozy_json_count']}\n"
        + f"- Legacy Momcozy missing frontmatter entries: {report['legacy_momcozy_missing_frontmatter_count']}\n"
        + f"- Legacy-only skills needing cases: {report['legacy_only_needs_case_count']}\n"
        + f"- No-case evidence skills: {report['no_case_evidence_count']}\n"
        + f"- Blocking issues: {report['blocking_issue_count']}\n"
        + f"- Debt issues: {report['debt_issue_count']}\n"
        + f"- Strict gate status: {report['strict_gate_status']}\n"
        + f"- Legacy debt policy: `{report['legacy_debt_policy']}`\n"
        + f"- Recommended legacy action: `{report['recommended_legacy_action']}`\n\n"
        + "## 3. 旧证据关系\n\n"
        + "| Skill | Momcozy MD | Momcozy JSON | Frontmatter Debt | Legacy State |\n"
        + "|---|---:|---:|---:|---|\n"
        + f"{legacy_rows}\n\n"
        + "## 4. 债务样例\n\n"
        + f"{debt_examples}\n\n"
        + "## 5. 治理结论\n\n"
        + "正式 `tests/cases` 与 success-case 资产作为当前有效案例证据。旧 `tests/momcozy` 文件已迁入 `archive/experiments/legacy-momcozy/`，当前 Skill 目录内不再保留旧文件证据，不再作为唯一案例门禁来源。\n\n"
        + "Strict gate 只因正式案例 frontmatter 错误、legacy-only 未补 `tests/cases` 或完全缺少案例证据而失败。已归档的旧 `momcozy` 证据只作为历史夹具和迁移前对照材料保留。\n"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--strict", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()

    report = build_report(args.root)

    if args.json:
        output = json.dumps(report, ensure_ascii=False, indent=2) + "\n"
    else:
        output = render_markdown(report, include_frontmatter=args.frontmatter)

    if args.output:
        args.output.write_text(output, encoding="utf-8")
    else:
        print(output, end="")

    if args.strict and report["blocking_issue_count"] > 0:
        sys.exit(1)


if __name__ == "__main__":
    main()
