#!/usr/bin/env python3
"""Audit skill case coverage, success-case docs, and validation gate fields."""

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
REQUIRED_CASE_FILES = (
    "scenario-input.md",
    "scenario-output.md",
    "acceptance-checklist.md",
    "validation.json",
    "optimization-notes.md",
)
REQUIRED_VALIDATION_KEYS = (
    "skill",
    "case_slug",
    "result",
    "checks",
    "success_case_path",
)
VALIDATION_CHECK_KEYS = (
    "trigger_accuracy",
    "input_completeness",
    "output_boundary",
    "evidence_traceability",
    "no_fabrication",
    "actionability",
    "residual_risk",
)


@dataclass(frozen=True)
class AuditIssue:
    severity: str
    code: str
    path: str
    message: str


@dataclass(frozen=True)
class SkillCoverage:
    name: str
    business_domain: str
    complexity: str
    has_momcozy_output: bool
    case_count: int
    success_case_count: int
    py_test_count: int
    coverage_level: str
    needs_success_case: bool
    needs_case_test: bool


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


def validate_markdown_frontmatter(path: Path, root: Path) -> list[AuditIssue]:
    text = path.read_text(encoding="utf-8")
    frontmatter, _ = split_frontmatter(text)
    issues: list[AuditIssue] = []
    rel_path = path.relative_to(root).as_posix()
    if not frontmatter:
        return [
            AuditIssue(
                severity="error",
                code="MD001",
                path=rel_path,
                message="missing markdown frontmatter",
            )
        ]

    for key in REQUIRED_FRONTMATTER_KEYS:
        if not frontmatter.get(key):
            issues.append(
                AuditIssue(
                    severity="error",
                    code="MD002",
                    path=rel_path,
                    message=f"missing frontmatter key: {key}",
                )
            )
    return issues


def iter_case_dirs(skill_dir: Path) -> list[Path]:
    cases_dir = skill_dir / "tests" / "cases"
    if not cases_dir.exists():
        return []
    return sorted(path for path in cases_dir.iterdir() if path.is_dir())


def iter_complete_case_dirs(skill_dir: Path) -> list[Path]:
    return [
        case_dir
        for case_dir in iter_case_dirs(skill_dir)
        if (case_dir / "scenario-output.md").exists()
    ]


def validate_case_dir(case_dir: Path, root: Path, skill_name: str) -> list[AuditIssue]:
    issues: list[AuditIssue] = []
    rel_case_dir = case_dir.relative_to(root).as_posix()

    for filename in REQUIRED_CASE_FILES:
        file_path = case_dir / filename
        if not file_path.exists():
            issues.append(
                AuditIssue(
                    severity="error",
                    code="CASE001",
                    path=rel_case_dir,
                    message=f"missing required case file: {filename}",
                )
            )

    for markdown_name in (
        "scenario-input.md",
        "scenario-output.md",
        "acceptance-checklist.md",
        "optimization-notes.md",
    ):
        markdown_path = case_dir / markdown_name
        if markdown_path.exists():
            issues.extend(validate_markdown_frontmatter(markdown_path, root))

    validation_path = case_dir / "validation.json"
    if validation_path.exists():
        issues.extend(validate_validation_json(validation_path, root, skill_name))

    return issues


def validate_validation_json(
    validation_path: Path,
    root: Path,
    skill_name: str,
) -> list[AuditIssue]:
    rel_path = validation_path.relative_to(root).as_posix()
    issues: list[AuditIssue] = []

    try:
        payload = json.loads(validation_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        return [
            AuditIssue(
                severity="error",
                code="VAL001",
                path=rel_path,
                message=f"invalid JSON: {exc}",
            )
        ]

    for key in REQUIRED_VALIDATION_KEYS:
        if key not in payload:
            issues.append(
                AuditIssue(
                    severity="error",
                    code="VAL002",
                    path=rel_path,
                    message=f"missing validation key: {key}",
                )
            )

    if payload.get("skill") and payload["skill"] != skill_name:
        issues.append(
            AuditIssue(
                severity="error",
                code="VAL003",
                path=rel_path,
                message=f"skill mismatch: expected {skill_name}, got {payload['skill']}",
            )
        )

    if payload.get("result") != "pass":
        issues.append(
            AuditIssue(
                severity="error",
                code="VAL004",
                path=rel_path,
                message="validation result must be pass",
            )
        )

    checks = payload.get("checks", {})
    if not isinstance(checks, dict):
        issues.append(
            AuditIssue(
                severity="error",
                code="VAL005",
                path=rel_path,
                message="checks must be an object",
            )
        )
    else:
        for key in VALIDATION_CHECK_KEYS:
            if checks.get(key) != "pass":
                issues.append(
                    AuditIssue(
                        severity="error",
                        code="VAL006",
                        path=rel_path,
                        message=f"validation check must be pass: {key}",
                    )
                )

    success_case_path = payload.get("success_case_path")
    if isinstance(success_case_path, str) and success_case_path:
        target = root / "skills" / skill_name / success_case_path
        if not target.exists():
            issues.append(
                AuditIssue(
                    severity="error",
                    code="VAL007",
                    path=rel_path,
                    message=f"success_case_path does not exist: {success_case_path}",
                )
            )

    return issues


def inspect_skill(root: Path, row: dict[str, str]) -> tuple[SkillCoverage, list[AuditIssue]]:
    name = row["name"]
    skill_dir = root / "skills" / name
    tests_dir = skill_dir / "tests"
    examples_dir = skill_dir / "examples"
    case_dirs = iter_complete_case_dirs(skill_dir)
    py_tests = sorted(tests_dir.rglob("test_*.py")) if tests_dir.exists() else []
    success_cases = (
        sorted(examples_dir.glob("*success-case*stable.md"))
        if examples_dir.exists()
        else []
    )
    momcozy_output = tests_dir / "momcozy" / "scenario-output.md"

    if py_tests:
        coverage_level = "L3"
    elif case_dirs and success_cases:
        coverage_level = "L2"
    elif momcozy_output.exists():
        coverage_level = "L1"
    elif (skill_dir / "SKILL.md").exists():
        coverage_level = "L0"
    else:
        coverage_level = "missing"

    issues: list[AuditIssue] = []
    for success_case in success_cases:
        issues.extend(validate_markdown_frontmatter(success_case, root))
    for case_dir in iter_case_dirs(skill_dir):
        issues.extend(validate_case_dir(case_dir, root, name))

    return (
        SkillCoverage(
            name=name,
            business_domain=row.get("business_domain", ""),
            complexity=row.get("complexity", ""),
            has_momcozy_output=momcozy_output.exists(),
            case_count=len(case_dirs),
            success_case_count=len(success_cases),
            py_test_count=len(py_tests),
            coverage_level=coverage_level,
            needs_success_case=len(success_cases) == 0,
            needs_case_test=len(case_dirs) == 0,
        ),
        issues,
    )


def build_report(root: Path) -> dict[str, Any]:
    skills: list[SkillCoverage] = []
    issues: list[AuditIssue] = []
    for row in load_catalog(root):
        skill, skill_issues = inspect_skill(root, row)
        skills.append(skill)
        issues.extend(skill_issues)

    coverage_levels = {
        level: sum(item.coverage_level == level for item in skills)
        for level in ("L0", "L1", "L2", "L3", "missing")
    }
    next_case_upgrade_queue = [
        item.name
        for item in skills
        if item.needs_case_test and item.coverage_level in {"L1", "L3"}
    ]

    return {
        "total_skills": len(skills),
        "with_momcozy_output": sum(item.has_momcozy_output for item in skills),
        "with_case_tests": sum(item.case_count > 0 for item in skills),
        "with_success_cases": sum(item.success_case_count > 0 for item in skills),
        "with_py_tests": sum(item.py_test_count > 0 for item in skills),
        "coverage_levels": coverage_levels,
        "issue_count": len(issues),
        "issues": [asdict(issue) for issue in issues],
        "next_case_upgrade_queue": next_case_upgrade_queue,
        "skills": [asdict(item) for item in skills],
    }


def render_markdown(report: dict[str, Any], include_frontmatter: bool = False) -> str:
    lines: list[str] = []
    if include_frontmatter:
        lines.extend(
            [
                "---",
                "title: Skill 案例覆盖率审计报告",
                "doc_type: workflow",
                "module: skills-governance",
                "topic: skill-case-coverage-audit",
                "status: stable",
                "created: 2026-06-11",
                "updated: 2026-06-12",
                "owner: self",
                "source: human+ai",
                "---",
                "",
            ]
        )

    lines.extend(
        [
            "# Skill 案例覆盖率审计报告",
            "",
            "## 1. 证据边界",
            "",
            "本报告由 `layout/scripts/audit_skill_case_coverage.py` 读取仓库本地文件生成。",
            "",
            "证据等级：`L2-fixture-or-dry-run`。",
            "",
            "本报告证明本地仓库内案例资产、成功案例文档和 validation 门禁字段的存在与结构合规；不证明真实外部平台执行、真实客户收益、生产恢复或生产写入已经发生。",
            "",
            "## 2. 汇总指标",
            "",
            f"- Total skills: {report['total_skills']}",
            f"- With momcozy output: {report['with_momcozy_output']}",
            f"- With case tests: {report['with_case_tests']}",
            f"- With success cases: {report['with_success_cases']}",
            f"- With Python tests: {report['with_py_tests']}",
            f"- Gate issues: {report['issue_count']}",
            "",
            "## 3. 覆盖等级",
            "",
            "| Level | Count | Meaning |",
            "|---|---:|---|",
        ]
    )

    meanings = {
        "L0": "只有 Skill 目录或说明，缺少案例证据",
        "L1": "有统一模拟输出或旧场景输出",
        "L2": "有 `tests/cases` 与 success-case 闭环",
        "L3": "有 Python 回归测试；若无 `tests/cases`，仍需补人工案例",
        "missing": "目录缺失或无法识别",
    }
    for level, count in report["coverage_levels"].items():
        lines.append(f"| {level} | {count} | {meanings[level]} |")

    lines.extend(
        [
            "",
            "## 4. 全量明细",
            "",
            "| Skill | Level | Momcozy | Cases | Success Cases | Py Tests |",
            "|---|---|---:|---:|---:|---:|",
        ]
    )
    for item in report["skills"]:
        lines.append(
            f"| `{item['name']}` | {item['coverage_level']} | "
            f"{int(item['has_momcozy_output'])} | {item['case_count']} | "
            f"{item['success_case_count']} | {item['py_test_count']} |"
        )

    lines.extend(["", "## 5. 下一轮升级队列", ""])
    queue = report["next_case_upgrade_queue"]
    if queue:
        for skill_name in queue:
            lines.append(f"- `{skill_name}`")
    else:
        lines.append("- 当前没有缺少 `tests/cases` 的 L1/L3 Skill。")

    lines.extend(["", "## 6. Gate Issues", ""])
    if report["issues"]:
        for issue in report["issues"]:
            lines.append(
                f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
            )
    else:
        lines.append("- 未发现 frontmatter、validation 或 case package 结构问题。")

    lines.extend(
        [
            "",
            "## 7. 推荐质量门禁",
            "",
            "在提交 Skill 案例资产前运行：",
            "",
            "```bash",
            "python3 layout/scripts/audit_skill_case_coverage.py --root . --strict",
            "python3 layout/scripts/validate_graph_consistency.py",
            "python3 -m pytest tests/layout",
            "```",
            "",
            "该门禁只验证本地结构、案例证据和回归测试；不替代真实外部系统执行验证。",
        ]
    )

    return "\n".join(lines) + "\n"


def write_report(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--markdown", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    report = build_report(root)

    if args.json:
        content = json.dumps(report, ensure_ascii=False, indent=2) + "\n"
    else:
        content = render_markdown(report, include_frontmatter=args.frontmatter)

    if args.output:
        output_path = args.output
        if not output_path.is_absolute():
            output_path = root / output_path
        write_report(output_path, content)
    else:
        print(content, end="")

    if args.strict and report["issue_count"]:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
