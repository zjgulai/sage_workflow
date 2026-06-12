#!/usr/bin/env python3
"""Validate golden fixture schema and fixture evidence boundaries."""

import argparse
import csv
import json
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Optional


REQUIRED_KEYS = (
    "schema_version",
    "skill",
    "case_slug",
    "contract_type",
    "evidence_grade",
    "required_output_fields",
    "failure_modes",
    "forbidden_claims",
    "evidence_boundary",
)
ALLOWED_KEYS = set(REQUIRED_KEYS) | {
    "contract_rules",
    "threshold_rules",
    "metric_formulas",
    "schema_requirements",
    "routing_sequence",
}
STRING_KEYS = (
    "schema_version",
    "skill",
    "case_slug",
    "contract_type",
    "evidence_grade",
    "evidence_boundary",
)
STRING_LIST_RULES = {
    "required_output_fields": 3,
    "failure_modes": 3,
    "forbidden_claims": 3,
    "contract_rules": 1,
    "threshold_rules": 1,
    "schema_requirements": 1,
    "routing_sequence": 2,
}
RULE_KEYS = ("contract_rules", "threshold_rules")
EXPECTED_EVIDENCE_GRADE = "L2-fixture-or-dry-run"


@dataclass(frozen=True)
class GoldenFixtureIssue:
    severity: str
    code: str
    path: str
    message: str


@dataclass(frozen=True)
class GoldenFixtureRecord:
    skill: str
    case_slug: str
    path: str
    schema_version: str
    contract_type: str
    evidence_grade: str
    rule_keys: list[str]


def load_catalog(root: Path) -> list[dict[str, str]]:
    catalog_path = root / "layout" / "skills_structure.csv"
    with catalog_path.open(newline="", encoding="utf-8") as csv_file:
        return list(csv.DictReader(csv_file))


def iter_case_dirs(skill_dir: Path) -> list[Path]:
    cases_dir = skill_dir / "tests" / "cases"
    if not cases_dir.exists():
        return []
    return sorted(path for path in cases_dir.iterdir() if path.is_dir())


def rel(path: Path, root: Path) -> str:
    return path.relative_to(root).as_posix()


def is_non_empty_string(value: Any) -> bool:
    return isinstance(value, str) and bool(value.strip())


def add_issue(
    issues: list[GoldenFixtureIssue],
    *,
    code: str,
    path: Path,
    root: Path,
    message: str,
) -> None:
    issues.append(
        GoldenFixtureIssue(
            severity="error",
            code=code,
            path=rel(path, root),
            message=message,
        )
    )


def validate_string_list(
    payload: dict[str, Any],
    key: str,
    path: Path,
    root: Path,
    issues: list[GoldenFixtureIssue],
) -> None:
    if key not in payload:
        return

    value = payload[key]
    min_items = STRING_LIST_RULES[key]
    if not isinstance(value, list):
        add_issue(
            issues,
            code="GF011",
            path=path,
            root=root,
            message=f"{key} must be a list",
        )
        return

    if len(value) < min_items:
        add_issue(
            issues,
            code="GF011",
            path=path,
            root=root,
            message=f"{key} must contain at least {min_items} item(s)",
        )

    string_items = [item for item in value if is_non_empty_string(item)]
    if len(string_items) != len(value):
        add_issue(
            issues,
            code="GF011",
            path=path,
            root=root,
            message=f"{key} must contain only non-empty strings",
        )
        return

    if len(set(string_items)) != len(string_items):
        add_issue(
            issues,
            code="GF014",
            path=path,
            root=root,
            message=f"{key} contains duplicate entries",
        )

    if key == "forbidden_claims":
        invalid_claims = [item for item in string_items if not item.startswith("Do not ")]
        if invalid_claims:
            add_issue(
                issues,
                code="GF016",
                path=path,
                root=root,
                message="forbidden_claims must use explicit 'Do not' wording",
            )


def validate_metric_formulas(
    payload: dict[str, Any],
    path: Path,
    root: Path,
    issues: list[GoldenFixtureIssue],
) -> None:
    if "metric_formulas" not in payload:
        return

    formulas = payload["metric_formulas"]
    if not isinstance(formulas, list) or not formulas:
        add_issue(
            issues,
            code="GF013",
            path=path,
            root=root,
            message="metric_formulas must be a non-empty list",
        )
        return

    for index, formula in enumerate(formulas):
        if not isinstance(formula, dict):
            add_issue(
                issues,
                code="GF013",
                path=path,
                root=root,
                message=f"metric_formulas[{index}] must be an object",
            )
            continue
        if not is_non_empty_string(formula.get("name")):
            add_issue(
                issues,
                code="GF013",
                path=path,
                root=root,
                message=f"metric_formulas[{index}].name must be a non-empty string",
            )
        if not is_non_empty_string(formula.get("formula")):
            add_issue(
                issues,
                code="GF013",
                path=path,
                root=root,
                message=f"metric_formulas[{index}].formula must be a non-empty string",
            )


def validate_fixture_json(
    fixture_path: Path,
    root: Path,
    skill_name: str,
    case_slug: str,
) -> tuple[Optional[GoldenFixtureRecord], list[GoldenFixtureIssue]]:
    issues: list[GoldenFixtureIssue] = []
    try:
        payload = json.loads(fixture_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        return (
            None,
            [
                GoldenFixtureIssue(
                    severity="error",
                    code="GF002",
                    path=rel(fixture_path, root),
                    message=f"invalid JSON: {exc}",
                )
            ],
        )

    if not isinstance(payload, dict):
        add_issue(
            issues,
            code="GF003",
            path=fixture_path,
            root=root,
            message="fixture payload must be a JSON object",
        )
        return None, issues

    for key in REQUIRED_KEYS:
        if key not in payload:
            add_issue(
                issues,
                code="GF004",
                path=fixture_path,
                root=root,
                message=f"missing required key: {key}",
            )

    unknown_keys = sorted(set(payload) - ALLOWED_KEYS)
    for key in unknown_keys:
        add_issue(
            issues,
            code="GF005",
            path=fixture_path,
            root=root,
            message=f"unknown golden fixture key: {key}",
        )

    for key in STRING_KEYS:
        if key in payload and not is_non_empty_string(payload[key]):
            add_issue(
                issues,
                code="GF010",
                path=fixture_path,
                root=root,
                message=f"{key} must be a non-empty string",
            )

    if is_non_empty_string(payload.get("skill")) and payload["skill"] != skill_name:
        add_issue(
            issues,
            code="GF006",
            path=fixture_path,
            root=root,
            message=f"skill mismatch: expected {skill_name}, got {payload['skill']}",
        )

    if is_non_empty_string(payload.get("case_slug")) and payload["case_slug"] != case_slug:
        add_issue(
            issues,
            code="GF007",
            path=fixture_path,
            root=root,
            message=f"case_slug mismatch: expected {case_slug}, got {payload['case_slug']}",
        )

    if payload.get("evidence_grade") != EXPECTED_EVIDENCE_GRADE:
        add_issue(
            issues,
            code="GF008",
            path=fixture_path,
            root=root,
            message=f"evidence_grade must be {EXPECTED_EVIDENCE_GRADE}",
        )

    contract_type = payload.get("contract_type")
    if is_non_empty_string(contract_type) and not contract_type.endswith("_contract"):
        add_issue(
            issues,
            code="GF009",
            path=fixture_path,
            root=root,
            message="contract_type must end with _contract",
        )

    for key in STRING_LIST_RULES:
        validate_string_list(payload, key, fixture_path, root, issues)

    if not any(key in payload for key in RULE_KEYS):
        add_issue(
            issues,
            code="GF012",
            path=fixture_path,
            root=root,
            message="fixture must define contract_rules or threshold_rules",
        )

    boundary = payload.get("evidence_boundary")
    if is_non_empty_string(boundary) and "fixture" not in boundary.lower():
        add_issue(
            issues,
            code="GF017",
            path=fixture_path,
            root=root,
            message="evidence_boundary must explicitly state fixture scope",
        )

    validate_metric_formulas(payload, fixture_path, root, issues)

    if issues:
        return None, issues

    rule_keys = [key for key in ("contract_rules", "threshold_rules", "schema_requirements", "routing_sequence") if key in payload]
    return (
        GoldenFixtureRecord(
            skill=skill_name,
            case_slug=case_slug,
            path=rel(fixture_path, root),
            schema_version=payload["schema_version"],
            contract_type=payload["contract_type"],
            evidence_grade=payload["evidence_grade"],
            rule_keys=rule_keys,
        ),
        [],
    )


def build_report(root: Path) -> dict[str, Any]:
    rows = load_catalog(root)
    known_skills = {row["name"] for row in rows}
    issues: list[GoldenFixtureIssue] = []
    fixtures: list[GoldenFixtureRecord] = []
    seen_fixture_paths: set[Path] = set()
    case_dir_count = 0

    for row in rows:
        skill_name = row["name"]
        skill_dir = root / "skills" / skill_name
        for case_dir in iter_case_dirs(skill_dir):
            case_dir_count += 1
            fixture_path = case_dir / "golden-fixture.json"
            if not fixture_path.exists():
                add_issue(
                    issues,
                    code="GF001",
                    path=case_dir,
                    root=root,
                    message="missing golden-fixture.json",
                )
                continue

            seen_fixture_paths.add(fixture_path)
            record, fixture_issues = validate_fixture_json(
                fixture_path,
                root,
                skill_name,
                case_dir.name,
            )
            issues.extend(fixture_issues)
            if record is not None:
                fixtures.append(record)

    for fixture_path in sorted((root / "skills").glob("*/tests/cases/*/golden-fixture.json")):
        if fixture_path in seen_fixture_paths:
            continue
        rel_parts = fixture_path.relative_to(root).parts
        skill_name = rel_parts[1] if len(rel_parts) > 1 else ""
        if skill_name not in known_skills:
            add_issue(
                issues,
                code="GF015",
                path=fixture_path,
                root=root,
                message=f"golden fixture belongs to unknown skill: {skill_name}",
            )

    evidence_grade_counts: dict[str, int] = {}
    schema_version_counts: dict[str, int] = {}
    for fixture in fixtures:
        evidence_grade_counts[fixture.evidence_grade] = (
            evidence_grade_counts.get(fixture.evidence_grade, 0) + 1
        )
        schema_version_counts[fixture.schema_version] = (
            schema_version_counts.get(fixture.schema_version, 0) + 1
        )

    return {
        "total_skills": len(rows),
        "case_dir_count": case_dir_count,
        "golden_fixture_count": len(seen_fixture_paths),
        "valid_fixture_count": len(fixtures),
        "missing_golden_fixture_count": sum(1 for issue in issues if issue.code == "GF001"),
        "schema_issue_count": len(issues),
        "strict_gate_status": "pass" if not issues else "fail",
        "expected_evidence_grade": EXPECTED_EVIDENCE_GRADE,
        "evidence_grade_counts": evidence_grade_counts,
        "schema_version_counts": schema_version_counts,
        "issues": [asdict(issue) for issue in issues],
        "fixtures": [asdict(fixture) for fixture in fixtures],
    }


def render_markdown(report: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: Golden Fixture Schema 门禁报告\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: golden-fixture-schema-gate\n"
            "status: stable\n"
            "created: 2026-06-12\n"
            "updated: 2026-06-12\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    issue_rows = "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in report["issues"]
    )
    if not issue_rows:
        issue_rows = "- 未发现 golden fixture schema 问题。"

    return (
        frontmatter
        + "# Golden Fixture Schema 门禁报告\n\n"
        + "## 1. 证据边界\n\n"
        + "本报告由 `layout/scripts/validate_golden_fixtures.py` 读取仓库本地文件生成。\n\n"
        + "证据等级：`L2-fixture-or-dry-run`。\n\n"
        + "本报告证明本地 `golden-fixture.json` 的 schema、路径绑定和 fixture 证据边界合规；不证明生产只读证据、外部平台执行、真实客户收益、审批授权或 live side effect 已经发生。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Total skills: {report['total_skills']}\n"
        + f"- Case directories: {report['case_dir_count']}\n"
        + f"- Golden fixtures: {report['golden_fixture_count']}\n"
        + f"- Valid fixtures: {report['valid_fixture_count']}\n"
        + f"- Missing golden fixtures: {report['missing_golden_fixture_count']}\n"
        + f"- Schema issues: {report['schema_issue_count']}\n"
        + f"- Strict gate status: {report['strict_gate_status']}\n"
        + f"- Expected evidence grade: `{report['expected_evidence_grade']}`\n\n"
        + "## 3. Gate Issues\n\n"
        + f"{issue_rows}\n\n"
        + "## 4. 推荐质量门禁\n\n"
        + "在提交 Skill 案例资产前运行：\n\n"
        + "```bash\n"
        + "python3 layout/scripts/validate_golden_fixtures.py --root . --strict\n"
        + "python3 layout/scripts/audit_skill_case_coverage.py --root . --strict\n"
        + "python3 -m pytest tests/layout\n"
        + "```\n\n"
        + "该门禁只验证本地 fixture 结构和证据边界；不替代生产只读探测或授权 live side effect 验证。\n"
    )


def write_report(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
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
        output = json.dumps(report, ensure_ascii=False, indent=2) + "\n"
    else:
        output = render_markdown(report, include_frontmatter=args.frontmatter)

    if args.output:
        output_path = args.output
        if not output_path.is_absolute():
            output_path = root / output_path
        write_report(output_path, output)
    else:
        print(output, end="")

    if args.strict and report["schema_issue_count"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
