#!/usr/bin/env python3
"""Plan a low-risk L3 read-only evidence collection batch from local assets."""

import argparse
import json
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any


SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import plan_production_readonly_evidence as readonly_plan  # noqa: E402


BATCH_ID = "local-assets-batch1"
PLAN_SCHEMA_VERSION = "2026-06-13.readonly-collection.v1"
PLAN_DATE = "2026-06-13"
CURRENT_EVIDENCE_GRADE = "L2-fixture-or-dry-run"
TARGET_EVIDENCE_GRADE = "L3-production-read-only"
COLLECTION_MODE = "plan-only"
DEFAULT_BATCH_SIZE = 8
LOW_RISK_PREFIXES = ("kee-", "lute-skills-")
GENERIC_PROHIBITED_ACTIONS = (
    "no external system connection",
    "no platform account login",
    "no production database query",
    "no customer data collection",
    "no write/send/publish/price/booking/restore/approval mutation",
)
MINIMUM_EVIDENCE_FIELDS = (
    "skill",
    "source_path",
    "evidence_type",
    "collected_at",
    "collector",
    "repository_commit",
    "sha256",
    "side_effect_confirmed_false",
    "evidence_grade_label",
)
REQUIRED_LOCAL_PATTERNS = (
    "SKILL.md",
    "tests/cases/*/golden-fixture.json",
    "tests/cases/*/validation.json",
    "tests/cases/*/scenario-output.md",
)


@dataclass(frozen=True)
class CollectionIssue:
    severity: str
    code: str
    path: str
    message: str


@dataclass(frozen=True)
class CollectionEntry:
    skill: str
    batch_id: str
    collection_status: str
    current_evidence_grade: str
    target_evidence_grade_after_collection: str
    allowed_source_scope: list[str]
    required_source_paths: list[str]
    optional_source_paths: list[str]
    minimum_evidence_fields: list[str]
    prohibited_actions: list[str]
    required_checks: list[str]
    promotion_rule: str


def rel(path: Path, root: Path) -> str:
    return path.relative_to(root).as_posix()


def has_user_provided_source(entry: dict[str, Any]) -> bool:
    return any(source.startswith("user_provided") for source in entry["readonly_sources"])


def collection_priority(entry: dict[str, Any]) -> tuple[int, int, str]:
    live_actions = [
        action
        for action in entry["blocked_live_actions"]
        if action != "none_detected_in_fixture"
    ]
    if entry["skill"].startswith(LOW_RISK_PREFIXES):
        domain_score = 0
    else:
        domain_score = 1
    return (domain_score, len(live_actions), entry["skill"])


def select_low_risk_entries(plan: dict[str, Any], batch_size: int) -> list[dict[str, Any]]:
    candidates = [
        entry
        for entry in plan["entries"]
        if entry["category"] == "l3_candidate_readonly"
        and not has_user_provided_source(entry)
        and entry["skill"].startswith(LOW_RISK_PREFIXES)
    ]
    return sorted(candidates, key=collection_priority)[:batch_size]


def existing_paths(root: Path, skill_name: str, patterns: tuple[str, ...]) -> list[str]:
    skill_dir = root / "skills" / skill_name
    paths: list[str] = []
    for pattern in patterns:
        matches = sorted(skill_dir.glob(pattern))
        paths.extend(rel(path, root) for path in matches if path.is_file())
    return sorted(dict.fromkeys(paths))


def required_source_paths(root: Path, skill_name: str) -> list[str]:
    return existing_paths(root, skill_name, REQUIRED_LOCAL_PATTERNS)


def optional_source_paths(root: Path, skill_name: str) -> list[str]:
    patterns = (
        "README.md",
        ".skill-meta/manifest.yaml",
        "examples/*success-case*stable.md",
        "tests/test_*.py",
        "references/*.md",
    )
    paths = existing_paths(root, skill_name, patterns)
    layout_paths = [
        "layout/skills_structure.csv",
        "layout/skills_master_index.yaml",
    ]
    return sorted(dict.fromkeys(paths + layout_paths))


def build_entry(root: Path, plan_entry: dict[str, Any]) -> CollectionEntry:
    live_actions = [
        action
        for action in plan_entry["blocked_live_actions"]
        if action != "none_detected_in_fixture"
    ]
    prohibited_actions = sorted(set(GENERIC_PROHIBITED_ACTIONS + tuple(live_actions)))
    return CollectionEntry(
        skill=plan_entry["skill"],
        batch_id=BATCH_ID,
        collection_status="planned_not_executed",
        current_evidence_grade=CURRENT_EVIDENCE_GRADE,
        target_evidence_grade_after_collection=TARGET_EVIDENCE_GRADE,
        allowed_source_scope=[
            "local_skill_assets",
            "local_case_assets",
            "local_layout_catalog",
            "local_layout_index",
            "local_knowledge_assets",
            "local_schema_or_case_assets",
        ],
        required_source_paths=required_source_paths(root, plan_entry["skill"]),
        optional_source_paths=optional_source_paths(root, plan_entry["skill"]),
        minimum_evidence_fields=list(MINIMUM_EVIDENCE_FIELDS),
        prohibited_actions=prohibited_actions,
        required_checks=[
            "verify every required_source_path exists and is read-only",
            "record source_path and sha256 for every collected artifact",
            "record repository commit before claiming L3-production-read-only",
            "confirm side_effect_confirmed_false for every artifact",
            "keep customer data, secrets, platform sessions, and live approvals out of the evidence package",
        ],
        promotion_rule=(
            "Only after the listed local artifacts are collected with provenance "
            "may this skill be labeled L3-production-read-only for repository-local evidence."
        ),
    )


def validate_collection_entry(
    root: Path,
    entry: CollectionEntry,
) -> list[CollectionIssue]:
    issues: list[CollectionIssue] = []
    if not entry.required_source_paths:
        issues.append(
            CollectionIssue(
                severity="error",
                code="L3RO002",
                path=f"skills/{entry.skill}",
                message="selected skill has no required local source paths",
            )
        )

    missing_patterns = []
    for pattern in REQUIRED_LOCAL_PATTERNS:
        if not list((root / "skills" / entry.skill).glob(pattern)):
            missing_patterns.append(pattern)
    for pattern in missing_patterns:
        issues.append(
            CollectionIssue(
                severity="error",
                code="L3RO003",
                path=f"skills/{entry.skill}",
                message=f"missing required local evidence pattern: {pattern}",
            )
        )

    if entry.collection_status != "planned_not_executed":
        issues.append(
            CollectionIssue(
                severity="error",
                code="L3RO004",
                path=f"skills/{entry.skill}",
                message="collection status must remain planned_not_executed",
            )
        )
    return issues


def build_plan(root: Path, *, batch_size: int = DEFAULT_BATCH_SIZE) -> dict[str, Any]:
    source_plan = readonly_plan.build_plan(root)
    selected = select_low_risk_entries(source_plan, batch_size)
    entries = [build_entry(root, entry) for entry in selected]

    issues: list[CollectionIssue] = []
    if not selected:
        issues.append(
            CollectionIssue(
                severity="error",
                code="L3RO001",
                path="layout/scripts/plan_production_readonly_evidence.py",
                message="no local-only L3 read-only candidates available",
            )
        )
    for entry in entries:
        issues.extend(validate_collection_entry(root, entry))

    return {
        "schema_version": PLAN_SCHEMA_VERSION,
        "created": PLAN_DATE,
        "updated": PLAN_DATE,
        "batch_id": BATCH_ID,
        "source_plan_schema_version": source_plan["schema_version"],
        "current_evidence_grade": CURRENT_EVIDENCE_GRADE,
        "target_evidence_grade_after_collection": TARGET_EVIDENCE_GRADE,
        "collection_mode": COLLECTION_MODE,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "source_candidate_count": source_plan["category_counts"]["l3_candidate_readonly"],
        "local_low_risk_candidate_count": len(
            select_low_risk_entries(source_plan, 10_000)
        ),
        "selected_skill_count": len(entries),
        "blocking_issue_count": len(issues),
        "strict_gate_status": "pass" if not issues else "fail",
        "selection_policy": "local-only l3_candidate_readonly entries, sorted by local knowledge/governance priority and live-action risk",
        "issues": [asdict(issue) for issue in issues],
        "entries": [asdict(entry) for entry in entries],
    }


def render_markdown(plan: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: L3 只读证据采集清单 Batch 1\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: l3-readonly-evidence-collection-batch1\n"
            "status: stable\n"
            f"created: {PLAN_DATE}\n"
            f"updated: {PLAN_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    entry_rows = "\n".join(
        f"| `{entry['skill']}` | {len(entry['required_source_paths'])} | {len(entry['optional_source_paths'])} | `{entry['collection_status']}` |"
        for entry in plan["entries"]
    )
    if not entry_rows:
        entry_rows = "| none | 0 | 0 | `none` |"

    issue_rows = "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in plan["issues"]
    )
    if not issue_rows:
        issue_rows = "- 未发现采集清单阻断项。"

    return (
        frontmatter
        + "# L3 只读证据采集清单 Batch 1\n\n"
        + "## 1. 证据边界\n\n"
        + "本清单由 `layout/scripts/plan_l3_readonly_evidence_collection.py` 读取仓库本地文件生成。\n\n"
        + f"当前证据等级：`{plan['current_evidence_grade']}`。\n\n"
        + "本清单只规划低风险本地资产采集，不执行采集、不连接外部系统、不读取生产账号、不产生 live side effect。清单完成前，不得将对象声明为 L3。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Source L3 candidates: {plan['source_candidate_count']}\n"
        + f"- Selected skills: {plan['selected_skill_count']}\n"
        + f"- Collection mode: `{plan['collection_mode']}`\n"
        + f"- Network access required: `{plan['network_access_required']}`\n"
        + f"- External system read performed: `{plan['external_system_read_performed']}`\n"
        + f"- Live side effect performed: `{plan['live_side_effect_performed']}`\n"
        + f"- Blocking issues: {plan['blocking_issue_count']}\n"
        + f"- Strict gate status: {plan['strict_gate_status']}\n\n"
        + "## 3. Batch Entries\n\n"
        + "| Skill | Required Paths | Optional Paths | Status |\n"
        + "|---|---:|---:|---|\n"
        + f"{entry_rows}\n\n"
        + "## 4. Gate Issues\n\n"
        + f"{issue_rows}\n\n"
        + "## 5. 推荐质量门禁\n\n"
        + "```bash\n"
        + "python3 layout/scripts/plan_l3_readonly_evidence_collection.py --root . --strict\n"
        + "python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict\n"
        + "python3 -m pytest tests/layout\n"
        + "```\n\n"
        + "该门禁只验证采集清单完整性；不替代真实只读证据包生成，也不授权任何 live action。\n"
    )


def write_report(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--batch-size", type=int, default=DEFAULT_BATCH_SIZE)
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--markdown", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    plan = build_plan(root, batch_size=args.batch_size)

    if args.json:
        output = json.dumps(plan, ensure_ascii=False, indent=2) + "\n"
    else:
        output = render_markdown(plan, include_frontmatter=args.frontmatter)

    if args.output:
        output_path = args.output
        if not output_path.is_absolute():
            output_path = root / output_path
        write_report(output_path, output)
    else:
        print(output, end="")

    if args.strict and plan["blocking_issue_count"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
