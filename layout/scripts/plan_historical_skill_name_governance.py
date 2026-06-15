#!/usr/bin/env python3
"""Plan historical skill-name governance without moving or deleting files."""

from __future__ import annotations

import argparse
import csv
import json
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any


SCHEMA_VERSION = "2026-06-15.historical-skill-name-governance.v1"
PLAN_DATE = "2026-06-15"
GOVERNANCE_SCOPE = "plan-only historical skill-name governance; no file move or deletion"
REFERENCE_PATHS = (
    "layout/skills_structure.csv",
    "layout/skills_master_index.yaml",
    "docs/skill-deprecation.md",
)

LEGACY_MAPPINGS = (
    {
        "legacy_skill": "bm-seo-geo-optimizer",
        "preferred_skill": "seo-geo-optimizer",
        "decision": "archive legacy template after references point to preferred skill",
    },
    {
        "legacy_skill": "cbec-jungle-scout-analyzer",
        "preferred_skill": "cbec-product-data-analyzer",
        "decision": "restore or create preferred generic product-data skill before retiring vendor-bound legacy name",
    },
    {
        "legacy_skill": "scm-inventory-forecast-expert",
        "preferred_skill": "scm-inventory-forecaster",
        "decision": "archive legacy template after references point to preferred skill",
    },
    {
        "legacy_skill": "scm-supplier-evaluation",
        "preferred_skill": "scm-supplier-evaluator",
        "decision": "archive legacy template after references point to preferred skill",
    },
)


@dataclass(frozen=True)
class HistoricalNameIssue:
    severity: str
    code: str
    path: str
    message: str


@dataclass(frozen=True)
class HistoricalNameEntry:
    legacy_skill: str
    preferred_skill: str
    decision: str
    legacy_active: bool
    preferred_active: bool
    legacy_archive_present: bool
    legacy_catalog_references: int
    preferred_catalog_references: int
    reference_paths: list[str]
    governance_status: str
    next_action: str


def load_catalog(root: Path) -> list[dict[str, str]]:
    path = root / "layout" / "skills_structure.csv"
    with path.open(newline="", encoding="utf-8") as csv_file:
        return list(csv.DictReader(csv_file))


def file_mentions(root: Path, needle: str) -> list[str]:
    paths: list[str] = []
    for rel_path in REFERENCE_PATHS:
        path = root / rel_path
        if path.is_file() and needle in path.read_text(encoding="utf-8"):
            paths.append(rel_path)
    return paths


def catalog_reference_count(rows: list[dict[str, str]], skill: str) -> int:
    count = 0
    for row in rows:
        if any(skill in str(value) for value in row.values()):
            count += 1
    return count


def entry_status(
    *,
    legacy_active: bool,
    preferred_active: bool,
    legacy_archive_present: bool,
) -> tuple[str, str]:
    if legacy_active and preferred_active:
        return (
            "pending_archive_after_reference_update",
            "update catalog and related references, then move the legacy skill to archive in a separate migration PR",
        )
    if legacy_active and not preferred_active:
        return (
            "blocked_missing_preferred_skill",
            "restore or create the preferred skill before retiring the legacy active skill",
        )
    if not legacy_active and legacy_archive_present:
        return (
            "archived",
            "keep archive record and ensure active references no longer point to the legacy name",
        )
    return (
        "needs_manual_review",
        "verify whether the legacy skill was deleted, moved, or renamed outside the documented flow",
    )


def build_entry(root: Path, rows: list[dict[str, str]], mapping: dict[str, str]) -> HistoricalNameEntry:
    legacy = mapping["legacy_skill"]
    preferred = mapping["preferred_skill"]
    legacy_active = (root / "skills" / legacy / "SKILL.md").is_file()
    preferred_active = (root / "skills" / preferred / "SKILL.md").is_file()
    legacy_archive_present = any((root / "archive").glob(f"**/{legacy}/SKILL.md"))
    status, next_action = entry_status(
        legacy_active=legacy_active,
        preferred_active=preferred_active,
        legacy_archive_present=legacy_archive_present,
    )
    reference_paths = sorted(set(file_mentions(root, legacy) + file_mentions(root, preferred)))
    return HistoricalNameEntry(
        legacy_skill=legacy,
        preferred_skill=preferred,
        decision=mapping["decision"],
        legacy_active=legacy_active,
        preferred_active=preferred_active,
        legacy_archive_present=legacy_archive_present,
        legacy_catalog_references=catalog_reference_count(rows, legacy),
        preferred_catalog_references=catalog_reference_count(rows, preferred),
        reference_paths=reference_paths,
        governance_status=status,
        next_action=next_action,
    )


def validate_entry(entry: HistoricalNameEntry) -> list[HistoricalNameIssue]:
    issues: list[HistoricalNameIssue] = []
    if not entry.legacy_active and not entry.legacy_archive_present:
        issues.append(
            HistoricalNameIssue(
                severity="error",
                code="HNAME001",
                path=f"skills/{entry.legacy_skill}",
                message="legacy skill is neither active nor archived; provenance is unclear",
            )
        )
    if entry.legacy_skill == entry.preferred_skill:
        issues.append(
            HistoricalNameIssue(
                severity="error",
                code="HNAME002",
                path=f"skills/{entry.legacy_skill}",
                message="legacy and preferred skill names must differ",
            )
        )
    return issues


def build_plan(root: Path) -> dict[str, Any]:
    rows = load_catalog(root)
    entries = [build_entry(root, rows, mapping) for mapping in LEGACY_MAPPINGS]
    issues: list[HistoricalNameIssue] = []
    for entry in entries:
        issues.extend(validate_entry(entry))

    status_counts: dict[str, int] = {}
    for entry in entries:
        status_counts[entry.governance_status] = status_counts.get(entry.governance_status, 0) + 1

    open_action_count = sum(entry.governance_status != "archived" for entry in entries)
    return {
        "schema_version": SCHEMA_VERSION,
        "created": PLAN_DATE,
        "updated": PLAN_DATE,
        "governance_scope": GOVERNANCE_SCOPE,
        "mutation_performed": False,
        "file_move_performed": False,
        "file_delete_performed": False,
        "mapping_count": len(entries),
        "open_action_count": open_action_count,
        "status_counts": dict(sorted(status_counts.items())),
        "blocking_issue_count": len(issues),
        "strict_gate_status": "pass" if not issues else "fail",
        "issues": [asdict(issue) for issue in issues],
        "entries": [asdict(entry) for entry in entries],
    }


def render_markdown(plan: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: 历史 Skill 命名治理预案\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: historical-skill-name-governance\n"
            "status: stable\n"
            f"created: {PLAN_DATE}\n"
            f"updated: {PLAN_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    status_rows = "\n".join(
        f"| `{status}` | {count} |" for status, count in plan["status_counts"].items()
    )
    if not status_rows:
        status_rows = "| none | 0 |"

    entry_rows = "\n".join(
        f"| `{entry['legacy_skill']}` | `{entry['preferred_skill']}` | `{entry['governance_status']}` | {entry['legacy_active']} | {entry['preferred_active']} |"
        for entry in plan["entries"]
    )
    if not entry_rows:
        entry_rows = "| none | none | none | false | false |"

    issue_rows = "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in plan["issues"]
    )
    if not issue_rows:
        issue_rows = "- 未发现历史命名治理预案阻断项。"

    return (
        frontmatter
        + "# 历史 Skill 命名治理预案\n\n"
        + "## 1. 边界\n\n"
        + "本预案只核对历史命名、推荐保留名、活跃目录、归档目录和 catalog 引用。\n\n"
        + "本轮不移动、不删除、不重命名任何 skill，不修改 catalog，不改变 runtime 路由。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Mapping count: {plan['mapping_count']}\n"
        + f"- Open action count: {plan['open_action_count']}\n"
        + f"- Mutation performed: `{plan['mutation_performed']}`\n"
        + f"- File move performed: `{plan['file_move_performed']}`\n"
        + f"- File delete performed: `{plan['file_delete_performed']}`\n"
        + f"- Blocking issues: {plan['blocking_issue_count']}\n"
        + f"- Strict gate status: {plan['strict_gate_status']}\n\n"
        + "## 3. Status Counts\n\n"
        + "| Status | Count |\n"
        + "|---|---:|\n"
        + f"{status_rows}\n\n"
        + "## 4. Mapping Entries\n\n"
        + "| Legacy Skill | Preferred Skill | Status | Legacy Active | Preferred Active |\n"
        + "|---|---|---|---:|---:|\n"
        + f"{entry_rows}\n\n"
        + "## 5. Gate Issues\n\n"
        + f"{issue_rows}\n\n"
        + "## 6. 推荐质量门禁\n\n"
        + "```bash\n"
        + "python3 layout/scripts/plan_historical_skill_name_governance.py --root . --strict\n"
        + "python3 -m pytest tests/layout\n"
        + "```\n\n"
        + "该门禁只验证命名治理计划完整性；不执行归档、删除、移动或 catalog 修改。\n"
    )


def write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output-json", type=Path)
    parser.add_argument("--output-md", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    plan = build_plan(root)
    json_content = json.dumps(plan, ensure_ascii=False, indent=2) + "\n"
    markdown_content = render_markdown(plan, include_frontmatter=args.frontmatter)

    if args.output_json:
        output_json = args.output_json
        if not output_json.is_absolute():
            output_json = root / output_json
        write_text(output_json, json_content)
    if args.output_md:
        output_md = args.output_md
        if not output_md.is_absolute():
            output_md = root / output_md
        write_text(output_md, markdown_content)
    if not args.output_json and not args.output_md:
        print(json_content if args.json else markdown_content, end="")

    if args.strict and plan["blocking_issue_count"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
