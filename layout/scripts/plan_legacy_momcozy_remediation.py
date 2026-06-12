#!/usr/bin/env python3
"""Plan remediation options for legacy Momcozy skill evidence without mutating files."""

import argparse
import csv
import json
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any


PLAN_DATE = "2026-06-11"
ARCHIVE_ROOT = Path("archive/experiments/legacy-momcozy")
PLAN_DATA_PATH = Path(
    "docs/workflows/workflow-legacy-momcozy-remediation-plan-data-stable.json"
)

FRONTMATTER_LABELS = {
    "README.md": ("旧 Momcozy 测试说明", "legacy-momcozy-readme"),
    "scenario-input.md": ("旧 Momcozy 场景输入", "legacy-momcozy-scenario-input"),
    "scenario-output.md": ("旧 Momcozy 场景输出", "legacy-momcozy-scenario-output"),
    "acceptance-checklist.md": (
        "旧 Momcozy 验收清单",
        "legacy-momcozy-acceptance-checklist",
    ),
    "phase-a-summary.md": ("旧 Momcozy Phase A 总结", "legacy-momcozy-phase-a-summary"),
    "phase-a-warnings-triage.md": (
        "旧 Momcozy warnings triage",
        "legacy-momcozy-warnings-triage",
    ),
}


@dataclass(frozen=True)
class FrontmatterPlanEntry:
    skill: str
    path: str
    action: str
    frontmatter: dict[str, str]


@dataclass(frozen=True)
class ArchivePlanEntry:
    skill: str
    source_path: str
    archive_path: str
    file_kind: str


@dataclass(frozen=True)
class SkillRemediationSummary:
    skill: str
    markdown_count: int
    json_count: int
    frontmatter_additions: int
    archive_file_count: int
    archive_target_dir: str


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


def has_frontmatter(path: Path) -> bool:
    frontmatter, _ = split_frontmatter(path.read_text(encoding="utf-8"))
    return bool(frontmatter)


def legacy_momcozy_dir(root: Path, skill: str) -> Path:
    return root / "skills" / skill / "tests" / "momcozy"


def iter_legacy_markdown(root: Path, skill: str) -> list[Path]:
    return sorted(legacy_momcozy_dir(root, skill).glob("*.md"))


def iter_legacy_json(root: Path, skill: str) -> list[Path]:
    return sorted(legacy_momcozy_dir(root, skill).glob("*.json"))


def frontmatter_for(skill: str, filename: str) -> dict[str, str]:
    label, topic = FRONTMATTER_LABELS.get(
        filename,
        (f"旧 Momcozy {filename}", f"legacy-momcozy-{Path(filename).stem}"),
    )
    return {
        "title": f"{skill} {label}",
        "doc_type": "other",
        "module": skill,
        "topic": topic,
        "status": "deprecated",
        "created": PLAN_DATE,
        "updated": PLAN_DATE,
        "owner": "self",
        "source": "human+ai",
    }


def archive_target(skill: str, source_path: Path) -> Path:
    return ARCHIVE_ROOT / skill / source_path.name


def duplicate_values(values: list[str]) -> list[str]:
    seen: set[str] = set()
    duplicates: set[str] = set()
    for value in values:
        if value in seen:
            duplicates.add(value)
        seen.add(value)
    return sorted(duplicates)


def build_plan_integrity(
    frontmatter_entries: list[FrontmatterPlanEntry],
    archive_entries: list[ArchivePlanEntry],
) -> dict[str, Any]:
    frontmatter_paths = [entry.path for entry in frontmatter_entries]
    archive_sources = [entry.source_path for entry in archive_entries]
    archive_targets = [entry.archive_path for entry in archive_entries]

    duplicate_frontmatter_paths = duplicate_values(frontmatter_paths)
    duplicate_archive_sources = duplicate_values(archive_sources)
    duplicate_archive_targets = duplicate_values(archive_targets)

    blocking_issues: list[str] = []
    if duplicate_frontmatter_paths:
        blocking_issues.append("duplicate_frontmatter_paths")
    if duplicate_archive_sources:
        blocking_issues.append("duplicate_archive_sources")
    if duplicate_archive_targets:
        blocking_issues.append("duplicate_archive_targets")

    return {
        "status": "pass" if not blocking_issues else "fail",
        "blocking_issues": blocking_issues,
        "frontmatter_path_count": len(frontmatter_paths),
        "unique_frontmatter_path_count": len(set(frontmatter_paths)),
        "archive_source_path_count": len(archive_sources),
        "unique_archive_source_path_count": len(set(archive_sources)),
        "archive_target_path_count": len(archive_targets),
        "unique_archive_target_path_count": len(set(archive_targets)),
        "duplicate_frontmatter_paths": duplicate_frontmatter_paths,
        "duplicate_archive_sources": duplicate_archive_sources,
        "duplicate_archive_targets": duplicate_archive_targets,
    }


def build_plan(root: Path) -> dict[str, Any]:
    rows = load_catalog(root)
    frontmatter_entries: list[FrontmatterPlanEntry] = []
    archive_entries: list[ArchivePlanEntry] = []
    skill_summaries: list[SkillRemediationSummary] = []

    for row in rows:
        skill = row["name"]
        markdown_paths = iter_legacy_markdown(root, skill)
        json_paths = iter_legacy_json(root, skill)
        if not markdown_paths and not json_paths:
            continue

        frontmatter_additions = 0
        for markdown_path in markdown_paths:
            existing_frontmatter = has_frontmatter(markdown_path)
            if not existing_frontmatter:
                frontmatter_additions += 1
            frontmatter_entries.append(
                FrontmatterPlanEntry(
                    skill=skill,
                    path=markdown_path.relative_to(root).as_posix(),
                    action="add_frontmatter"
                    if not existing_frontmatter
                    else "review_existing_frontmatter",
                    frontmatter=frontmatter_for(skill, markdown_path.name),
                )
            )
            archive_entries.append(
                ArchivePlanEntry(
                    skill=skill,
                    source_path=markdown_path.relative_to(root).as_posix(),
                    archive_path=archive_target(skill, markdown_path).as_posix(),
                    file_kind="markdown",
                )
            )

        for json_path in json_paths:
            archive_entries.append(
                ArchivePlanEntry(
                    skill=skill,
                    source_path=json_path.relative_to(root).as_posix(),
                    archive_path=archive_target(skill, json_path).as_posix(),
                    file_kind="json",
                )
            )

        skill_summaries.append(
            SkillRemediationSummary(
                skill=skill,
                markdown_count=len(markdown_paths),
                json_count=len(json_paths),
                frontmatter_additions=frontmatter_additions,
                archive_file_count=len(markdown_paths) + len(json_paths),
                archive_target_dir=(ARCHIVE_ROOT / skill).as_posix(),
            )
        )

    plan_integrity = build_plan_integrity(frontmatter_entries, archive_entries)

    return {
        "mutation_mode": "plan-only",
        "evidence_grade": "L2-fixture-or-dry-run",
        "confirmation_required_before_mutation": True,
        "machine_readable_plan_path": PLAN_DATA_PATH.as_posix(),
        "total_legacy_skills": len(skill_summaries),
        "markdown_file_count": sum(summary.markdown_count for summary in skill_summaries),
        "json_file_count": sum(summary.json_count for summary in skill_summaries),
        "frontmatter_addition_count": sum(
            summary.frontmatter_additions for summary in skill_summaries
        ),
        "archive_file_count": len(archive_entries),
        "path_b": {
            "name": "bulk_frontmatter_addition",
            "status": "planned_not_executed",
            "entry_count": len(frontmatter_entries),
            "entries": [asdict(entry) for entry in frontmatter_entries],
        },
        "path_c": {
            "name": "archive_migration_mapping",
            "status": "planned_not_executed",
            "entry_count": len(archive_entries),
            "entries": [asdict(entry) for entry in archive_entries],
        },
        "plan_integrity": plan_integrity,
        "skills": [asdict(summary) for summary in skill_summaries],
    }


def render_markdown(plan: dict[str, Any], *, include_frontmatter: bool) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: 旧 Momcozy 债务清偿预案\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: legacy-momcozy-remediation-plan\n"
            "status: stable\n"
            f"created: {PLAN_DATE}\n"
            f"updated: {PLAN_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    skill_rows = "\n".join(
        "| `{skill}` | {markdown_count} | {json_count} | {frontmatter_additions} | {archive_file_count} | `{archive_target_dir}` |".format(
            **summary
        )
        for summary in plan["skills"]
    )
    if not skill_rows:
        skill_rows = "| none | 0 | 0 | 0 | 0 | `none` |"

    frontmatter_samples = "\n".join(
        "- `{path}` -> status `{status}`, topic `{topic}`".format(
            path=entry["path"],
            status=entry["frontmatter"]["status"],
            topic=entry["frontmatter"]["topic"],
        )
        for entry in plan["path_b"]["entries"][:12]
    )
    if not frontmatter_samples:
        frontmatter_samples = "- none"

    archive_samples = "\n".join(
        "- `{source_path}` -> `{archive_path}`".format(**entry)
        for entry in plan["path_c"]["entries"][:12]
    )
    if not archive_samples:
        archive_samples = "- none"

    return (
        frontmatter
        + "# 旧 Momcozy 债务清偿预案\n\n"
        + "## 1. 证据边界\n\n"
        + "本预案由 `layout/scripts/plan_legacy_momcozy_remediation.py` 读取本地仓库生成。\n\n"
        + f"证据等级：`{plan['evidence_grade']}`。\n\n"
        + f"变更模式：`{plan['mutation_mode']}`。本预案只生成清单，不批量补 frontmatter，不移动文件，不删除旧证据。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Legacy skills: {plan['total_legacy_skills']}\n"
        + f"- Legacy markdown files: {plan['markdown_file_count']}\n"
        + f"- Legacy JSON files: {plan['json_file_count']}\n"
        + f"- Path B frontmatter additions: {plan['frontmatter_addition_count']}\n"
        + f"- Path C archive file mappings: {plan['archive_file_count']}\n"
        + f"- Confirmation required before mutation: {plan['confirmation_required_before_mutation']}\n\n"
        + "## 3. 机器可读数据资产\n\n"
        + f"完整 Path B / Path C 清单应写入 `{plan['machine_readable_plan_path']}`。\n\n"
        + f"- Plan integrity status: {plan['plan_integrity']['status']}\n"
        + f"- Frontmatter paths: {plan['plan_integrity']['frontmatter_path_count']}\n"
        + f"- Unique frontmatter paths: {plan['plan_integrity']['unique_frontmatter_path_count']}\n"
        + f"- Archive source paths: {plan['plan_integrity']['archive_source_path_count']}\n"
        + f"- Unique archive source paths: {plan['plan_integrity']['unique_archive_source_path_count']}\n"
        + f"- Archive target paths: {plan['plan_integrity']['archive_target_path_count']}\n"
        + f"- Unique archive target paths: {plan['plan_integrity']['unique_archive_target_path_count']}\n\n"
        + "## 4. Path B：最小 Frontmatter 补齐预案\n\n"
        + "目标：保持 69 个旧 `tests/momcozy` 目录原位不变，只为旧 Markdown 补最小 YAML frontmatter。\n\n"
        + "默认元信息策略：`status=deprecated`，`doc_type=other`，`source=human+ai`，`created/updated=2026-06-11`。\n\n"
        + "样例清单：\n\n"
        + f"{frontmatter_samples}\n\n"
        + "执行前门禁：必须先备份 414 个 Markdown 文件，并再次运行文档债务审计确认 `blocking_issue_count=0`。\n\n"
        + "## 5. Path C：归档迁移映射预案\n\n"
        + f"目标：将旧证据迁入 `{ARCHIVE_ROOT.as_posix()}/{{skill}}/`，并在确认后保留迁移映射。\n\n"
        + "样例映射：\n\n"
        + f"{archive_samples}\n\n"
        + "执行前门禁：必须先生成完整 JSON 映射，确认所有目标路径不冲突，并单独确认批量迁移。\n\n"
        + "## 6. Skill 级汇总\n\n"
        + "| Skill | MD | JSON | Frontmatter Additions | Archive Files | Archive Target Dir |\n"
        + "|---|---:|---:|---:|---:|---|\n"
        + f"{skill_rows}\n\n"
        + "## 7. 结论\n\n"
        + "当前推荐保持 Path A：原位保留并持续审计。Path B 和 Path C 已具备可执行前清单，但仍属于批量编辑或路径迁移，必须在用户单独确认后执行。\n"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output", type=Path)
    args = parser.parse_args()

    plan = build_plan(args.root)
    if args.json:
        output = json.dumps(plan, ensure_ascii=False, indent=2) + "\n"
    else:
        output = render_markdown(plan, include_frontmatter=args.frontmatter)

    if args.output:
        args.output.write_text(output, encoding="utf-8")
    else:
        print(output, end="")


if __name__ == "__main__":
    main()
