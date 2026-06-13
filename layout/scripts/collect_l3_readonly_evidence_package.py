#!/usr/bin/env python3
"""Collect repository-local L3 read-only evidence manifests."""

import argparse
import hashlib
import json
import subprocess
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Optional


SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import plan_l3_readonly_evidence_collection as collection_plan  # noqa: E402


PACKAGE_SCHEMA_VERSION = "2026-06-13.readonly-evidence-package.v1"
PACKAGE_DATE = "2026-06-13"
COLLECTOR = "codex"
EVIDENCE_GRADE = "L3-production-read-only"
EVIDENCE_GRADE_SCOPE = "repository-local artifacts only"


@dataclass(frozen=True)
class EvidencePackageIssue:
    severity: str
    code: str
    path: str
    message: str


@dataclass(frozen=True)
class EvidenceArtifact:
    skill: str
    source_path: str
    evidence_type: str
    collected_at: str
    collector: str
    repository_commit: str
    sha256: str
    size_bytes: int
    source_scope: str
    side_effect_confirmed_false: bool
    evidence_grade_label: str


@dataclass(frozen=True)
class SkillEvidencePackage:
    skill: str
    evidence_grade_label: str
    evidence_grade_scope: str
    required_artifact_count: int
    optional_artifact_count: int
    artifact_count: int
    side_effect_confirmed_false: bool
    artifacts: list[EvidenceArtifact]


def rel(path: Path, root: Path) -> str:
    return path.relative_to(root).as_posix()


def repository_commit(root: Path) -> str:
    return subprocess.check_output(
        ["git", "rev-parse", "HEAD"],
        cwd=root,
        text=True,
    ).strip()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as file_obj:
        for chunk in iter(lambda: file_obj.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def evidence_type_for(path: str) -> str:
    if path.endswith("/SKILL.md"):
        return "skill_instruction"
    if path.endswith("golden-fixture.json"):
        return "golden_fixture_contract"
    if path.endswith("validation.json"):
        return "case_validation_gate"
    if path.endswith("scenario-output.md"):
        return "scenario_output_fixture"
    if path.endswith("/README.md"):
        return "skill_readme"
    if path.endswith(".skill-meta/manifest.yaml"):
        return "skill_manifest"
    if "success-case" in path and path.endswith(".md"):
        return "success_case_doc"
    if "/tests/test_" in path and path.endswith(".py"):
        return "case_regression_test"
    if "/references/" in path and path.endswith(".md"):
        return "skill_reference"
    if path == "layout/skills_structure.csv":
        return "layout_catalog"
    if path == "layout/skills_master_index.yaml":
        return "layout_master_index"
    return "local_repository_artifact"


def package_title(batch_id: str) -> str:
    if batch_id == collection_plan.BATCH2_ID:
        return "L3 本地只读证据包 Batch 2"
    return "L3 本地只读证据包 Batch 1"


def package_topic(batch_id: str) -> str:
    if batch_id == collection_plan.BATCH2_ID:
        return "l3-readonly-evidence-package-batch2"
    return "l3-readonly-evidence-package-batch1"


def package_json_report_path(batch_id: str) -> str:
    if batch_id == collection_plan.BATCH2_ID:
        return "docs/workflows/workflow-l3-readonly-evidence-package-batch2-data-stable.json"
    return "docs/workflows/workflow-l3-readonly-evidence-package-batch1-data-stable.json"


def package_markdown_report_path(batch_id: str) -> str:
    if batch_id == collection_plan.BATCH2_ID:
        return "docs/workflows/workflow-l3-readonly-evidence-package-batch2-stable.md"
    return "docs/workflows/workflow-l3-readonly-evidence-package-batch1-stable.md"


def batch_number_label(batch_id: str) -> str:
    if batch_id == collection_plan.BATCH2_ID:
        return "Batch 2"
    return "Batch 1"


def package_scope_note(batch_id: str) -> str:
    if batch_id == collection_plan.BATCH2_ID:
        return (
            "本证据包执行 Batch 2 采集清单中的非 `kee-/lute-skills-` 本地只读候选；"
            "只读取 repository-local artifacts，不读取用户提供的平台导出、生产账号、客户数据或外部系统。"
        )
    return "本证据包执行 Batch 1 采集清单中的本地知识工程/Skill 治理对象。"


def collect_artifact(
    root: Path,
    *,
    skill: str,
    source_path: str,
    source_scope: str,
    commit: str,
) -> EvidenceArtifact:
    absolute_path = root / source_path
    return EvidenceArtifact(
        skill=skill,
        source_path=source_path,
        evidence_type=evidence_type_for(source_path),
        collected_at=PACKAGE_DATE,
        collector=COLLECTOR,
        repository_commit=commit,
        sha256=sha256_file(absolute_path),
        size_bytes=absolute_path.stat().st_size,
        source_scope=source_scope,
        side_effect_confirmed_false=True,
        evidence_grade_label=EVIDENCE_GRADE,
    )


def collect_skill_package(
    root: Path,
    plan_entry: dict[str, Any],
    *,
    commit: str,
) -> tuple[Optional[SkillEvidencePackage], list[EvidencePackageIssue]]:
    issues: list[EvidencePackageIssue] = []
    artifacts: list[EvidenceArtifact] = []
    skill = plan_entry["skill"]

    required_paths = list(plan_entry["required_source_paths"])
    optional_paths = list(plan_entry["optional_source_paths"])

    for source_path in required_paths:
        absolute_path = root / source_path
        if not absolute_path.is_file():
            issues.append(
                EvidencePackageIssue(
                    severity="error",
                    code="L3PKG002",
                    path=source_path,
                    message="missing required evidence artifact",
                )
            )
            continue
        artifacts.append(
            collect_artifact(
                root,
                skill=skill,
                source_path=source_path,
                source_scope="required",
                commit=commit,
            )
        )

    for source_path in optional_paths:
        absolute_path = root / source_path
        if not absolute_path.is_file():
            continue
        artifacts.append(
            collect_artifact(
                root,
                skill=skill,
                source_path=source_path,
                source_scope="optional",
                commit=commit,
            )
        )

    if issues:
        return None, issues

    unique_artifacts = list({artifact.source_path: artifact for artifact in artifacts}.values())
    return (
        SkillEvidencePackage(
            skill=skill,
            evidence_grade_label=EVIDENCE_GRADE,
            evidence_grade_scope=EVIDENCE_GRADE_SCOPE,
            required_artifact_count=sum(
                1 for artifact in unique_artifacts if artifact.source_scope == "required"
            ),
            optional_artifact_count=sum(
                1 for artifact in unique_artifacts if artifact.source_scope == "optional"
            ),
            artifact_count=len(unique_artifacts),
            side_effect_confirmed_false=True,
            artifacts=unique_artifacts,
        ),
        [],
    )


def build_package(
    root: Path,
    *,
    batch_size: int = collection_plan.DEFAULT_BATCH_SIZE,
    batch_id: str = collection_plan.DEFAULT_BATCH_ID,
) -> dict[str, Any]:
    plan = collection_plan.build_plan(
        root,
        batch_size=batch_size,
        batch_id=batch_id,
    )
    issues: list[EvidencePackageIssue] = []
    if plan["blocking_issue_count"] > 0:
        issues.append(
            EvidencePackageIssue(
                severity="error",
                code="L3PKG001",
                path="layout/scripts/plan_l3_readonly_evidence_collection.py",
                message="source collection plan has blocking issues",
            )
        )

    commit = repository_commit(root)
    skill_packages: list[SkillEvidencePackage] = []
    if not issues:
        for entry in plan["entries"]:
            skill_package, package_issues = collect_skill_package(
                root,
                entry,
                commit=commit,
            )
            issues.extend(package_issues)
            if skill_package is not None:
                skill_packages.append(skill_package)

    artifact_count = sum(package.artifact_count for package in skill_packages)
    required_artifact_count = sum(
        package.required_artifact_count for package in skill_packages
    )
    optional_artifact_count = sum(
        package.optional_artifact_count for package in skill_packages
    )

    return {
        "schema_version": PACKAGE_SCHEMA_VERSION,
        "created": PACKAGE_DATE,
        "updated": PACKAGE_DATE,
        "batch_id": plan["batch_id"],
        "source_plan_schema_version": plan["schema_version"],
        "current_evidence_grade_before_collection": collection_plan.CURRENT_EVIDENCE_GRADE,
        "evidence_grade": EVIDENCE_GRADE,
        "evidence_grade_scope": EVIDENCE_GRADE_SCOPE,
        "collector": COLLECTOR,
        "repository_commit": commit,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "package_content_policy": "manifest-only; source file contents are not embedded",
        "selected_skill_count": len(skill_packages),
        "artifact_count": artifact_count,
        "required_artifact_count": required_artifact_count,
        "optional_artifact_count": optional_artifact_count,
        "blocking_issue_count": len(issues),
        "strict_gate_status": "pass" if not issues else "fail",
        "issues": [asdict(issue) for issue in issues],
        "skill_packages": [
            {
                **asdict(package),
                "artifacts": [asdict(artifact) for artifact in package.artifacts],
            }
            for package in skill_packages
        ],
    }


def render_markdown(package: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    batch_id = package.get("batch_id", collection_plan.DEFAULT_BATCH_ID)
    title = package_title(batch_id)
    topic = package_topic(batch_id)
    number_label = batch_number_label(batch_id)
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            f"title: {title}\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            f"topic: {topic}\n"
            "status: stable\n"
            f"created: {PACKAGE_DATE}\n"
            f"updated: {PACKAGE_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    package_rows = "\n".join(
        f"| `{item['skill']}` | {item['artifact_count']} | {item['required_artifact_count']} | {item['optional_artifact_count']} | `{item['evidence_grade_label']}` |"
        for item in package["skill_packages"]
    )
    if not package_rows:
        package_rows = "| none | 0 | 0 | 0 | `none` |"

    issue_rows = "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in package["issues"]
    )
    if not issue_rows:
        issue_rows = "- 未发现本地只读证据包阻断项。"

    return (
        frontmatter
        + f"# {title}\n\n"
        + "## 1. 证据边界\n\n"
        + "本证据包由 `layout/scripts/collect_l3_readonly_evidence_package.py` 读取仓库本地文件生成。\n\n"
        + f"证据等级：`{package['evidence_grade']}`，范围：`{package['evidence_grade_scope']}`。\n\n"
        + f"{package_scope_note(batch_id)}本证据包只证明列出的 repository-local artifacts 在指定 commit 下可读且 checksum 可复核；不证明外部生产系统、客户数据、平台账号、审批授权或 live side effect。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Batch ID: `{batch_id}`\n"
        + f"- Repository commit: `{package['repository_commit']}`\n"
        + f"- Selected skills: {package['selected_skill_count']}\n"
        + f"- Artifact count: {package['artifact_count']}\n"
        + f"- Required artifacts: {package['required_artifact_count']}\n"
        + f"- Optional artifacts: {package['optional_artifact_count']}\n"
        + f"- Network access required: `{package['network_access_required']}`\n"
        + f"- External system read performed: `{package['external_system_read_performed']}`\n"
        + f"- Live side effect performed: `{package['live_side_effect_performed']}`\n"
        + f"- Package content policy: `{package['package_content_policy']}`\n"
        + f"- Blocking issues: {package['blocking_issue_count']}\n"
        + f"- Strict gate status: {package['strict_gate_status']}\n\n"
        + f"## 3. {number_label} Skill Packages\n\n"
        + "| Skill | Artifacts | Required | Optional | Evidence Grade |\n"
        + "|---|---:|---:|---:|---|\n"
        + f"{package_rows}\n\n"
        + "## 4. Gate Issues\n\n"
        + f"{issue_rows}\n\n"
        + "## 5. 推荐质量门禁\n\n"
        + "```bash\n"
        + "python3 layout/scripts/validate_l3_readonly_evidence_package.py "
        + f"--root . --package {package_json_report_path(batch_id)} "
        + f"--package-md {package_markdown_report_path(batch_id)} --strict\n"
        + f"python3 layout/scripts/collect_l3_readonly_evidence_package.py --root . --batch-id {batch_id} --strict\n"
        + f"python3 layout/scripts/plan_l3_readonly_evidence_collection.py --root . --batch-id {batch_id} --strict\n"
        + "python3 -m pytest tests/layout\n"
        + "```\n\n"
        + "该门禁只验证 repository-local read-only evidence package；不授权任何外部读取或 live action。\n"
    )


def write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument(
        "--batch-id",
        choices=collection_plan.SUPPORTED_BATCH_IDS,
        default=collection_plan.DEFAULT_BATCH_ID,
    )
    parser.add_argument("--batch-size", type=int, default=collection_plan.DEFAULT_BATCH_SIZE)
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output-json", type=Path)
    parser.add_argument("--output-md", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    package = build_package(root, batch_size=args.batch_size, batch_id=args.batch_id)
    json_content = json.dumps(package, ensure_ascii=False, indent=2) + "\n"
    markdown_content = render_markdown(package, include_frontmatter=args.frontmatter)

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
        if args.json:
            print(json_content, end="")
        else:
            print(markdown_content, end="")

    if args.strict and package["blocking_issue_count"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
