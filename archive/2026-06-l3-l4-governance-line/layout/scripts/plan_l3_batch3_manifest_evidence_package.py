#!/usr/bin/env python3
"""Plan Batch 3 manifest-backed repository-local evidence packages."""

import argparse
import json
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Optional


SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import plan_l3_batch3_candidate_strategy as batch3_strategy  # noqa: E402
import run_l3_batch3_manifest_intake_dry_run as intake_dry_run  # noqa: E402
import validate_l3_batch3_user_export_manifest as manifest_validator  # noqa: E402


PLAN_SCHEMA_VERSION = "2026-06-13.l3-batch3-manifest-evidence-package-plan.v1"
PLAN_DATE = "2026-06-13"
PLAN_ID = "l3-batch3-manifest-backed-evidence-package-plan"
PLAN_MODE = "plan-only"
CURRENT_EVIDENCE_GRADE = batch3_strategy.CURRENT_EVIDENCE_GRADE
TARGET_EVIDENCE_GRADE = batch3_strategy.TARGET_EVIDENCE_GRADE
EVIDENCE_GRADE_SCOPE = "repository-local manifest and redacted export artifacts only"
PACKAGE_CONTENT_POLICY = "manifest-only; source file contents are not embedded"


@dataclass(frozen=True)
class ManifestPackagePlanIssue:
    severity: str
    code: str
    path: str
    message: str


@dataclass(frozen=True)
class ManifestPackageCandidate:
    skill: str
    source_type: str
    manifest_path: str
    referenced_redacted_export_path: str
    package_readiness: str
    current_evidence_grade: str
    target_evidence_grade_after_package_collection: str
    evidence_grade_scope_after_collection: str
    package_content_policy: str
    required_package_artifacts: list[str]
    future_checksum_targets: list[str]
    prohibited_actions: list[str]
    required_preconditions: list[str]


def rel(path: Path, root: Path) -> str:
    try:
        return path.resolve().relative_to(root.resolve()).as_posix()
    except ValueError:
        return path.as_posix()


def resolve_path(root: Path, path: str) -> Path:
    manifest_path = Path(path)
    if manifest_path.is_absolute():
        return manifest_path
    return root / manifest_path


def add_issue(
    issues: list[ManifestPackagePlanIssue],
    *,
    code: str,
    path: str,
    message: str,
) -> None:
    issues.append(
        ManifestPackagePlanIssue(
            severity="error",
            code=code,
            path=path,
            message=message,
        )
    )


def load_json_object(path: Path) -> Optional[dict[str, Any]]:
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None
    if not isinstance(payload, dict):
        return None
    return payload


def slug_source_type(source_type: str) -> str:
    return source_type.replace("_", "-")


def validator_report_paths(skill: str, source_type: str) -> tuple[str, str]:
    source_slug = slug_source_type(source_type)
    base = f"docs/workflows/workflow-l3-batch3-user-export-manifest-{skill}-{source_slug}-validator"
    return f"{base}-data-stable.json", f"{base}-stable.md"


def build_required_package_artifacts(
    *,
    manifest_path: str,
    skill: str,
    source_type: str,
) -> list[str]:
    validator_json, validator_md = validator_report_paths(skill, source_type)
    return [
        manifest_path,
        validator_json,
        validator_md,
        "docs/workflows/workflow-l3-batch3-manifest-intake-dry-run-data-stable.json",
        "docs/workflows/workflow-l3-batch3-manifest-intake-dry-run-stable.md",
        "docs/workflows/workflow-l3-batch3-candidate-strategy-data-stable.json",
    ]


def build_candidate(
    root: Path,
    manifest_report: dict[str, Any],
) -> tuple[Optional[ManifestPackageCandidate], list[ManifestPackagePlanIssue]]:
    issues: list[ManifestPackagePlanIssue] = []
    manifest_path = manifest_report["manifest_path"]
    resolved_manifest_path = resolve_path(root, manifest_path)
    manifest = load_json_object(resolved_manifest_path)
    if manifest is None:
        add_issue(
            issues,
            code="B3PKGPLAN004",
            path=manifest_path,
            message="manifest JSON could not be loaded for package planning",
        )
        return None, issues

    skill = str(manifest.get("skill", ""))
    source_type = str(manifest.get("source_type", ""))
    source_file_path = str(manifest.get("source_file_path", ""))
    required_artifacts = build_required_package_artifacts(
        manifest_path=manifest_path,
        skill=skill,
        source_type=source_type,
    )
    return (
        ManifestPackageCandidate(
            skill=skill,
            source_type=source_type,
            manifest_path=manifest_path,
            referenced_redacted_export_path=source_file_path,
            package_readiness="ready_for_package_collection_after_explicit_confirmation",
            current_evidence_grade=CURRENT_EVIDENCE_GRADE,
            target_evidence_grade_after_package_collection=TARGET_EVIDENCE_GRADE,
            evidence_grade_scope_after_collection=EVIDENCE_GRADE_SCOPE,
            package_content_policy=PACKAGE_CONTENT_POLICY,
            required_package_artifacts=required_artifacts,
            future_checksum_targets=[
                manifest_path,
                source_file_path,
                *required_artifacts[1:],
            ],
            prohibited_actions=[
                "no external system connection",
                "no platform account login",
                "no production database query",
                "no file movement during planning",
                "no archive during planning",
                "no source file content embedding",
                "no live side effect",
            ],
            required_preconditions=[
                "manifest intake dry-run strict gate is pass",
                "manifest validator strict gate is pass",
                "explicit user confirmation is required before package collection",
                "redacted export snapshot remains local and read-only",
                "future package records checksum and size without embedding source file content",
            ],
        ),
        [],
    )


def build_plan(
    root: Path,
    *,
    manifest_glob: str = intake_dry_run.DEFAULT_MANIFEST_GLOB,
    fail_on_empty: bool = False,
) -> dict[str, Any]:
    root = root.resolve()
    issues: list[ManifestPackagePlanIssue] = []
    intake_report = intake_dry_run.build_report(
        root,
        manifest_glob=manifest_glob,
        fail_on_empty=fail_on_empty,
    )
    candidates: list[ManifestPackageCandidate] = []

    if intake_report["strict_gate_status"] != "pass":
        add_issue(
            issues,
            code="B3PKGPLAN001",
            path="docs/workflows/workflow-l3-batch3-manifest-intake-dry-run-data-stable.json",
            message="manifest intake dry-run must pass before package planning",
        )

    for manifest_report in intake_report["manifest_reports"]:
        if manifest_report["strict_gate_status"] != "pass":
            add_issue(
                issues,
                code="B3PKGPLAN002",
                path=manifest_report["manifest_path"],
                message="only strict-pass manifests can enter package planning",
            )
            continue
        if manifest_report["manifest_template_mode"] is True:
            add_issue(
                issues,
                code="B3PKGPLAN003",
                path=manifest_report["manifest_path"],
                message="template manifests cannot enter package planning",
            )
            continue
        candidate, candidate_issues = build_candidate(root, manifest_report)
        issues.extend(candidate_issues)
        if candidate is not None:
            candidates.append(candidate)

    return {
        "schema_version": PLAN_SCHEMA_VERSION,
        "created": PLAN_DATE,
        "updated": PLAN_DATE,
        "plan_id": PLAN_ID,
        "plan_mode": PLAN_MODE,
        "current_evidence_grade": CURRENT_EVIDENCE_GRADE,
        "target_evidence_grade_after_package_collection": TARGET_EVIDENCE_GRADE,
        "evidence_grade_scope_after_collection": EVIDENCE_GRADE_SCOPE,
        "package_content_policy": PACKAGE_CONTENT_POLICY,
        "manifest_glob": manifest_glob,
        "empty_queue_allowed": not fail_on_empty,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "source_file_content_read": False,
        "source_file_content_embedded": False,
        "file_move_performed": False,
        "archive_performed": False,
        "package_generation_performed": False,
        "evidence_grade_promoted": False,
        "intake_dry_run_status": intake_report["strict_gate_status"],
        "intake_manifest_count": intake_report["manifest_count"],
        "valid_manifest_count": intake_report["valid_manifest_count"],
        "failed_manifest_count": intake_report["failed_manifest_count"],
        "package_candidate_count": len(candidates),
        "blocking_issue_count": len(issues),
        "strict_gate_status": "pass" if not issues else "fail",
        "issues": [asdict(issue) for issue in issues],
        "package_candidates": [asdict(candidate) for candidate in candidates],
    }


def render_candidate_rows(candidates: list[dict[str, Any]]) -> str:
    if not candidates:
        return "| none | none | none | none |"
    return "\n".join(
        "| `{skill}` | `{source_type}` | `{manifest_path}` | `{readiness}` |".format(
            skill=candidate["skill"],
            source_type=candidate["source_type"],
            manifest_path=candidate["manifest_path"],
            readiness=candidate["package_readiness"],
        )
        for candidate in candidates
    )


def render_issue_rows(issues: list[dict[str, Any]]) -> str:
    if not issues:
        return "- 未发现 Batch 3 manifest evidence package 预案阻断项。"
    return "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in issues
    )


def render_markdown(plan: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: L3 Batch 3 Manifest Evidence Package 预案\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: l3-batch3-manifest-evidence-package-plan\n"
            "status: stable\n"
            f"created: {PLAN_DATE}\n"
            f"updated: {PLAN_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    return (
        frontmatter
        + "# L3 Batch 3 Manifest Evidence Package 预案\n\n"
        + "## 1. 证据边界\n\n"
        + "本预案由 `layout/scripts/plan_l3_batch3_manifest_evidence_package.py` 生成。\n\n"
        + f"当前证据等级：`{plan['current_evidence_grade']}`。\n\n"
        + "本预案只定义 manifest dry-run 通过后如何进入 repository-local evidence package collection；不生成 evidence package，不移动 incoming 文件，不归档，不读取导出正文，不连接外部系统，不证明生产读取、客户授权或 live side effect。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Plan ID: `{plan['plan_id']}`\n"
        + f"- Plan mode: `{plan['plan_mode']}`\n"
        + f"- Manifest glob: `{plan['manifest_glob']}`\n"
        + f"- Intake dry-run status: `{plan['intake_dry_run_status']}`\n"
        + f"- Intake manifest count: {plan['intake_manifest_count']}\n"
        + f"- Valid manifests: {plan['valid_manifest_count']}\n"
        + f"- Failed manifests: {plan['failed_manifest_count']}\n"
        + f"- Package candidates: {plan['package_candidate_count']}\n"
        + f"- Source file content read: `{plan['source_file_content_read']}`\n"
        + f"- Source file content embedded: `{plan['source_file_content_embedded']}`\n"
        + f"- File move performed: `{plan['file_move_performed']}`\n"
        + f"- Archive performed: `{plan['archive_performed']}`\n"
        + f"- Package generation performed: `{plan['package_generation_performed']}`\n"
        + f"- Evidence grade promoted: `{plan['evidence_grade_promoted']}`\n"
        + f"- Network access required: `{plan['network_access_required']}`\n"
        + f"- External system read performed: `{plan['external_system_read_performed']}`\n"
        + f"- Live side effect performed: `{plan['live_side_effect_performed']}`\n"
        + f"- Blocking issues: {plan['blocking_issue_count']}\n"
        + f"- Strict gate status: {plan['strict_gate_status']}\n\n"
        + "## 3. Package Candidates\n\n"
        + "| Skill | Source Type | Manifest | Readiness |\n"
        + "|---|---|---|---|\n"
        + f"{render_candidate_rows(plan['package_candidates'])}\n\n"
        + "## 4. 后续 Package Collection 前置条件\n\n"
        + "- manifest intake dry-run 必须为 `pass`。\n"
        + "- manifest validator 必须为 `pass`。\n"
        + "- 需要用户显式确认进入 package collection。\n"
        + "- package collector 只能读取本地已脱敏 artifact，记录 checksum、size 和 provenance，不嵌入正文。\n"
        + "- 仍不得声明外部系统读取、客户授权、live side effect 或 L4 证据。\n\n"
        + "## 5. Gate Issues\n\n"
        + f"{render_issue_rows(plan['issues'])}\n"
    )


def write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--manifest-glob", default=intake_dry_run.DEFAULT_MANIFEST_GLOB)
    parser.add_argument("--fail-on-empty", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output-json", type=Path)
    parser.add_argument("--output-md", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    plan = build_plan(
        root,
        manifest_glob=args.manifest_glob,
        fail_on_empty=args.fail_on_empty,
    )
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
        print(markdown_content, end="")

    if args.strict and plan["blocking_issue_count"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
