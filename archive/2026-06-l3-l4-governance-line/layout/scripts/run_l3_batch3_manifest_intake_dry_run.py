#!/usr/bin/env python3
"""Run a dry-run intake pass over Batch 3 user-provided manifest files."""

import argparse
import json
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any


SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import build_l3_batch3_manifest_preflight_sop as preflight_sop  # noqa: E402
import plan_l3_batch3_candidate_strategy as batch3_strategy  # noqa: E402
import validate_l3_batch3_user_export_manifest as manifest_validator  # noqa: E402


DRY_RUN_SCHEMA_VERSION = "2026-06-13.l3-batch3-manifest-intake-dry-run.v1"
DRY_RUN_DATE = "2026-06-13"
INTAKE_MODE = "dry-run"
INTAKE_SCOPE = "tmp manifest JSON validation only; no file movement or source file read"
DEFAULT_MANIFEST_GLOB = "tmp/outputs/tmp-user-provided-manifest-*.json"
EVIDENCE_GRADE = batch3_strategy.CURRENT_EVIDENCE_GRADE
TARGET_EVIDENCE_GRADE = batch3_strategy.TARGET_EVIDENCE_GRADE


@dataclass(frozen=True)
class ManifestIntakeIssue:
    severity: str
    code: str
    path: str
    message: str


def rel(path: Path, root: Path) -> str:
    try:
        return path.resolve().relative_to(root.resolve()).as_posix()
    except ValueError:
        return path.as_posix()


def add_issue(
    issues: list[ManifestIntakeIssue],
    *,
    code: str,
    path: str,
    message: str,
) -> None:
    issues.append(
        ManifestIntakeIssue(
            severity="error",
            code=code,
            path=path,
            message=message,
        )
    )


def discover_manifest_paths(root: Path, manifest_glob: str) -> list[Path]:
    return sorted(path for path in root.glob(manifest_glob) if path.is_file())


def manifest_summary(report: dict[str, Any]) -> dict[str, Any]:
    return {
        "manifest_path": report["validated_manifest_path"],
        "validation_mode": report["validation_mode"],
        "manifest_template_mode": report["manifest_template_mode"],
        "manifest_skill": report["manifest_skill"],
        "manifest_source_type": report["manifest_source_type"],
        "candidate_pool_match": report["candidate_pool_match"],
        "source_type_allowed_for_skill": report["source_type_allowed_for_skill"],
        "source_file_content_read": report["source_file_content_read"],
        "network_access_required": report["network_access_required"],
        "external_system_read_performed": report["external_system_read_performed"],
        "live_side_effect_performed": report["live_side_effect_performed"],
        "blocking_issue_count": report["blocking_issue_count"],
        "strict_gate_status": report["strict_gate_status"],
        "issues": report["issues"],
    }


def build_audit_commands(manifest_glob: str, fail_on_empty: bool) -> list[str]:
    fail_on_empty_flag = " --fail-on-empty" if fail_on_empty else ""
    return [
        (
            "python3 layout/scripts/run_l3_batch3_manifest_intake_dry_run.py "
            f"--root . --manifest-glob '{manifest_glob}'{fail_on_empty_flag} --strict"
        ),
        "python3 layout/scripts/build_l3_batch3_manifest_preflight_sop.py --root . --strict",
        "python3 -m pytest tests/layout -k 'batch3_user_export_manifest or manifest_intake_dry_run'",
    ]


def build_report(
    root: Path,
    *,
    manifest_glob: str = DEFAULT_MANIFEST_GLOB,
    fail_on_empty: bool = False,
) -> dict[str, Any]:
    root = root.resolve()
    issues: list[ManifestIntakeIssue] = []
    sop = preflight_sop.build_sop(root)
    manifest_paths = discover_manifest_paths(root, manifest_glob)
    manifest_reports = [
        manifest_validator.build_report(root, manifest_path=manifest_path)
        for manifest_path in manifest_paths
    ]
    manifest_summaries = [manifest_summary(report) for report in manifest_reports]

    if sop["strict_gate_status"] != "pass":
        add_issue(
            issues,
            code="B3INTAKE001",
            path="docs/workflows/workflow-l3-batch3-manifest-preflight-sop-data-stable.json",
            message="manifest preflight SOP must pass before dry-run intake",
        )
    if fail_on_empty and not manifest_paths:
        add_issue(
            issues,
            code="B3INTAKE002",
            path=manifest_glob,
            message="no manifest files matched manifest_glob while fail_on_empty is enabled",
        )

    for summary in manifest_summaries:
        if summary["strict_gate_status"] != "pass":
            add_issue(
                issues,
                code="B3INTAKE003",
                path=summary["manifest_path"],
                message=(
                    "manifest validator failed with "
                    f"{summary['blocking_issue_count']} blocking issue(s)"
                ),
            )

    manifest_issue_count = sum(summary["blocking_issue_count"] for summary in manifest_summaries)
    return {
        "schema_version": DRY_RUN_SCHEMA_VERSION,
        "created": DRY_RUN_DATE,
        "updated": DRY_RUN_DATE,
        "intake_mode": INTAKE_MODE,
        "intake_scope": INTAKE_SCOPE,
        "evidence_grade": EVIDENCE_GRADE,
        "target_evidence_grade_after_validation": TARGET_EVIDENCE_GRADE,
        "manifest_glob": manifest_glob,
        "empty_queue_allowed": not fail_on_empty,
        "fail_on_empty": fail_on_empty,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "source_file_content_read": False,
        "file_move_performed": False,
        "archive_performed": False,
        "evidence_grade_promoted": False,
        "output_policy": "report-only; no file movement, no archive, no evidence promotion",
        "preflight_sop_status": sop["strict_gate_status"],
        "manifest_count": len(manifest_summaries),
        "valid_manifest_count": sum(
            summary["strict_gate_status"] == "pass" for summary in manifest_summaries
        ),
        "failed_manifest_count": sum(
            summary["strict_gate_status"] != "pass" for summary in manifest_summaries
        ),
        "manifest_validator_issue_count": manifest_issue_count,
        "blocking_issue_count": len(issues),
        "strict_gate_status": "pass" if not issues else "fail",
        "audit_commands": build_audit_commands(manifest_glob, fail_on_empty),
        "issues": [asdict(issue) for issue in issues],
        "manifest_reports": manifest_summaries,
    }


def render_manifest_rows(manifests: list[dict[str, Any]]) -> str:
    if not manifests:
        return "| none | none | none | none | 0 |"
    return "\n".join(
        "| `{path}` | `{skill}` | `{source_type}` | `{status}` | {issues} |".format(
            path=manifest["manifest_path"],
            skill=manifest["manifest_skill"],
            source_type=manifest["manifest_source_type"],
            status=manifest["strict_gate_status"],
            issues=manifest["blocking_issue_count"],
        )
        for manifest in manifests
    )


def render_issue_rows(issues: list[dict[str, Any]]) -> str:
    if not issues:
        return "- 未发现 Batch 3 manifest intake dry-run 阻断项。"
    return "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in issues
    )


def render_markdown(report: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: L3 Batch 3 Manifest Intake Dry-run 报告\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: l3-batch3-manifest-intake-dry-run\n"
            "status: stable\n"
            f"created: {DRY_RUN_DATE}\n"
            f"updated: {DRY_RUN_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    return (
        frontmatter
        + "# L3 Batch 3 Manifest Intake Dry-run 报告\n\n"
        + "## 1. 证据边界\n\n"
        + "本报告由 `layout/scripts/run_l3_batch3_manifest_intake_dry_run.py` 生成。\n\n"
        + f"当前证据等级：`{report['evidence_grade']}`。\n\n"
        + "该 dry-run 只读取 `tmp/outputs/` 下匹配的 manifest JSON 并调用 manifest validator；不移动文件，不归档，不读取导出正文，不计算真实导出 checksum，不连接外部系统，不证明生产读取、客户授权或 L3 晋升。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Intake mode: `{report['intake_mode']}`\n"
        + f"- Manifest glob: `{report['manifest_glob']}`\n"
        + f"- Empty queue allowed: `{report['empty_queue_allowed']}`\n"
        + f"- Manifest count: {report['manifest_count']}\n"
        + f"- Valid manifests: {report['valid_manifest_count']}\n"
        + f"- Failed manifests: {report['failed_manifest_count']}\n"
        + f"- Manifest validator issues: {report['manifest_validator_issue_count']}\n"
        + f"- Source file content read: `{report['source_file_content_read']}`\n"
        + f"- File move performed: `{report['file_move_performed']}`\n"
        + f"- Archive performed: `{report['archive_performed']}`\n"
        + f"- Evidence grade promoted: `{report['evidence_grade_promoted']}`\n"
        + f"- Network access required: `{report['network_access_required']}`\n"
        + f"- External system read performed: `{report['external_system_read_performed']}`\n"
        + f"- Live side effect performed: `{report['live_side_effect_performed']}`\n"
        + f"- Preflight SOP status: `{report['preflight_sop_status']}`\n"
        + f"- Blocking issues: {report['blocking_issue_count']}\n"
        + f"- Strict gate status: {report['strict_gate_status']}\n\n"
        + "## 3. Manifest Reports\n\n"
        + "| Manifest | Skill | Source Type | Status | Issues |\n"
        + "|---|---|---|---|---:|\n"
        + f"{render_manifest_rows(report['manifest_reports'])}\n\n"
        + "## 4. Audit Commands\n\n"
        + "```bash\n"
        + "\n".join(report["audit_commands"])
        + "\n```\n\n"
        + "## 5. Gate Issues\n\n"
        + f"{render_issue_rows(report['issues'])}\n"
    )


def write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--manifest-glob", default=DEFAULT_MANIFEST_GLOB)
    parser.add_argument("--fail-on-empty", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output-json", type=Path)
    parser.add_argument("--output-md", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    report = build_report(
        root,
        manifest_glob=args.manifest_glob,
        fail_on_empty=args.fail_on_empty,
    )
    json_content = json.dumps(report, ensure_ascii=False, indent=2) + "\n"
    markdown_content = render_markdown(report, include_frontmatter=args.frontmatter)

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

    if args.strict and report["blocking_issue_count"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
