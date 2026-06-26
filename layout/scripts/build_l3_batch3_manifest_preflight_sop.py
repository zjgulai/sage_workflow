#!/usr/bin/env python3
"""Build the Batch 3 user-export manifest intake preflight SOP."""

import argparse
import json
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any


SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import plan_l3_batch3_candidate_strategy as batch3_strategy  # noqa: E402
import validate_l3_batch3_user_export_manifest as manifest_validator  # noqa: E402


SOP_SCHEMA_VERSION = "2026-06-13.l3-batch3-manifest-preflight-sop.v1"
SOP_DATE = "2026-06-13"
SOP_ID = "l3-batch3-user-export-manifest-intake-preflight"
EVIDENCE_GRADE = batch3_strategy.CURRENT_EVIDENCE_GRADE
TARGET_EVIDENCE_GRADE = batch3_strategy.TARGET_EVIDENCE_GRADE
PREFLIGHT_SCOPE = "user-provided manifest intake preflight; no source file read"
INCOMING_MANIFEST_PATTERN = (
    "tmp/outputs/tmp-user-provided-manifest-[skill]-[source-type]-[YYYYMMDD]-[nn].json"
)
INCOMING_EXPORT_PATTERN = (
    "tmp/outputs/tmp-user-provided-redacted-export-[skill]-[source-type]-[YYYYMMDD]-[nn].[csv|json|parquet]"
)
VALIDATED_REPORT_PATTERN = (
    "docs/workflows/workflow-l3-batch3-user-export-manifest-[skill]-[source-type]-validator-stable.md"
)
REQUIRED_REFERENCE_PATHS = (
    "layout/scripts/validate_l3_batch3_user_export_manifest.py",
    "layout/scripts/plan_l3_batch3_candidate_strategy.py",
    "docs/workflows/workflow-l3-batch3-candidate-strategy-data-stable.json",
    "docs/workflows/workflow-l3-batch3-user-export-manifest-template-data-stable.json",
    "docs/workflows/workflow-l3-batch3-user-export-manifest-sample-valid-data-stable.json",
)


@dataclass(frozen=True)
class PreflightSopIssue:
    severity: str
    code: str
    path: str
    message: str


def add_issue(
    issues: list[PreflightSopIssue],
    *,
    code: str,
    path: str,
    message: str,
) -> None:
    issues.append(
        PreflightSopIssue(
            severity="error",
            code=code,
            path=path,
            message=message,
        )
    )


def reference_path_status(root: Path) -> list[dict[str, Any]]:
    return [
        {
            "path": path,
            "exists": (root / path).is_file(),
            "required": True,
        }
        for path in REQUIRED_REFERENCE_PATHS
    ]


def build_intake_checklist() -> list[dict[str, Any]]:
    return [
        {
            "step_id": "preflight-01",
            "title": "confirm-candidate-pool",
            "requirement": "skill must exist in the current Batch 3 candidate pool",
            "blocking_if_missing": True,
        },
        {
            "step_id": "preflight-02",
            "title": "place-incoming-files-under-tmp",
            "requirement": (
                "incoming manifest and redacted export snapshots start in tmp/outputs; "
                "do not place unverified user files in docs or skills"
            ),
            "blocking_if_missing": True,
        },
        {
            "step_id": "preflight-03",
            "title": "use-non-template-manifest",
            "requirement": "template_manifest must be false for real intake",
            "blocking_if_missing": True,
        },
        {
            "step_id": "preflight-04",
            "title": "match-source-type-to-skill",
            "requirement": "source_type must be one of the candidate skill's user_provided_sources",
            "blocking_if_missing": True,
        },
        {
            "step_id": "preflight-05",
            "title": "complete-required-fields",
            "requirement": "all manifest schema fields must be present and non-placeholder",
            "blocking_if_missing": True,
        },
        {
            "step_id": "preflight-06",
            "title": "acknowledge-redaction-and-forbidden-claims",
            "requirement": "manifest must acknowledge all redaction rules and forbidden claims",
            "blocking_if_missing": True,
        },
        {
            "step_id": "preflight-07",
            "title": "block-embedded-source-content",
            "requirement": "manifest must not include source records, rows, raw text, credentials, or customer data",
            "blocking_if_missing": True,
        },
        {
            "step_id": "preflight-08",
            "title": "run-strict-validator",
            "requirement": "validator strict gate must pass before any evidence package work starts",
            "blocking_if_missing": True,
        },
    ]


def build_audit_commands() -> list[str]:
    return [
        (
            "python3 layout/scripts/validate_l3_batch3_user_export_manifest.py "
            "--root . --manifest tmp/outputs/tmp-user-provided-manifest-[skill]-[source-type]-[YYYYMMDD]-[nn].json --strict"
        ),
        "python3 layout/scripts/plan_l3_batch3_candidate_strategy.py --root . --strict",
        "python3 -m pytest tests/layout -k batch3_user_export_manifest",
    ]


def build_supported_claims() -> list[str]:
    return [
        "manifest intake preflight has a reproducible checklist",
        "validator can reject template placeholders, unknown skills, wrong source_type, unsafe flags, and embedded content keys",
        "no source file content is read by the preflight SOP or validator",
    ]


def build_forbidden_claims() -> list[str]:
    return [
        "do not claim the user has submitted a real export",
        "do not claim the referenced export file exists",
        "do not claim source file checksum was computed by the validator",
        "do not claim production read-only evidence has been collected",
        "do not claim customer approval, live execution, or L3 promotion",
    ]


def build_sop(root: Path) -> dict[str, Any]:
    root = root.resolve()
    issues: list[PreflightSopIssue] = []
    strategy = batch3_strategy.build_strategy(root)
    references = reference_path_status(root)

    if strategy["strict_gate_status"] != "pass":
        add_issue(
            issues,
            code="B3PRE001",
            path="docs/workflows/workflow-l3-batch3-candidate-strategy-data-stable.json",
            message="Batch 3 candidate strategy must pass before manifest intake preflight",
        )
    for reference in references:
        if not reference["exists"]:
            add_issue(
                issues,
                code="B3PRE002",
                path=reference["path"],
                message="required preflight reference path is missing",
            )

    return {
        "schema_version": SOP_SCHEMA_VERSION,
        "created": SOP_DATE,
        "updated": SOP_DATE,
        "sop_id": SOP_ID,
        "preflight_scope": PREFLIGHT_SCOPE,
        "evidence_grade": EVIDENCE_GRADE,
        "target_evidence_grade_after_validation": TARGET_EVIDENCE_GRADE,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "source_file_content_read": False,
        "candidate_pool_count": strategy["user_provided_candidate_count"],
        "accepted_source_types": strategy["allowed_user_provided_sources"],
        "incoming_manifest_pattern": INCOMING_MANIFEST_PATTERN,
        "incoming_redacted_export_pattern": INCOMING_EXPORT_PATTERN,
        "validated_report_pattern": VALIDATED_REPORT_PATTERN,
        "incoming_manifest_directory": "tmp/outputs/",
        "incoming_redacted_export_directory": "tmp/outputs/",
        "validated_report_directory": "docs/workflows/",
        "required_manifest_fields": list(manifest_validator.MANIFEST_REQUIRED_KEYS),
        "required_false_flags": list(manifest_validator.SAFETY_FALSE_KEYS),
        "required_true_flags": list(manifest_validator.SAFETY_TRUE_KEYS),
        "forbidden_content_keys": sorted(manifest_validator.FORBIDDEN_CONTENT_KEYS),
        "redaction_rules": list(batch3_strategy.REDACTION_RULES),
        "forbidden_claims": build_forbidden_claims(),
        "supported_claims": build_supported_claims(),
        "intake_checklist": build_intake_checklist(),
        "audit_commands": build_audit_commands(),
        "reference_paths": references,
        "blocking_issue_count": len(issues),
        "strict_gate_status": "pass" if not issues else "fail",
        "issues": [asdict(issue) for issue in issues],
    }


def render_list(items: list[str]) -> str:
    return "\n".join(f"- `{item}`" for item in items)


def render_plain_list(items: list[str]) -> str:
    return "\n".join(f"- {item}" for item in items)


def render_checklist_rows(items: list[dict[str, Any]]) -> str:
    return "\n".join(
        "| `{step_id}` | `{title}` | {requirement} | `{blocking}` |".format(
            step_id=item["step_id"],
            title=item["title"],
            requirement=item["requirement"],
            blocking=item["blocking_if_missing"],
        )
        for item in items
    )


def render_issue_rows(issues: list[dict[str, Any]]) -> str:
    if not issues:
        return "- 未发现 manifest 接收前 preflight SOP 阻断项。"
    return "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in issues
    )


def render_markdown(sop: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: L3 Batch 3 Manifest 接收前 Preflight SOP\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: l3-batch3-manifest-preflight-sop\n"
            "status: stable\n"
            f"created: {SOP_DATE}\n"
            f"updated: {SOP_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    return (
        frontmatter
        + "# L3 Batch 3 Manifest 接收前 Preflight SOP\n\n"
        + "## 1. 证据边界\n\n"
        + "本 SOP 由 `layout/scripts/build_l3_batch3_manifest_preflight_sop.py` 生成。\n\n"
        + f"当前证据等级：`{sop['evidence_grade']}`。\n\n"
        + "本 SOP 只定义用户提交 manifest 前的接收规则；不接收真实导出文件，不读取导出正文，不计算真实文件 checksum，不连接外部系统，不证明生产读取、客户授权或 live side effect。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- SOP ID: `{sop['sop_id']}`\n"
        + f"- Candidate pool count: {sop['candidate_pool_count']}\n"
        + f"- Incoming manifest directory: `{sop['incoming_manifest_directory']}`\n"
        + f"- Incoming redacted export directory: `{sop['incoming_redacted_export_directory']}`\n"
        + f"- Validated report directory: `{sop['validated_report_directory']}`\n"
        + f"- Source file content read: `{sop['source_file_content_read']}`\n"
        + f"- Network access required: `{sop['network_access_required']}`\n"
        + f"- External system read performed: `{sop['external_system_read_performed']}`\n"
        + f"- Live side effect performed: `{sop['live_side_effect_performed']}`\n"
        + f"- Blocking issues: {sop['blocking_issue_count']}\n"
        + f"- Strict gate status: {sop['strict_gate_status']}\n\n"
        + "## 3. 一页 Preflight Checklist\n\n"
        + "| Step | Title | Requirement | Blocking |\n"
        + "|---|---|---|---|\n"
        + f"{render_checklist_rows(sop['intake_checklist'])}\n\n"
        + "## 4. 文件命名与放置\n\n"
        + f"- Incoming manifest: `{sop['incoming_manifest_pattern']}`\n"
        + f"- Incoming redacted export: `{sop['incoming_redacted_export_pattern']}`\n"
        + f"- Validated report: `{sop['validated_report_pattern']}`\n\n"
        + "未通过 validator 前，用户提交的 manifest 和导出快照只进入 `tmp/outputs/`，不得放入 `docs/`、`skills/` 或根目录。\n\n"
        + "## 5. 必填字段与安全标志\n\n"
        + "必填字段：\n\n"
        + f"{render_list(sop['required_manifest_fields'])}\n\n"
        + "必须为 `False` 的字段：\n\n"
        + f"{render_list(sop['required_false_flags'])}\n\n"
        + "必须为 `True` 的字段：\n\n"
        + f"{render_list(sop['required_true_flags'])}\n\n"
        + "## 6. 禁止字段\n\n"
        + f"{render_list(sop['forbidden_content_keys'])}\n\n"
        + "## 7. 支持声明与禁止声明\n\n"
        + "支持声明：\n\n"
        + f"{render_plain_list(sop['supported_claims'])}\n\n"
        + "禁止声明：\n\n"
        + f"{render_plain_list(sop['forbidden_claims'])}\n\n"
        + "## 8. 审计命令\n\n"
        + "```bash\n"
        + "\n".join(sop["audit_commands"])
        + "\n```\n\n"
        + "## 9. Gate Issues\n\n"
        + f"{render_issue_rows(sop['issues'])}\n"
    )


def write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output-json", type=Path)
    parser.add_argument("--output-md", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    sop = build_sop(root)
    json_content = json.dumps(sop, ensure_ascii=False, indent=2) + "\n"
    markdown_content = render_markdown(sop, include_frontmatter=args.frontmatter)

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

    if args.strict and sop["blocking_issue_count"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
