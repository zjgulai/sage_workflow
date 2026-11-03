#!/usr/bin/env python3
"""Validate Batch 3 user-provided redacted export manifests without reading exports."""

import argparse
import json
import re
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Optional


SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import plan_l3_batch3_candidate_strategy as batch3_strategy  # noqa: E402


MANIFEST_SCHEMA_VERSION = "2026-06-13.l3-batch3-user-export-manifest.v2"
VALIDATOR_SCHEMA_VERSION = "2026-06-13.l3-batch3-user-export-manifest-validator.v2"
VALIDATOR_DATE = "2026-06-13"
VALIDATION_SCOPE = "user-provided redacted export manifest-only gate"
MANIFEST_KIND = "user_provided_redacted_export_manifest"
EXPECTED_SOURCE_FILE_POLICY = "manifest-only; source file contents are not embedded"
DEFAULT_TEMPLATE_SKILL = "cbec-customer-voice-analyzer"
DEFAULT_TEMPLATE_SOURCE_TYPE = "user_provided_platform_export_snapshot"
DEFAULT_SAMPLE_SKILL = DEFAULT_TEMPLATE_SKILL
DEFAULT_SAMPLE_SOURCE_TYPE = DEFAULT_TEMPLATE_SOURCE_TYPE
SHA256_RE = re.compile(r"^[a-f0-9]{64}$")

MANIFEST_REQUIRED_KEYS = (
    "schema_version",
    "created",
    "updated",
    "manifest_id",
    "manifest_kind",
    "template_manifest",
    "skill",
    "source_type",
    "source_system",
    "source_file_path",
    "source_file_policy",
    "export_owner",
    "export_created_at",
    "redaction_summary",
    "row_count_or_record_count",
    "schema_or_column_manifest",
    "source_file_size_bytes",
    "sha256",
    "side_effect_confirmed_false",
    "contains_no_direct_identifiers",
    "contains_no_credentials",
    "contains_no_payment_data",
    "contains_no_raw_customer_records",
    "network_access_required",
    "external_system_read_performed",
    "live_side_effect_performed",
    "source_file_content_embedded",
    "query_execution_performed_by_script",
    "evidence_grade",
    "target_evidence_grade_after_validation",
    "forbidden_claims_acknowledged",
    "redaction_rules_acknowledged",
)
FORBIDDEN_CONTENT_KEYS = {
    "content",
    "contents",
    "body",
    "raw",
    "raw_content",
    "source_content",
    "text",
    "records",
    "rows",
    "sample_data",
    "raw_text",
    "customer_data",
    "personal_data",
    "credentials",
    "token",
    "cookie",
}
SAFETY_FALSE_KEYS = (
    "network_access_required",
    "external_system_read_performed",
    "live_side_effect_performed",
    "source_file_content_embedded",
    "query_execution_performed_by_script",
)
SAFETY_TRUE_KEYS = (
    "side_effect_confirmed_false",
    "contains_no_direct_identifiers",
    "contains_no_credentials",
    "contains_no_payment_data",
    "contains_no_raw_customer_records",
)
FRONTMATTER_REQUIRED_KEYS = (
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
class ManifestValidationIssue:
    severity: str
    code: str
    path: str
    message: str


def rel(path: Path, root: Path) -> str:
    try:
        return path.resolve().relative_to(root.resolve()).as_posix()
    except ValueError:
        return path.as_posix()


def resolve_path(root: Path, path: Path) -> Path:
    if path.is_absolute():
        return path
    return root / path


def add_issue(
    issues: list[ManifestValidationIssue],
    *,
    code: str,
    path: str,
    message: str,
) -> None:
    issues.append(
        ManifestValidationIssue(
            severity="error",
            code=code,
            path=path,
            message=message,
        )
    )


def is_non_empty_string(value: Any) -> bool:
    return isinstance(value, str) and bool(value.strip())


def is_positive_int(value: Any) -> bool:
    return isinstance(value, int) and value > 0 and not isinstance(value, bool)


def is_non_negative_int(value: Any) -> bool:
    return isinstance(value, int) and value >= 0 and not isinstance(value, bool)


def build_template(
    *,
    skill: str = DEFAULT_TEMPLATE_SKILL,
    source_type: str = DEFAULT_TEMPLATE_SOURCE_TYPE,
) -> dict[str, Any]:
    return {
        "schema_version": MANIFEST_SCHEMA_VERSION,
        "created": VALIDATOR_DATE,
        "updated": VALIDATOR_DATE,
        "manifest_id": "example-redacted-export-manifest",
        "manifest_kind": MANIFEST_KIND,
        "template_manifest": True,
        "skill": skill,
        "source_type": source_type,
        "source_system": "example-source-system",
        "source_file_path": "tmp/outputs/tmp-user-provided-redacted-export-YYYYMMDD-01.csv",
        "source_file_policy": EXPECTED_SOURCE_FILE_POLICY,
        "export_owner": "self",
        "export_created_at": "2026-06-13T00:00:00Z",
        "redaction_summary": "template only; replace with real redaction summary before validation",
        "row_count_or_record_count": 0,
        "schema_or_column_manifest": [
            "example_date",
            "example_dimension",
            "example_metric",
        ],
        "source_file_size_bytes": 0,
        "sha256": "0" * 64,
        "side_effect_confirmed_false": True,
        "contains_no_direct_identifiers": True,
        "contains_no_credentials": True,
        "contains_no_payment_data": True,
        "contains_no_raw_customer_records": True,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "source_file_content_embedded": False,
        "query_execution_performed_by_script": False,
        "evidence_grade": batch3_strategy.CURRENT_EVIDENCE_GRADE,
        "target_evidence_grade_after_validation": batch3_strategy.TARGET_EVIDENCE_GRADE,
        "forbidden_claims_acknowledged": list(batch3_strategy.FORBIDDEN_CLAIMS),
        "redaction_rules_acknowledged": list(batch3_strategy.REDACTION_RULES),
    }


def build_sample_manifest(
    *,
    skill: str = DEFAULT_SAMPLE_SKILL,
    source_type: str = DEFAULT_SAMPLE_SOURCE_TYPE,
) -> dict[str, Any]:
    sample = build_template(skill=skill, source_type=source_type)
    sample.update(
        {
            "manifest_id": "sample-minimal-redacted-platform-export-manifest",
            "template_manifest": False,
            "source_system": "redacted-platform-export-snapshot",
            "source_file_path": "tmp/outputs/tmp-user-provided-redacted-platform-export-20260613-01.csv",
            "redaction_summary": (
                "Direct identifiers, credentials, payment data, and raw customer "
                "records removed; this manifest does not embed source file content."
            ),
            "row_count_or_record_count": 12,
            "schema_or_column_manifest": [
                "export_date",
                "marketplace",
                "review_theme",
                "mention_count",
            ],
            "source_file_size_bytes": 256,
            "sha256": "0123456789abcdef" * 4,
        }
    )
    return sample


def load_manifest(
    manifest_path: Path,
    root: Path,
    issues: list[ManifestValidationIssue],
) -> Optional[dict[str, Any]]:
    if not manifest_path.is_file():
        add_issue(
            issues,
            code="B3MAN000",
            path=rel(manifest_path, root),
            message="manifest JSON file does not exist",
        )
        return None

    try:
        payload = json.loads(manifest_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        add_issue(
            issues,
            code="B3MAN001",
            path=rel(manifest_path, root),
            message=f"invalid JSON: {exc}",
        )
        return None

    if not isinstance(payload, dict):
        add_issue(
            issues,
            code="B3MAN002",
            path=rel(manifest_path, root),
            message="manifest payload must be a JSON object",
        )
        return None
    return payload


def validate_exact_keys(
    payload: dict[str, Any],
    *,
    path_label: str,
    issues: list[ManifestValidationIssue],
) -> None:
    required = set(MANIFEST_REQUIRED_KEYS)
    for key in MANIFEST_REQUIRED_KEYS:
        if key not in payload:
            add_issue(
                issues,
                code="B3MAN003",
                path=path_label,
                message=f"missing required key: {key}",
            )

    for key in sorted(set(payload) - required):
        code = "B3MAN013" if key in FORBIDDEN_CONTENT_KEYS else "B3MAN004"
        add_issue(
            issues,
            code=code,
            path=path_label,
            message=f"unknown or forbidden key: {key}",
        )


def scan_for_forbidden_content_keys(
    value: Any,
    *,
    path_label: str,
    issues: list[ManifestValidationIssue],
) -> None:
    if isinstance(value, dict):
        for key, nested_value in value.items():
            nested_path = f"{path_label}.{key}"
            if key in FORBIDDEN_CONTENT_KEYS:
                add_issue(
                    issues,
                    code="B3MAN013",
                    path=nested_path,
                    message=f"manifest must not embed source data or sensitive content key: {key}",
                )
            scan_for_forbidden_content_keys(
                nested_value,
                path_label=nested_path,
                issues=issues,
            )
    elif isinstance(value, list):
        for index, item in enumerate(value):
            scan_for_forbidden_content_keys(
                item,
                path_label=f"{path_label}[{index}]",
                issues=issues,
            )


def validate_top_level_contract(
    manifest: dict[str, Any],
    *,
    path_label: str,
    allow_template: bool,
    issues: list[ManifestValidationIssue],
) -> None:
    validate_exact_keys(manifest, path_label=path_label, issues=issues)
    scan_for_forbidden_content_keys(manifest, path_label=path_label, issues=issues)

    if manifest.get("schema_version") != MANIFEST_SCHEMA_VERSION:
        add_issue(
            issues,
            code="B3MAN005",
            path=path_label,
            message="schema_version does not match the current manifest contract",
        )
    if manifest.get("manifest_kind") != MANIFEST_KIND:
        add_issue(
            issues,
            code="B3MAN005",
            path=path_label,
            message=f"manifest_kind must be {MANIFEST_KIND}",
        )
    if manifest.get("source_file_policy") != EXPECTED_SOURCE_FILE_POLICY:
        add_issue(
            issues,
            code="B3MAN005",
            path=path_label,
            message=f"source_file_policy must be {EXPECTED_SOURCE_FILE_POLICY}",
        )
    if manifest.get("evidence_grade") != batch3_strategy.CURRENT_EVIDENCE_GRADE:
        add_issue(
            issues,
            code="B3MAN005",
            path=path_label,
            message=f"evidence_grade must remain {batch3_strategy.CURRENT_EVIDENCE_GRADE}",
        )
    if manifest.get("target_evidence_grade_after_validation") != batch3_strategy.TARGET_EVIDENCE_GRADE:
        add_issue(
            issues,
            code="B3MAN005",
            path=path_label,
            message=(
                "target_evidence_grade_after_validation must be "
                f"{batch3_strategy.TARGET_EVIDENCE_GRADE}"
            ),
        )

    for key in SAFETY_FALSE_KEYS:
        if manifest.get(key) is not False:
            add_issue(
                issues,
                code="B3MAN006",
                path=path_label,
                message=f"{key} must be false for manifest-only validation",
            )
    for key in SAFETY_TRUE_KEYS:
        if manifest.get(key) is not True:
            add_issue(
                issues,
                code="B3MAN006",
                path=path_label,
                message=f"{key} must be true for manifest-only validation",
            )

    for key in (
        "manifest_id",
        "skill",
        "source_type",
        "source_system",
        "source_file_path",
        "export_owner",
        "export_created_at",
        "redaction_summary",
    ):
        if key in manifest and not is_non_empty_string(manifest[key]):
            add_issue(
                issues,
                code="B3MAN007",
                path=f"{path_label}.{key}",
                message=f"{key} must be a non-empty string",
            )

    if "row_count_or_record_count" in manifest and not is_non_negative_int(
        manifest["row_count_or_record_count"]
    ):
        add_issue(
            issues,
            code="B3MAN007",
            path=f"{path_label}.row_count_or_record_count",
            message="row_count_or_record_count must be a non-negative integer",
        )
    if "source_file_size_bytes" in manifest and not is_non_negative_int(
        manifest["source_file_size_bytes"]
    ):
        add_issue(
            issues,
            code="B3MAN007",
            path=f"{path_label}.source_file_size_bytes",
            message="source_file_size_bytes must be a non-negative integer",
        )
    if "schema_or_column_manifest" in manifest and (
        not isinstance(manifest["schema_or_column_manifest"], list)
        or not manifest["schema_or_column_manifest"]
        or not all(is_non_empty_string(item) for item in manifest["schema_or_column_manifest"])
    ):
        add_issue(
            issues,
            code="B3MAN007",
            path=f"{path_label}.schema_or_column_manifest",
            message="schema_or_column_manifest must be a non-empty list of strings",
        )
    if "sha256" in manifest and (
        not isinstance(manifest["sha256"], str) or not SHA256_RE.match(manifest["sha256"])
    ):
        add_issue(
            issues,
            code="B3MAN007",
            path=f"{path_label}.sha256",
            message="sha256 must be a lowercase 64-character hex digest",
        )

    if manifest.get("template_manifest") is True and not allow_template:
        add_issue(
            issues,
            code="B3MAN008",
            path=f"{path_label}.template_manifest",
            message="template manifest is not valid real evidence input without --allow-template",
        )
    if manifest.get("template_manifest") is not True and manifest.get("template_manifest") is not False:
        add_issue(
            issues,
            code="B3MAN007",
            path=f"{path_label}.template_manifest",
            message="template_manifest must be a boolean",
        )

    if manifest.get("template_manifest") is not True:
        validate_real_manifest_values(manifest, path_label=path_label, issues=issues)


def validate_real_manifest_values(
    manifest: dict[str, Any],
    *,
    path_label: str,
    issues: list[ManifestValidationIssue],
) -> None:
    if not is_positive_int(manifest.get("row_count_or_record_count")):
        add_issue(
            issues,
            code="B3MAN008",
            path=f"{path_label}.row_count_or_record_count",
            message="real manifest must describe at least one redacted record",
        )
    if not is_positive_int(manifest.get("source_file_size_bytes")):
        add_issue(
            issues,
            code="B3MAN008",
            path=f"{path_label}.source_file_size_bytes",
            message="real manifest must declare a positive redacted source file size",
        )
    if manifest.get("sha256") == "0" * 64:
        add_issue(
            issues,
            code="B3MAN008",
            path=f"{path_label}.sha256",
            message="real manifest must replace the template sha256 placeholder",
        )

    placeholder_needles = ("example", "template", "placeholder", "YYYYMMDD")
    for key in (
        "source_system",
        "source_file_path",
        "redaction_summary",
    ):
        value = str(manifest.get(key, ""))
        if any(needle.lower() in value.lower() for needle in placeholder_needles):
            add_issue(
                issues,
                code="B3MAN008",
                path=f"{path_label}.{key}",
                message=f"real manifest must replace placeholder value for {key}",
            )


def validate_strategy_match(
    manifest: dict[str, Any],
    strategy: dict[str, Any],
    *,
    path_label: str,
    issues: list[ManifestValidationIssue],
) -> tuple[bool, bool]:
    if strategy["strict_gate_status"] != "pass":
        add_issue(
            issues,
            code="B3MAN009",
            path="docs/workflows/workflow-l3-batch3-candidate-strategy-data-stable.json",
            message="Batch 3 candidate strategy must pass before validating user export manifests",
        )

    candidate_by_skill = {
        candidate["skill"]: candidate for candidate in strategy.get("candidate_pool", [])
    }
    skill = str(manifest.get("skill", ""))
    source_type = str(manifest.get("source_type", ""))
    candidate = candidate_by_skill.get(skill)
    candidate_pool_match = candidate is not None
    source_type_allowed = False

    if candidate is None:
        add_issue(
            issues,
            code="B3MAN010",
            path=f"{path_label}.skill",
            message=f"skill is not in the current Batch 3 candidate pool: {skill}",
        )
    else:
        source_type_allowed = source_type in candidate["user_provided_sources"]
        if not source_type_allowed:
            add_issue(
                issues,
                code="B3MAN011",
                path=f"{path_label}.source_type",
                message=(
                    f"source_type {source_type} is not accepted for Batch 3 skill {skill}"
                ),
            )
    return candidate_pool_match, source_type_allowed


def validate_acknowledgements(
    manifest: dict[str, Any],
    *,
    path_label: str,
    issues: list[ManifestValidationIssue],
) -> None:
    forbidden_ack = manifest.get("forbidden_claims_acknowledged")
    redaction_ack = manifest.get("redaction_rules_acknowledged")
    if not isinstance(forbidden_ack, list) or not set(batch3_strategy.FORBIDDEN_CLAIMS).issubset(
        set(forbidden_ack)
    ):
        add_issue(
            issues,
            code="B3MAN012",
            path=f"{path_label}.forbidden_claims_acknowledged",
            message="manifest must acknowledge all Batch 3 forbidden claims",
        )
    if not isinstance(redaction_ack, list) or not set(batch3_strategy.REDACTION_RULES).issubset(
        set(redaction_ack)
    ):
        add_issue(
            issues,
            code="B3MAN012",
            path=f"{path_label}.redaction_rules_acknowledged",
            message="manifest must acknowledge all Batch 3 redaction rules",
        )


def count_issues(issues: list[ManifestValidationIssue], codes: set[str]) -> int:
    return sum(issue.code in codes for issue in issues)


def build_report(
    root: Path,
    *,
    manifest_path: Path,
    allow_template: bool = False,
) -> dict[str, Any]:
    root = root.resolve()
    resolved_manifest_path = resolve_path(root, manifest_path)
    issues: list[ManifestValidationIssue] = []
    manifest = load_manifest(resolved_manifest_path, root, issues)
    strategy = batch3_strategy.build_strategy(root)
    candidate_pool_match = False
    source_type_allowed = False
    manifest_template_mode = False
    manifest_skill = ""
    manifest_source_type = ""

    path_label = rel(resolved_manifest_path, root)
    if manifest is not None:
        manifest_template_mode = manifest.get("template_manifest") is True
        manifest_skill = str(manifest.get("skill", ""))
        manifest_source_type = str(manifest.get("source_type", ""))
        validate_top_level_contract(
            manifest,
            path_label=path_label,
            allow_template=allow_template,
            issues=issues,
        )
        candidate_pool_match, source_type_allowed = validate_strategy_match(
            manifest,
            strategy,
            path_label=path_label,
            issues=issues,
        )
        validate_acknowledgements(manifest, path_label=path_label, issues=issues)

    validation_mode = "template-only" if manifest_template_mode else "real-manifest"
    return {
        "schema_version": VALIDATOR_SCHEMA_VERSION,
        "created": VALIDATOR_DATE,
        "updated": VALIDATOR_DATE,
        "validation_scope": VALIDATION_SCOPE,
        "validated_manifest_path": path_label,
        "validated_manifest_schema_version": (manifest or {}).get("schema_version", ""),
        "validation_mode": validation_mode,
        "allow_template": allow_template,
        "manifest_template_mode": manifest_template_mode,
        "manifest_skill": manifest_skill,
        "manifest_source_type": manifest_source_type,
        "candidate_pool_match": candidate_pool_match,
        "source_type_allowed_for_skill": source_type_allowed,
        "evidence_grade": batch3_strategy.CURRENT_EVIDENCE_GRADE,
        "target_evidence_grade_after_validation": batch3_strategy.TARGET_EVIDENCE_GRADE,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "source_file_content_read": False,
        "source_file_policy": EXPECTED_SOURCE_FILE_POLICY,
        "required_key_issue_count": count_issues(issues, {"B3MAN003"}),
        "schema_issue_count": count_issues(issues, {"B3MAN004", "B3MAN005", "B3MAN007"}),
        "template_placeholder_issue_count": count_issues(issues, {"B3MAN008"}),
        "strategy_issue_count": count_issues(issues, {"B3MAN009", "B3MAN010", "B3MAN011"}),
        "safety_flag_issue_count": count_issues(issues, {"B3MAN006", "B3MAN012"}),
        "forbidden_content_issue_count": count_issues(issues, {"B3MAN013"}),
        "blocking_issue_count": len(issues),
        "strict_gate_status": "pass" if not issues else "fail",
        "issues": [asdict(issue) for issue in issues],
    }


def render_issue_rows(issues: list[dict[str, Any]]) -> str:
    if not issues:
        return "- 未发现用户提供导出 manifest 阻断项。"
    return "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in issues
    )


def render_markdown(report: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    allow_template_flag = " --allow-template" if report["allow_template"] else ""
    manifest_command = (
        "python3 layout/scripts/validate_l3_batch3_user_export_manifest.py "
        f"--root . --manifest {report['validated_manifest_path']}{allow_template_flag} --strict"
    )
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: L3 Batch 3 用户提供导出 Manifest 门禁报告\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: l3-batch3-user-export-manifest-validator\n"
            "status: stable\n"
            f"created: {VALIDATOR_DATE}\n"
            f"updated: {VALIDATOR_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    return (
        frontmatter
        + "# L3 Batch 3 用户提供导出 Manifest 门禁报告\n\n"
        + "## 1. 证据边界\n\n"
        + "本报告由 `layout/scripts/validate_l3_batch3_user_export_manifest.py` 读取 manifest JSON 生成。\n\n"
        + f"验证范围：`{report['validation_scope']}`。\n\n"
        + f"当前证据等级：`{report['evidence_grade']}`。\n\n"
        + "该门禁只验证 manifest 结构、安全声明、候选池匹配和脱敏承诺；不读取导出文件正文，不连接外部系统，不证明生产读取、客户授权或 live side effect。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Validated manifest: `{report['validated_manifest_path']}`\n"
        + f"- Validation mode: `{report['validation_mode']}`\n"
        + f"- Allow template: `{report['allow_template']}`\n"
        + f"- Manifest template mode: `{report['manifest_template_mode']}`\n"
        + f"- Manifest skill: `{report['manifest_skill']}`\n"
        + f"- Manifest source type: `{report['manifest_source_type']}`\n"
        + f"- Candidate pool match: `{report['candidate_pool_match']}`\n"
        + f"- Source type allowed for skill: `{report['source_type_allowed_for_skill']}`\n"
        + f"- Network access required: `{report['network_access_required']}`\n"
        + f"- External system read performed: `{report['external_system_read_performed']}`\n"
        + f"- Live side effect performed: `{report['live_side_effect_performed']}`\n"
        + f"- Source file content read: `{report['source_file_content_read']}`\n"
        + f"- Required key issues: {report['required_key_issue_count']}\n"
        + f"- Schema issues: {report['schema_issue_count']}\n"
        + f"- Template placeholder issues: {report['template_placeholder_issue_count']}\n"
        + f"- Strategy issues: {report['strategy_issue_count']}\n"
        + f"- Safety flag issues: {report['safety_flag_issue_count']}\n"
        + f"- Forbidden content issues: {report['forbidden_content_issue_count']}\n"
        + f"- Blocking issues: {report['blocking_issue_count']}\n"
        + f"- Strict gate status: {report['strict_gate_status']}\n\n"
        + "## 3. Gate Issues\n\n"
        + f"{render_issue_rows(report['issues'])}\n\n"
        + "## 4. 推荐质量门禁\n\n"
        + "```bash\n"
        + f"{manifest_command}\n"
        + "python3 layout/scripts/plan_l3_batch3_candidate_strategy.py --root . --strict\n"
        + "python3 -m pytest tests/layout\n"
        + "```\n\n"
        + "通过该门禁只代表 manifest 形状和安全声明可接受；真实脱敏导出文件仍需单独 evidence package 才能支持 L3 声明。\n"
    )


def render_template_markdown(template: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: L3 Batch 3 用户提供导出 Manifest 模板\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: l3-batch3-user-export-manifest-template\n"
            "status: stable\n"
            f"created: {VALIDATOR_DATE}\n"
            f"updated: {VALIDATOR_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )
    return (
        frontmatter
        + "# L3 Batch 3 用户提供导出 Manifest 模板\n\n"
        + "## 1. 使用边界\n\n"
        + "该模板只描述用户后续应提交的脱敏只读导出 manifest。模板本身不是证据，不得用于声明 `L3-production-read-only`。\n\n"
        + "模板中的 `template_manifest` 必须在真实提交前改为 `false`，并替换 `source_system`、`source_file_path`、`redaction_summary`、`row_count_or_record_count`、`source_file_size_bytes` 和 `sha256`。\n\n"
        + "## 2. 默认示例\n\n"
        + f"- Skill: `{template['skill']}`\n"
        + f"- Source type: `{template['source_type']}`\n"
        + f"- Evidence grade: `{template['evidence_grade']}`\n"
        + f"- Target after validation: `{template['target_evidence_grade_after_validation']}`\n"
        + f"- Source file policy: `{template['source_file_policy']}`\n\n"
        + "## 3. 模板文件\n\n"
        + "`docs/workflows/workflow-l3-batch3-user-export-manifest-template-data-stable.json`\n\n"
        + "## 4. Validator\n\n"
        + "```bash\n"
        + "python3 layout/scripts/validate_l3_batch3_user_export_manifest.py --root . --manifest docs/workflows/workflow-l3-batch3-user-export-manifest-template-data-stable.json --allow-template --strict\n"
        + "```\n"
    )


def render_sample_markdown(sample: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: L3 Batch 3 用户提供导出 Manifest 最小合规样例\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: l3-batch3-user-export-manifest-sample-valid\n"
            "status: stable\n"
            f"created: {VALIDATOR_DATE}\n"
            f"updated: {VALIDATOR_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )
    return (
        frontmatter
        + "# L3 Batch 3 用户提供导出 Manifest 最小合规样例\n\n"
        + "## 1. 使用边界\n\n"
        + "该样例是非模板 manifest 的最小合规形态，用于验证 pass 路径。它使用假脱敏文件路径和合法 sha256 字符串，不读取导出文件正文，不证明该文件存在，也不得用于声明 `L3-production-read-only`。\n\n"
        + "## 2. 样例字段\n\n"
        + f"- Skill: `{sample['skill']}`\n"
        + f"- Source type: `{sample['source_type']}`\n"
        + f"- Template manifest: `{sample['template_manifest']}`\n"
        + f"- Source file path: `{sample['source_file_path']}`\n"
        + f"- Evidence grade: `{sample['evidence_grade']}`\n"
        + f"- Target after validation: `{sample['target_evidence_grade_after_validation']}`\n"
        + f"- Source file policy: `{sample['source_file_policy']}`\n\n"
        + "## 3. 样例文件\n\n"
        + "`docs/workflows/workflow-l3-batch3-user-export-manifest-sample-valid-data-stable.json`\n\n"
        + "## 4. Validator\n\n"
        + "```bash\n"
        + "python3 layout/scripts/validate_l3_batch3_user_export_manifest.py --root . --manifest docs/workflows/workflow-l3-batch3-user-export-manifest-sample-valid-data-stable.json --strict\n"
        + "```\n"
    )


def write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--manifest", type=Path)
    parser.add_argument("--allow-template", action="store_true")
    parser.add_argument("--template-json", action="store_true")
    parser.add_argument("--template-md", action="store_true")
    parser.add_argument("--template-skill", default=DEFAULT_TEMPLATE_SKILL)
    parser.add_argument("--template-source-type", default=DEFAULT_TEMPLATE_SOURCE_TYPE)
    parser.add_argument("--sample-json", action="store_true")
    parser.add_argument("--sample-md", action="store_true")
    parser.add_argument("--sample-skill", default=DEFAULT_SAMPLE_SKILL)
    parser.add_argument("--sample-source-type", default=DEFAULT_SAMPLE_SOURCE_TYPE)
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output-json", type=Path)
    parser.add_argument("--output-md", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    template = build_template(
        skill=args.template_skill,
        source_type=args.template_source_type,
    )
    sample = build_sample_manifest(
        skill=args.sample_skill,
        source_type=args.sample_source_type,
    )

    if args.template_json:
        output = json.dumps(template, ensure_ascii=False, indent=2) + "\n"
        if args.output_json:
            output_json = args.output_json
            if not output_json.is_absolute():
                output_json = root / output_json
            write_text(output_json, output)
        else:
            print(output, end="")
        return 0

    if args.template_md:
        output = render_template_markdown(template, include_frontmatter=args.frontmatter)
        if args.output_md:
            output_md = args.output_md
            if not output_md.is_absolute():
                output_md = root / output_md
            write_text(output_md, output)
        else:
            print(output, end="")
        return 0

    if args.sample_json:
        output = json.dumps(sample, ensure_ascii=False, indent=2) + "\n"
        if args.output_json:
            output_json = args.output_json
            if not output_json.is_absolute():
                output_json = root / output_json
            write_text(output_json, output)
        else:
            print(output, end="")
        return 0

    if args.sample_md:
        output = render_sample_markdown(sample, include_frontmatter=args.frontmatter)
        if args.output_md:
            output_md = args.output_md
            if not output_md.is_absolute():
                output_md = root / output_md
            write_text(output_md, output)
        else:
            print(output, end="")
        return 0

    if args.manifest is None:
        parser.error(
            "--manifest is required unless --template-json, --template-md, "
            "--sample-json, or --sample-md is used"
        )

    report = build_report(
        root,
        manifest_path=args.manifest,
        allow_template=args.allow_template,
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
