#!/usr/bin/env python3
"""Validate repository-local L3 read-only evidence packages."""

import argparse
import hashlib
import json
import re
import subprocess
import sys
from dataclasses import asdict, dataclass
from pathlib import Path, PurePosixPath
from typing import Any, Optional


SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import collect_l3_readonly_evidence_package as evidence_package  # noqa: E402


VALIDATOR_SCHEMA_VERSION = "2026-06-13.readonly-evidence-package-validator.v1"
VALIDATOR_DATE = "2026-06-13"
DEFAULT_PACKAGE_PATH = Path(
    "docs/workflows/workflow-l3-readonly-evidence-package-batch1-data-stable.json"
)
DEFAULT_PACKAGE_MARKDOWN_PATH = Path(
    "docs/workflows/workflow-l3-readonly-evidence-package-batch1-stable.md"
)
VALIDATION_SCOPE = "repository-local manifest/schema/checksum/frontmatter gate"
EXPECTED_CONTENT_POLICY = "manifest-only; source file contents are not embedded"
SHA256_RE = re.compile(r"^[a-f0-9]{64}$")

TOP_LEVEL_REQUIRED_KEYS = (
    "schema_version",
    "created",
    "updated",
    "batch_id",
    "source_plan_schema_version",
    "current_evidence_grade_before_collection",
    "evidence_grade",
    "evidence_grade_scope",
    "collector",
    "repository_commit",
    "network_access_required",
    "external_system_read_performed",
    "live_side_effect_performed",
    "package_content_policy",
    "selected_skill_count",
    "artifact_count",
    "required_artifact_count",
    "optional_artifact_count",
    "blocking_issue_count",
    "strict_gate_status",
    "issues",
    "skill_packages",
)
SKILL_PACKAGE_REQUIRED_KEYS = (
    "skill",
    "evidence_grade_label",
    "evidence_grade_scope",
    "required_artifact_count",
    "optional_artifact_count",
    "artifact_count",
    "side_effect_confirmed_false",
    "artifacts",
)
ARTIFACT_REQUIRED_KEYS = (
    "skill",
    "source_path",
    "evidence_type",
    "collected_at",
    "collector",
    "repository_commit",
    "sha256",
    "size_bytes",
    "source_scope",
    "side_effect_confirmed_false",
    "evidence_grade_label",
)
FORBIDDEN_CONTENT_KEYS = {
    "content",
    "contents",
    "body",
    "raw",
    "raw_content",
    "source_content",
    "text",
}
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
class EvidencePackageValidationIssue:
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


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as file_obj:
        for chunk in iter(lambda: file_obj.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def sha256_git_blob(root: Path, commit: str, source_path: str) -> Optional[str]:
    try:
        blob = subprocess.check_output(
            ["git", "show", f"{commit}:{source_path}"],
            cwd=root,
            stderr=subprocess.DEVNULL,
        )
    except subprocess.CalledProcessError:
        return None
    return hashlib.sha256(blob).hexdigest()


def add_issue(
    issues: list[EvidencePackageValidationIssue],
    *,
    code: str,
    path: str,
    message: str,
) -> None:
    issues.append(
        EvidencePackageValidationIssue(
            severity="error",
            code=code,
            path=path,
            message=message,
        )
    )


def is_non_empty_string(value: Any) -> bool:
    return isinstance(value, str) and bool(value.strip())


def is_non_negative_int(value: Any) -> bool:
    return isinstance(value, int) and value >= 0 and not isinstance(value, bool)


def load_package_json(
    package_path: Path,
    root: Path,
    issues: list[EvidencePackageValidationIssue],
) -> Optional[dict[str, Any]]:
    if not package_path.is_file():
        add_issue(
            issues,
            code="L3PKGV000",
            path=rel(package_path, root),
            message="evidence package JSON file does not exist",
        )
        return None

    try:
        payload = json.loads(package_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        add_issue(
            issues,
            code="L3PKGV001",
            path=rel(package_path, root),
            message=f"invalid JSON: {exc}",
        )
        return None

    if not isinstance(payload, dict):
        add_issue(
            issues,
            code="L3PKGV002",
            path=rel(package_path, root),
            message="evidence package payload must be a JSON object",
        )
        return None
    return payload


def validate_exact_keys(
    payload: dict[str, Any],
    *,
    required_keys: tuple[str, ...],
    path_label: str,
    missing_code: str,
    unknown_code: str,
    issues: list[EvidencePackageValidationIssue],
) -> None:
    required = set(required_keys)
    for key in required_keys:
        if key not in payload:
            add_issue(
                issues,
                code=missing_code,
                path=path_label,
                message=f"missing required key: {key}",
            )

    for key in sorted(set(payload) - required):
        code = "L3PKGV023" if key in FORBIDDEN_CONTENT_KEYS else unknown_code
        add_issue(
            issues,
            code=code,
            path=path_label,
            message=f"unknown or forbidden key: {key}",
        )


def validate_top_level_contract(
    package: dict[str, Any],
    path_label: str,
    issues: list[EvidencePackageValidationIssue],
) -> None:
    validate_exact_keys(
        package,
        required_keys=TOP_LEVEL_REQUIRED_KEYS,
        path_label=path_label,
        missing_code="L3PKGV003",
        unknown_code="L3PKGV004",
        issues=issues,
    )

    if package.get("schema_version") != evidence_package.PACKAGE_SCHEMA_VERSION:
        add_issue(
            issues,
            code="L3PKGV005",
            path=path_label,
            message="schema_version does not match the current evidence package contract",
        )
    if package.get("evidence_grade") != evidence_package.EVIDENCE_GRADE:
        add_issue(
            issues,
            code="L3PKGV005",
            path=path_label,
            message=f"evidence_grade must be {evidence_package.EVIDENCE_GRADE}",
        )
    if package.get("evidence_grade_scope") != evidence_package.EVIDENCE_GRADE_SCOPE:
        add_issue(
            issues,
            code="L3PKGV005",
            path=path_label,
            message=f"evidence_grade_scope must be {evidence_package.EVIDENCE_GRADE_SCOPE}",
        )
    if package.get("package_content_policy") != EXPECTED_CONTENT_POLICY:
        add_issue(
            issues,
            code="L3PKGV005",
            path=path_label,
            message=f"package_content_policy must be {EXPECTED_CONTENT_POLICY}",
        )

    for key in (
        "network_access_required",
        "external_system_read_performed",
        "live_side_effect_performed",
    ):
        if package.get(key) is not False:
            add_issue(
                issues,
                code="L3PKGV006",
                path=path_label,
                message=f"{key} must be false for repository-local read-only validation",
            )

    for key in (
        "selected_skill_count",
        "artifact_count",
        "required_artifact_count",
        "optional_artifact_count",
        "blocking_issue_count",
    ):
        if key in package and not is_non_negative_int(package[key]):
            add_issue(
                issues,
                code="L3PKGV007",
                path=path_label,
                message=f"{key} must be a non-negative integer",
            )

    if package.get("blocking_issue_count") != 0:
        add_issue(
            issues,
            code="L3PKGV008",
            path=path_label,
            message="blocking_issue_count must be 0 for a stable evidence package",
        )
    if package.get("strict_gate_status") != "pass":
        add_issue(
            issues,
            code="L3PKGV008",
            path=path_label,
            message="strict_gate_status must be pass for a stable evidence package",
        )
    if package.get("issues") not in ([], None):
        add_issue(
            issues,
            code="L3PKGV008",
            path=path_label,
            message="issues must be empty for a stable evidence package",
        )
    if not isinstance(package.get("skill_packages"), list):
        add_issue(
            issues,
            code="L3PKGV009",
            path=path_label,
            message="skill_packages must be a list",
        )


def source_path_is_safe(source_path: str) -> bool:
    parsed = PurePosixPath(source_path)
    return (
        bool(source_path.strip())
        and source_path == source_path.strip()
        and not parsed.is_absolute()
        and ".." not in parsed.parts
    )


def validate_artifact(
    artifact: Any,
    *,
    root: Path,
    package_commit: Any,
    package_skill: str,
    path_label: str,
    seen_source_paths: set[str],
    issues: list[EvidencePackageValidationIssue],
) -> tuple[int, int, int, int]:
    if not isinstance(artifact, dict):
        add_issue(
            issues,
            code="L3PKGV020",
            path=path_label,
            message="artifact must be a JSON object",
        )
        return (0, 0, 0, 0)

    validate_exact_keys(
        artifact,
        required_keys=ARTIFACT_REQUIRED_KEYS,
        path_label=path_label,
        missing_code="L3PKGV021",
        unknown_code="L3PKGV022",
        issues=issues,
    )

    artifact_count = 1
    required_count = 1 if artifact.get("source_scope") == "required" else 0
    optional_count = 1 if artifact.get("source_scope") == "optional" else 0
    if artifact.get("source_scope") not in {"required", "optional"}:
        add_issue(
            issues,
            code="L3PKGV033",
            path=path_label,
            message="source_scope must be required or optional",
        )

    if artifact.get("skill") != package_skill:
        add_issue(
            issues,
            code="L3PKGV024",
            path=path_label,
            message="artifact skill does not match its skill package",
        )
    if artifact.get("evidence_grade_label") != evidence_package.EVIDENCE_GRADE:
        add_issue(
            issues,
            code="L3PKGV034",
            path=path_label,
            message=f"artifact evidence_grade_label must be {evidence_package.EVIDENCE_GRADE}",
        )
    if artifact.get("side_effect_confirmed_false") is not True:
        add_issue(
            issues,
            code="L3PKGV025",
            path=path_label,
            message="artifact side_effect_confirmed_false must be true",
        )
    if artifact.get("repository_commit") != package_commit:
        add_issue(
            issues,
            code="L3PKGV032",
            path=path_label,
            message="artifact repository_commit does not match package repository_commit",
        )

    source_path = artifact.get("source_path")
    if not is_non_empty_string(source_path) or not source_path_is_safe(source_path):
        add_issue(
            issues,
            code="L3PKGV026",
            path=path_label,
            message="artifact source_path must be a safe repository-relative path",
        )
        return (required_count, optional_count, artifact_count, 0)

    if source_path in seen_source_paths:
        add_issue(
            issues,
            code="L3PKGV027",
            path=source_path,
            message="duplicate artifact source_path within the same skill package",
        )
    seen_source_paths.add(source_path)

    expected_type = evidence_package.evidence_type_for(source_path)
    if artifact.get("evidence_type") != expected_type:
        add_issue(
            issues,
            code="L3PKGV028",
            path=source_path,
            message=f"evidence_type must be {expected_type}",
        )

    absolute_path = root / source_path
    if not absolute_path.is_file():
        add_issue(
            issues,
            code="L3PKGV029",
            path=source_path,
            message="artifact source file does not exist",
        )
        return (required_count, optional_count, artifact_count, 0)

    checked = 1
    actual_sha256 = sha256_file(absolute_path)
    if artifact.get("sha256") != actual_sha256 or not isinstance(artifact.get("sha256"), str):
        add_issue(
            issues,
            code="L3PKGV030",
            path=source_path,
            message="artifact sha256 does not match the current repository file",
        )
        checked = 0
    elif not SHA256_RE.match(artifact["sha256"]):
        add_issue(
            issues,
            code="L3PKGV030",
            path=source_path,
            message="artifact sha256 must be a lowercase 64-character hex digest",
        )
        checked = 0

    actual_size = absolute_path.stat().st_size
    if artifact.get("size_bytes") != actual_size:
        add_issue(
            issues,
            code="L3PKGV031",
            path=source_path,
            message="artifact size_bytes does not match the current repository file",
        )
        checked = 0

    if not is_non_empty_string(package_commit):
        add_issue(
            issues,
            code="L3PKGV035",
            path=path_label,
            message="package repository_commit must be a non-empty commit reference",
        )
        checked = 0
    else:
        git_blob_sha256 = sha256_git_blob(root, str(package_commit), source_path)
        if git_blob_sha256 is None:
            add_issue(
                issues,
                code="L3PKGV036",
                path=source_path,
                message=(
                    "artifact source file does not exist at package repository_commit"
                ),
            )
            checked = 0
        elif artifact.get("sha256") != git_blob_sha256:
            add_issue(
                issues,
                code="L3PKGV037",
                path=source_path,
                message=(
                    "artifact sha256 does not match the file stored at package "
                    "repository_commit"
                ),
            )
            checked = 0
    return (required_count, optional_count, artifact_count, checked)


def validate_skill_package(
    skill_package: Any,
    *,
    root: Path,
    package_commit: Any,
    index: int,
    seen_skills: set[str],
    issues: list[EvidencePackageValidationIssue],
) -> tuple[int, int, int, int]:
    path_label = f"skill_packages[{index}]"
    if not isinstance(skill_package, dict):
        add_issue(
            issues,
            code="L3PKGV010",
            path=path_label,
            message="skill package must be a JSON object",
        )
        return (0, 0, 0, 0)

    validate_exact_keys(
        skill_package,
        required_keys=SKILL_PACKAGE_REQUIRED_KEYS,
        path_label=path_label,
        missing_code="L3PKGV011",
        unknown_code="L3PKGV012",
        issues=issues,
    )

    skill = skill_package.get("skill")
    if not is_non_empty_string(skill):
        add_issue(
            issues,
            code="L3PKGV011",
            path=path_label,
            message="skill must be a non-empty string",
        )
        skill = f"<invalid-{index}>"
    if skill in seen_skills:
        add_issue(
            issues,
            code="L3PKGV013",
            path=path_label,
            message=f"duplicate skill package: {skill}",
        )
    seen_skills.add(skill)

    if skill_package.get("evidence_grade_label") != evidence_package.EVIDENCE_GRADE:
        add_issue(
            issues,
            code="L3PKGV014",
            path=path_label,
            message=f"skill package evidence_grade_label must be {evidence_package.EVIDENCE_GRADE}",
        )
    if skill_package.get("evidence_grade_scope") != evidence_package.EVIDENCE_GRADE_SCOPE:
        add_issue(
            issues,
            code="L3PKGV014",
            path=path_label,
            message=f"skill package evidence_grade_scope must be {evidence_package.EVIDENCE_GRADE_SCOPE}",
        )
    if skill_package.get("side_effect_confirmed_false") is not True:
        add_issue(
            issues,
            code="L3PKGV015",
            path=path_label,
            message="skill package side_effect_confirmed_false must be true",
        )

    artifacts = skill_package.get("artifacts")
    if not isinstance(artifacts, list):
        add_issue(
            issues,
            code="L3PKGV016",
            path=path_label,
            message="artifacts must be a list",
        )
        return (0, 0, 0, 0)

    required_count = 0
    optional_count = 0
    artifact_count = 0
    checked_count = 0
    seen_source_paths: set[str] = set()
    for artifact_index, artifact in enumerate(artifacts):
        counts = validate_artifact(
            artifact,
            root=root,
            package_commit=package_commit,
            package_skill=skill,
            path_label=f"{path_label}.artifacts[{artifact_index}]",
            seen_source_paths=seen_source_paths,
            issues=issues,
        )
        required_count += counts[0]
        optional_count += counts[1]
        artifact_count += counts[2]
        checked_count += counts[3]

    expected_counts = {
        "required_artifact_count": required_count,
        "optional_artifact_count": optional_count,
        "artifact_count": artifact_count,
    }
    for key, expected in expected_counts.items():
        if skill_package.get(key) != expected:
            add_issue(
                issues,
                code="L3PKGV016",
                path=path_label,
                message=f"{key} must be {expected}",
            )

    return (required_count, optional_count, artifact_count, checked_count)


def parse_frontmatter(markdown: str) -> Optional[dict[str, str]]:
    if not markdown.startswith("---\n"):
        return None
    end = markdown.find("\n---\n", 4)
    if end == -1:
        return None
    frontmatter: dict[str, str] = {}
    for line in markdown[4:end].splitlines():
        if ":" not in line:
            continue
        key, value = line.split(":", 1)
        frontmatter[key.strip()] = value.strip()
    return frontmatter


def validate_package_markdown(
    markdown_path: Path,
    root: Path,
    issues: list[EvidencePackageValidationIssue],
) -> bool:
    path_label = rel(markdown_path, root)
    if not markdown_path.is_file():
        add_issue(
            issues,
            code="L3PKGV040",
            path=path_label,
            message="package Markdown summary file does not exist",
        )
        return False

    frontmatter = parse_frontmatter(markdown_path.read_text(encoding="utf-8"))
    if frontmatter is None:
        add_issue(
            issues,
            code="L3PKGV041",
            path=path_label,
            message="package Markdown summary must start with valid frontmatter",
        )
        return False

    for key in FRONTMATTER_REQUIRED_KEYS:
        if not is_non_empty_string(frontmatter.get(key)):
            add_issue(
                issues,
                code="L3PKGV042",
                path=path_label,
                message=f"frontmatter missing required key: {key}",
            )
    if frontmatter.get("status") != "stable":
        add_issue(
            issues,
            code="L3PKGV043",
            path=path_label,
            message="frontmatter status must be stable",
        )
    return True


def count_issues(issues: list[EvidencePackageValidationIssue], codes: set[str]) -> int:
    return sum(1 for issue in issues if issue.code in codes)


def build_report(
    root: Path,
    *,
    package_path: Path = DEFAULT_PACKAGE_PATH,
    package_markdown_path: Optional[Path] = DEFAULT_PACKAGE_MARKDOWN_PATH,
) -> dict[str, Any]:
    root = root.resolve()
    resolved_package_path = resolve_path(root, package_path)
    resolved_markdown_path = (
        resolve_path(root, package_markdown_path)
        if package_markdown_path is not None
        else None
    )
    issues: list[EvidencePackageValidationIssue] = []
    package = load_package_json(resolved_package_path, root, issues)

    selected_skill_count = 0
    required_artifact_count = 0
    optional_artifact_count = 0
    artifact_count = 0
    checked_artifact_count = 0
    package_schema_version = ""
    package_commit = ""
    package_grade = ""
    package_grade_scope = ""

    if package is not None:
        path_label = rel(resolved_package_path, root)
        validate_top_level_contract(package, path_label, issues)
        package_schema_version = str(package.get("schema_version", ""))
        package_commit = str(package.get("repository_commit", ""))
        package_grade = str(package.get("evidence_grade", ""))
        package_grade_scope = str(package.get("evidence_grade_scope", ""))

        skill_packages = package.get("skill_packages")
        if isinstance(skill_packages, list):
            seen_skills: set[str] = set()
            selected_skill_count = len(skill_packages)
            for index, skill_package in enumerate(skill_packages):
                counts = validate_skill_package(
                    skill_package,
                    root=root,
                    package_commit=package.get("repository_commit"),
                    index=index,
                    seen_skills=seen_skills,
                    issues=issues,
                )
                required_artifact_count += counts[0]
                optional_artifact_count += counts[1]
                artifact_count += counts[2]
                checked_artifact_count += counts[3]

            expected_top_counts = {
                "selected_skill_count": selected_skill_count,
                "required_artifact_count": required_artifact_count,
                "optional_artifact_count": optional_artifact_count,
                "artifact_count": artifact_count,
            }
            for key, expected in expected_top_counts.items():
                if package.get(key) != expected:
                    add_issue(
                        issues,
                        code="L3PKGV007",
                        path=path_label,
                        message=f"{key} must be {expected}",
                    )

    markdown_frontmatter_validated = False
    if resolved_markdown_path is not None:
        markdown_frontmatter_validated = validate_package_markdown(
            resolved_markdown_path,
            root,
            issues,
        )

    checksum_issue_count = count_issues(issues, {"L3PKGV030", "L3PKGV031"})
    commit_object_issue_count = count_issues(
        issues,
        {"L3PKGV035", "L3PKGV036", "L3PKGV037"},
    )
    missing_artifact_count = count_issues(issues, {"L3PKGV029", "L3PKGV036"})
    side_effect_issue_count = count_issues(
        issues,
        {"L3PKGV006", "L3PKGV015", "L3PKGV025"},
    )
    content_policy_issue_count = count_issues(
        issues,
        {"L3PKGV004", "L3PKGV005", "L3PKGV012", "L3PKGV022", "L3PKGV023"},
    )

    return {
        "schema_version": VALIDATOR_SCHEMA_VERSION,
        "created": VALIDATOR_DATE,
        "updated": VALIDATOR_DATE,
        "validated_package_path": rel(resolved_package_path, root),
        "validated_package_markdown_path": (
            rel(resolved_markdown_path, root)
            if resolved_markdown_path is not None
            else ""
        ),
        "validated_package_schema_version": package_schema_version,
        "validated_package_commit": package_commit,
        "evidence_grade": package_grade,
        "evidence_grade_scope": package_grade_scope,
        "validation_scope": VALIDATION_SCOPE,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "selected_skill_count": selected_skill_count,
        "artifact_count": artifact_count,
        "required_artifact_count": required_artifact_count,
        "optional_artifact_count": optional_artifact_count,
        "checked_artifact_count": checked_artifact_count,
        "markdown_frontmatter_validated": markdown_frontmatter_validated,
        "schema_issue_count": len(issues),
        "checksum_issue_count": checksum_issue_count,
        "commit_object_issue_count": commit_object_issue_count,
        "missing_artifact_count": missing_artifact_count,
        "side_effect_issue_count": side_effect_issue_count,
        "content_policy_issue_count": content_policy_issue_count,
        "strict_gate_status": "pass" if not issues else "fail",
        "issues": [asdict(issue) for issue in issues],
    }


def render_markdown(report: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: L3 本地只读证据包校验报告\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: l3-readonly-evidence-package-validator\n"
            "status: stable\n"
            f"created: {VALIDATOR_DATE}\n"
            f"updated: {VALIDATOR_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    issue_rows = "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in report["issues"]
    )
    if not issue_rows:
        issue_rows = "- 未发现 L3 本地只读证据包校验问题。"

    return (
        frontmatter
        + "# L3 本地只读证据包校验报告\n\n"
        + "## 1. 证据边界\n\n"
        + "本报告由 `layout/scripts/validate_l3_readonly_evidence_package.py` 读取仓库本地证据包和本地 artifact 生成。\n\n"
        + f"校验范围：`{report['validation_scope']}`。\n\n"
        + f"被校验证据等级：`{report['evidence_grade']}`，范围：`{report['evidence_grade_scope']}`。\n\n"
        + "本报告只证明指定 evidence package 的 schema、manifest-only 策略、frontmatter、artifact 存在性、size 和 sha256 在当前仓库可复核；不证明外部生产系统、客户数据、平台账号、审批授权或 live side effect。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Evidence package JSON: `{report['validated_package_path']}`\n"
        + f"- Evidence package Markdown: `{report['validated_package_markdown_path']}`\n"
        + f"- Evidence package schema: `{report['validated_package_schema_version']}`\n"
        + f"- Evidence package commit: `{report['validated_package_commit']}`\n"
        + f"- Selected skills: {report['selected_skill_count']}\n"
        + f"- Artifact count: {report['artifact_count']}\n"
        + f"- Checked artifacts: {report['checked_artifact_count']}\n"
        + f"- Required artifacts: {report['required_artifact_count']}\n"
        + f"- Optional artifacts: {report['optional_artifact_count']}\n"
        + f"- Markdown frontmatter validated: `{report['markdown_frontmatter_validated']}`\n"
        + f"- Network access required: `{report['network_access_required']}`\n"
        + f"- External system read performed: `{report['external_system_read_performed']}`\n"
        + f"- Live side effect performed: `{report['live_side_effect_performed']}`\n"
        + f"- Schema issues: {report['schema_issue_count']}\n"
        + f"- Checksum issues: {report['checksum_issue_count']}\n"
        + f"- Commit object issues: {report['commit_object_issue_count']}\n"
        + f"- Missing artifacts: {report['missing_artifact_count']}\n"
        + f"- Side effect issues: {report['side_effect_issue_count']}\n"
        + f"- Content policy issues: {report['content_policy_issue_count']}\n"
        + f"- Strict gate status: {report['strict_gate_status']}\n\n"
        + "## 3. Gate Issues\n\n"
        + f"{issue_rows}\n\n"
        + "## 4. 推荐质量门禁\n\n"
        + "```bash\n"
        + "python3 layout/scripts/validate_l3_readonly_evidence_package.py --root . --strict\n"
        + "python3 layout/scripts/collect_l3_readonly_evidence_package.py --root . --strict\n"
        + "python3 -m pytest tests/layout\n"
        + "```\n\n"
        + "该门禁只验证 repository-local read-only evidence package；不授权任何外部读取或 live action。\n"
    )


def write_report(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--package", type=Path, default=DEFAULT_PACKAGE_PATH)
    parser.add_argument("--package-md", type=Path, default=DEFAULT_PACKAGE_MARKDOWN_PATH)
    parser.add_argument("--skip-package-md", action="store_true")
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    report = build_report(
        root,
        package_path=args.package,
        package_markdown_path=None if args.skip_package_md else args.package_md,
    )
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
