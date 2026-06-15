#!/usr/bin/env python3
"""Build a registry for repository-local L3 read-only evidence packages."""

import argparse
import hashlib
import json
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Optional


SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import collect_l3_readonly_evidence_package as evidence_package  # noqa: E402
import validate_l3_readonly_evidence_package as package_validator  # noqa: E402


REGISTRY_SCHEMA_VERSION = "2026-06-13.readonly-evidence-registry.v1"
REGISTRY_DATE = "2026-06-13"
DEFAULT_PACKAGE_GLOB = (
    "docs/workflows/workflow-l3-readonly-evidence-package-batch*-data-stable.json"
)
REGISTRY_SCOPE = "repository-local evidence package registry"
REGISTRY_CONTENT_POLICY = "registry-only; source file contents are not embedded"
EVIDENCE_BOUNDARY = (
    "repository-local artifacts only; no external system read, customer data, "
    "platform account, approval record, or live side effect is proven"
)


@dataclass(frozen=True)
class EvidenceRegistryIssue:
    severity: str
    code: str
    path: str
    message: str


def rel(path: Path, root: Path) -> str:
    try:
        return path.resolve().relative_to(root.resolve()).as_posix()
    except ValueError:
        return path.as_posix()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as file_obj:
        for chunk in iter(lambda: file_obj.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def add_issue(
    issues: list[EvidenceRegistryIssue],
    *,
    code: str,
    path: str,
    message: str,
) -> None:
    issues.append(
        EvidenceRegistryIssue(
            severity="error",
            code=code,
            path=path,
            message=message,
        )
    )


def markdown_path_for(package_json_path: Path) -> Path:
    name = package_json_path.name
    if name.endswith("-data-stable.json"):
        return package_json_path.with_name(name.replace("-data-stable.json", "-stable.md"))
    return package_json_path.with_suffix(".md")


def validator_command(package_json_path: str, package_markdown_path: str) -> str:
    return (
        "python3 layout/scripts/validate_l3_readonly_evidence_package.py "
        f"--root . --package {package_json_path} --package-md {package_markdown_path} --strict"
    )


def load_json_object(path: Path) -> Optional[dict[str, Any]]:
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None
    if not isinstance(payload, dict):
        return None
    return payload


def build_registry_entry(
    root: Path,
    package_json_path: Path,
    issues: list[EvidenceRegistryIssue],
) -> dict[str, Any]:
    package_markdown_path = markdown_path_for(package_json_path)
    package_json_rel = rel(package_json_path, root)
    package_markdown_rel = rel(package_markdown_path, root)
    payload = load_json_object(package_json_path)
    validation_report = package_validator.build_report(
        root,
        package_path=package_json_path,
        package_markdown_path=package_markdown_path,
    )

    if validation_report["schema_issue_count"] > 0:
        add_issue(
            issues,
            code="L3REG002",
            path=package_json_rel,
            message=(
                "evidence package validator reported "
                f"{validation_report['schema_issue_count']} issue(s)"
            ),
        )

    markdown_sha256 = ""
    if package_markdown_path.is_file():
        markdown_sha256 = sha256_file(package_markdown_path)

    skill_names: list[str] = []
    package_content_policy = ""
    if payload is not None:
        skill_names = [
            item.get("skill", "")
            for item in payload.get("skill_packages", [])
            if isinstance(item, dict) and item.get("skill")
        ]
        package_content_policy = str(payload.get("package_content_policy", ""))

    return {
        "batch_id": (payload or {}).get("batch_id", ""),
        "package_json_path": package_json_rel,
        "package_markdown_path": package_markdown_rel,
        "package_json_sha256": sha256_file(package_json_path)
        if package_json_path.is_file()
        else "",
        "package_markdown_sha256": markdown_sha256,
        "validator_command": validator_command(package_json_rel, package_markdown_rel),
        "package_schema_version": validation_report["validated_package_schema_version"],
        "repository_commit": validation_report["validated_package_commit"],
        "evidence_grade": validation_report["evidence_grade"],
        "evidence_grade_scope": validation_report["evidence_grade_scope"],
        "evidence_boundary": EVIDENCE_BOUNDARY,
        "package_content_policy": package_content_policy,
        "selected_skill_count": validation_report["selected_skill_count"],
        "artifact_count": validation_report["artifact_count"],
        "required_artifact_count": validation_report["required_artifact_count"],
        "optional_artifact_count": validation_report["optional_artifact_count"],
        "checked_artifact_count": validation_report["checked_artifact_count"],
        "validation_issue_count": validation_report["schema_issue_count"],
        "validation_strict_gate_status": validation_report["strict_gate_status"],
        "network_access_required": validation_report["network_access_required"],
        "external_system_read_performed": validation_report[
            "external_system_read_performed"
        ],
        "live_side_effect_performed": validation_report["live_side_effect_performed"],
        "skill_names": skill_names,
    }


def discover_package_paths(root: Path, package_glob: str) -> list[Path]:
    return sorted(root.glob(package_glob))


def build_registry(
    root: Path,
    *,
    package_glob: str = DEFAULT_PACKAGE_GLOB,
) -> dict[str, Any]:
    root = root.resolve()
    issues: list[EvidenceRegistryIssue] = []
    package_paths = discover_package_paths(root, package_glob)
    if not package_paths:
        add_issue(
            issues,
            code="L3REG001",
            path=package_glob,
            message="no evidence package JSON files matched the registry glob",
        )

    package_entries = [
        build_registry_entry(root, package_path, issues)
        for package_path in package_paths
    ]

    seen_batch_ids: set[str] = set()
    for entry in package_entries:
        batch_id = entry["batch_id"]
        if not batch_id:
            add_issue(
                issues,
                code="L3REG003",
                path=entry["package_json_path"],
                message="registry entry is missing batch_id",
            )
            continue
        if batch_id in seen_batch_ids:
            add_issue(
                issues,
                code="L3REG004",
                path=entry["package_json_path"],
                message=f"duplicate evidence package batch_id: {batch_id}",
            )
        seen_batch_ids.add(batch_id)

    return {
        "schema_version": REGISTRY_SCHEMA_VERSION,
        "created": REGISTRY_DATE,
        "updated": REGISTRY_DATE,
        "registry_scope": REGISTRY_SCOPE,
        "registry_content_policy": REGISTRY_CONTENT_POLICY,
        "evidence_grade": evidence_package.EVIDENCE_GRADE,
        "evidence_grade_scope": evidence_package.EVIDENCE_GRADE_SCOPE,
        "evidence_boundary": EVIDENCE_BOUNDARY,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "package_glob": package_glob,
        "package_count": len(package_entries),
        "batch_ids": [entry["batch_id"] for entry in package_entries],
        "total_selected_skill_count": sum(
            entry["selected_skill_count"] for entry in package_entries
        ),
        "total_artifact_count": sum(entry["artifact_count"] for entry in package_entries),
        "total_required_artifact_count": sum(
            entry["required_artifact_count"] for entry in package_entries
        ),
        "total_optional_artifact_count": sum(
            entry["optional_artifact_count"] for entry in package_entries
        ),
        "total_checked_artifact_count": sum(
            entry["checked_artifact_count"] for entry in package_entries
        ),
        "package_validation_issue_count": sum(
            entry["validation_issue_count"] for entry in package_entries
        ),
        "blocking_issue_count": len(issues),
        "strict_gate_status": "pass" if not issues else "fail",
        "issues": [asdict(issue) for issue in issues],
        "packages": package_entries,
    }


def render_markdown(registry: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: L3 本地只读证据包 Registry\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: l3-readonly-evidence-package-registry\n"
            "status: stable\n"
            f"created: {REGISTRY_DATE}\n"
            f"updated: {REGISTRY_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    package_rows = "\n".join(
        "| `{batch_id}` | `{json_path}` | `{md_path}` | {skills} | {artifacts} | {checked} | `{status}` |".format(
            batch_id=entry["batch_id"],
            json_path=entry["package_json_path"],
            md_path=entry["package_markdown_path"],
            skills=entry["selected_skill_count"],
            artifacts=entry["artifact_count"],
            checked=entry["checked_artifact_count"],
            status=entry["validation_strict_gate_status"],
        )
        for entry in registry["packages"]
    )
    if not package_rows:
        package_rows = "| none | none | none | 0 | 0 | 0 | `none` |"

    command_rows = "\n".join(
        f"- `{entry['batch_id']}`: `{entry['validator_command']}`"
        for entry in registry["packages"]
    )
    if not command_rows:
        command_rows = "- none"

    issue_rows = "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in registry["issues"]
    )
    if not issue_rows:
        issue_rows = "- 未发现 L3 本地只读证据包 registry 阻断项。"

    return (
        frontmatter
        + "# L3 本地只读证据包 Registry\n\n"
        + "## 1. 证据边界\n\n"
        + "本 registry 由 `layout/scripts/build_l3_readonly_evidence_registry.py` 读取仓库本地证据包生成，并逐包调用 `validate_l3_readonly_evidence_package.py` 校验。\n\n"
        + f"Registry scope: `{registry['registry_scope']}`。\n\n"
        + f"证据等级：`{registry['evidence_grade']}`，范围：`{registry['evidence_grade_scope']}`。\n\n"
        + f"证据边界：{registry['evidence_boundary']}。\n\n"
        + "本 registry 只登记 package manifest、checksum、validator 命令和计数；不嵌入源文件正文，不证明外部生产系统、客户数据、平台账号、审批授权或 live side effect。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Package count: {registry['package_count']}\n"
        + f"- Batch IDs: `{', '.join(registry['batch_ids'])}`\n"
        + f"- Total selected skills: {registry['total_selected_skill_count']}\n"
        + f"- Total artifacts: {registry['total_artifact_count']}\n"
        + f"- Total checked artifacts: {registry['total_checked_artifact_count']}\n"
        + f"- Total required artifacts: {registry['total_required_artifact_count']}\n"
        + f"- Total optional artifacts: {registry['total_optional_artifact_count']}\n"
        + f"- Package validation issues: {registry['package_validation_issue_count']}\n"
        + f"- Blocking issues: {registry['blocking_issue_count']}\n"
        + f"- Strict gate status: {registry['strict_gate_status']}\n"
        + f"- Registry content policy: `{registry['registry_content_policy']}`\n\n"
        + "## 3. Packages\n\n"
        + "| Batch | JSON | Markdown | Skills | Artifacts | Checked | Validation |\n"
        + "|---|---|---|---:|---:|---:|---|\n"
        + f"{package_rows}\n\n"
        + "## 4. Validator Commands\n\n"
        + f"{command_rows}\n\n"
        + "## 5. Gate Issues\n\n"
        + f"{issue_rows}\n\n"
        + "## 6. 推荐质量门禁\n\n"
        + "```bash\n"
        + "python3 layout/scripts/build_l3_readonly_evidence_registry.py --root . --strict\n"
        + "python3 layout/scripts/validate_l3_readonly_evidence_package.py --root . --strict\n"
        + "python3 layout/scripts/validate_l3_readonly_evidence_package.py --root . --package docs/workflows/workflow-l3-readonly-evidence-package-batch2-data-stable.json --package-md docs/workflows/workflow-l3-readonly-evidence-package-batch2-stable.md --strict\n"
        + "python3 -m pytest tests/layout\n"
        + "```\n\n"
        + "该门禁只验证 repository-local evidence package registry；不授权任何外部读取或 live action。\n"
    )


def write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--package-glob", default=DEFAULT_PACKAGE_GLOB)
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output-json", type=Path)
    parser.add_argument("--output-md", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    registry = build_registry(root, package_glob=args.package_glob)
    json_content = json.dumps(registry, ensure_ascii=False, indent=2) + "\n"
    markdown_content = render_markdown(registry, include_frontmatter=args.frontmatter)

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

    if args.strict and registry["blocking_issue_count"] > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
