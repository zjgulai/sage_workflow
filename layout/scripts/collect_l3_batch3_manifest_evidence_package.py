#!/usr/bin/env python3
"""Collect a Batch 3 manifest-backed local evidence package."""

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

import plan_l3_batch3_candidate_strategy as batch3_strategy  # noqa: E402
import validate_l3_batch3_user_export_manifest as manifest_validator  # noqa: E402


PACKAGE_SCHEMA_VERSION = "2026-06-13.l3-batch3-manifest-evidence-package.v1"
PACKAGE_DATE = "2026-06-13"
PACKAGE_ID = "l3-batch3-manifest-backed-evidence-package"
COLLECTOR = "codex"
FIXTURE_EVIDENCE_GRADE = batch3_strategy.CURRENT_EVIDENCE_GRADE
TARGET_EVIDENCE_GRADE = batch3_strategy.TARGET_EVIDENCE_GRADE
FIXTURE_EVIDENCE_SCOPE = "fixture-local redacted export checksum only"
REAL_EVIDENCE_SCOPE = "repository-local user-provided redacted export artifact only"
PACKAGE_CONTENT_POLICY = "manifest-only; source file contents are not embedded"


@dataclass(frozen=True)
class Batch3EvidencePackageIssue:
    severity: str
    code: str
    path: str
    message: str


@dataclass(frozen=True)
class Batch3EvidenceArtifact:
    artifact_type: str
    source_path: str
    sha256: str
    size_bytes: int
    source_scope: str
    content_embedded: bool


def rel(path: Path, root: Path) -> str:
    try:
        return path.resolve().relative_to(root.resolve()).as_posix()
    except ValueError:
        return path.as_posix()


def resolve_path(root: Path, path: str) -> Path:
    candidate = Path(path)
    if candidate.is_absolute():
        return candidate
    return root / candidate


def is_under_root(path: Path, root: Path) -> bool:
    try:
        path.resolve().relative_to(root.resolve())
    except ValueError:
        return False
    return True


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


def add_issue(
    issues: list[Batch3EvidencePackageIssue],
    *,
    code: str,
    path: str,
    message: str,
) -> None:
    issues.append(
        Batch3EvidencePackageIssue(
            severity="error",
            code=code,
            path=path,
            message=message,
        )
    )


def load_manifest(path: Path) -> Optional[dict[str, Any]]:
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return None
    if not isinstance(payload, dict):
        return None
    return payload


def build_artifact(
    *,
    artifact_type: str,
    source_path: str,
    absolute_path: Path,
    source_scope: str,
) -> Batch3EvidenceArtifact:
    return Batch3EvidenceArtifact(
        artifact_type=artifact_type,
        source_path=source_path,
        sha256=sha256_file(absolute_path),
        size_bytes=absolute_path.stat().st_size,
        source_scope=source_scope,
        content_embedded=False,
    )


def evidence_grade_for(fixture_mode: bool) -> str:
    if fixture_mode:
        return FIXTURE_EVIDENCE_GRADE
    return TARGET_EVIDENCE_GRADE


def evidence_scope_for(fixture_mode: bool) -> str:
    if fixture_mode:
        return FIXTURE_EVIDENCE_SCOPE
    return REAL_EVIDENCE_SCOPE


def build_package(
    root: Path,
    *,
    manifest_path: Path,
    fixture_mode: bool = False,
) -> dict[str, Any]:
    root = root.resolve()
    resolved_manifest_path = resolve_path(root, manifest_path.as_posix())
    manifest_path_label = rel(resolved_manifest_path, root)
    issues: list[Batch3EvidencePackageIssue] = []
    artifacts: list[Batch3EvidenceArtifact] = []

    validator_report = manifest_validator.build_report(
        root,
        manifest_path=resolved_manifest_path,
    )
    if validator_report["strict_gate_status"] != "pass":
        add_issue(
            issues,
            code="B3PKGCOL001",
            path=manifest_path_label,
            message="manifest validator strict gate must pass before package collection",
        )

    manifest = load_manifest(resolved_manifest_path)
    if manifest is None:
        add_issue(
            issues,
            code="B3PKGCOL002",
            path=manifest_path_label,
            message="manifest JSON could not be loaded for package collection",
        )
        manifest = {}

    if manifest.get("template_manifest") is True:
        add_issue(
            issues,
            code="B3PKGCOL003",
            path=f"{manifest_path_label}.template_manifest",
            message="template manifests cannot be collected as evidence packages",
        )

    source_file_path = str(manifest.get("source_file_path", ""))
    source_file_size_declared = manifest.get("source_file_size_bytes")
    source_file_sha_declared = str(manifest.get("sha256", ""))
    source_file_size_observed: Optional[int] = None
    source_file_sha_observed = ""
    source_file_bytes_read_for_checksum = False

    if source_file_path:
        resolved_source_path = resolve_path(root, source_file_path)
        if not is_under_root(resolved_source_path, root):
            add_issue(
                issues,
                code="B3PKGCOL005",
                path=source_file_path,
                message="referenced source file must stay under the repository root",
            )
        elif not resolved_source_path.is_file():
            add_issue(
                issues,
                code="B3PKGCOL004",
                path=source_file_path,
                message="referenced redacted export file does not exist",
            )
        else:
            source_file_size_observed = resolved_source_path.stat().st_size
            source_file_sha_observed = sha256_file(resolved_source_path)
            source_file_bytes_read_for_checksum = True
            if source_file_size_declared != source_file_size_observed:
                add_issue(
                    issues,
                    code="B3PKGCOL006",
                    path=source_file_path,
                    message="referenced redacted export file size does not match manifest",
                )
            if source_file_sha_declared != source_file_sha_observed:
                add_issue(
                    issues,
                    code="B3PKGCOL007",
                    path=source_file_path,
                    message="referenced redacted export sha256 does not match manifest",
                )
            artifacts.append(
                build_artifact(
                    artifact_type="redacted_export_snapshot",
                    source_path=rel(resolved_source_path, root),
                    absolute_path=resolved_source_path,
                    source_scope="manifest-referenced",
                )
            )

    if resolved_manifest_path.is_file() and is_under_root(resolved_manifest_path, root):
        artifacts.append(
            build_artifact(
                artifact_type="user_provided_manifest",
                source_path=manifest_path_label,
                absolute_path=resolved_manifest_path,
                source_scope="package-input",
            )
        )

    commit = repository_commit(root)
    strict_gate_status = "pass" if not issues else "fail"
    return {
        "schema_version": PACKAGE_SCHEMA_VERSION,
        "created": PACKAGE_DATE,
        "updated": PACKAGE_DATE,
        "package_id": PACKAGE_ID,
        "collection_mode": "fixture-dry-run" if fixture_mode else "manifest-backed-local",
        "fixture_mode": fixture_mode,
        "collector": COLLECTOR,
        "repository_commit": commit,
        "manifest_path": manifest_path_label,
        "manifest_validator_status": validator_report["strict_gate_status"],
        "manifest_template_mode": manifest.get("template_manifest") is True,
        "manifest_id": str(manifest.get("manifest_id", "")),
        "skill": str(manifest.get("skill", "")),
        "source_type": str(manifest.get("source_type", "")),
        "source_system": str(manifest.get("source_system", "")),
        "source_file_path": source_file_path,
        "source_file_size_bytes_declared": source_file_size_declared,
        "source_file_size_bytes_observed": source_file_size_observed,
        "source_file_sha256_declared": source_file_sha_declared,
        "source_file_sha256_observed": source_file_sha_observed,
        "current_evidence_grade_before_collection": FIXTURE_EVIDENCE_GRADE,
        "target_evidence_grade_after_package_collection": TARGET_EVIDENCE_GRADE,
        "evidence_grade": evidence_grade_for(fixture_mode),
        "evidence_grade_scope": evidence_scope_for(fixture_mode),
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "file_move_performed": False,
        "archive_performed": False,
        "source_file_bytes_read_for_checksum": source_file_bytes_read_for_checksum,
        "source_file_content_embedded": False,
        "package_content_policy": PACKAGE_CONTENT_POLICY,
        "artifact_count": len(artifacts),
        "blocking_issue_count": len(issues),
        "strict_gate_status": strict_gate_status,
        "issues": [asdict(issue) for issue in issues],
        "artifacts": [asdict(artifact) for artifact in artifacts],
    }


def render_artifact_rows(artifacts: list[dict[str, Any]]) -> str:
    if not artifacts:
        return "| none | none | 0 | none |"
    return "\n".join(
        "| `{artifact_type}` | `{source_path}` | {size_bytes} | `{source_scope}` |".format(
            artifact_type=artifact["artifact_type"],
            source_path=artifact["source_path"],
            size_bytes=artifact["size_bytes"],
            source_scope=artifact["source_scope"],
        )
        for artifact in artifacts
    )


def render_issue_rows(issues: list[dict[str, Any]]) -> str:
    if not issues:
        return "- 未发现 Batch 3 manifest evidence package collector 阻断项。"
    return "\n".join(
        f"- [{issue['severity']}] {issue['code']} `{issue['path']}`: {issue['message']}"
        for issue in issues
    )


def render_collection_command(package: dict[str, Any]) -> str:
    fixture_mode_flag = " --fixture-mode" if package["fixture_mode"] else ""
    return (
        "python3 layout/scripts/collect_l3_batch3_manifest_evidence_package.py "
        f"--root . --manifest {package['manifest_path']}{fixture_mode_flag} --strict"
    )


def render_gate_boundary_note(package: dict[str, Any]) -> str:
    if package["fixture_mode"]:
        return "fixture 模式不得写成真实用户导出、生产读取或 L3 晋升。"
    return (
        "manifest-backed-local 模式只支持 repository-local artifact 证据；"
        "不得写成外部系统读取、客户授权或 live side effect。"
    )


def render_markdown(package: dict[str, Any], *, include_frontmatter: bool = False) -> str:
    frontmatter = ""
    if include_frontmatter:
        frontmatter = (
            "---\n"
            "title: L3 Batch 3 Manifest Evidence Package Collector 报告\n"
            "doc_type: workflow\n"
            "module: skills-governance\n"
            "topic: l3-batch3-manifest-evidence-package-collector\n"
            "status: stable\n"
            f"created: {PACKAGE_DATE}\n"
            f"updated: {PACKAGE_DATE}\n"
            "owner: self\n"
            "source: human+ai\n"
            "---\n\n"
        )

    return (
        frontmatter
        + "# L3 Batch 3 Manifest Evidence Package Collector 报告\n\n"
        + "## 1. 证据边界\n\n"
        + "本报告由 `layout/scripts/collect_l3_batch3_manifest_evidence_package.py` 读取 manifest 和本地脱敏导出文件 metadata 生成。\n\n"
        + f"Collection mode: `{package['collection_mode']}`。\n\n"
        + f"证据等级：`{package['evidence_grade']}`，范围：`{package['evidence_grade_scope']}`。\n\n"
        + "collector 只读取本地文件 bytes 计算 size 和 sha256；不嵌入 source file 正文，不移动文件，不归档，不连接外部系统，不证明客户授权或 live side effect。\n\n"
        + "## 2. 汇总指标\n\n"
        + f"- Package ID: `{package['package_id']}`\n"
        + f"- Manifest: `{package['manifest_path']}`\n"
        + f"- Manifest validator status: `{package['manifest_validator_status']}`\n"
        + f"- Fixture mode: `{package['fixture_mode']}`\n"
        + f"- Skill: `{package['skill']}`\n"
        + f"- Source type: `{package['source_type']}`\n"
        + f"- Source file: `{package['source_file_path']}`\n"
        + f"- Declared size bytes: {package['source_file_size_bytes_declared']}\n"
        + f"- Observed size bytes: {package['source_file_size_bytes_observed']}\n"
        + f"- Declared sha256: `{package['source_file_sha256_declared']}`\n"
        + f"- Observed sha256: `{package['source_file_sha256_observed']}`\n"
        + f"- Source file bytes read for checksum: `{package['source_file_bytes_read_for_checksum']}`\n"
        + f"- Source file content embedded: `{package['source_file_content_embedded']}`\n"
        + f"- File move performed: `{package['file_move_performed']}`\n"
        + f"- Archive performed: `{package['archive_performed']}`\n"
        + f"- Network access required: `{package['network_access_required']}`\n"
        + f"- External system read performed: `{package['external_system_read_performed']}`\n"
        + f"- Live side effect performed: `{package['live_side_effect_performed']}`\n"
        + f"- Artifact count: {package['artifact_count']}\n"
        + f"- Blocking issues: {package['blocking_issue_count']}\n"
        + f"- Strict gate status: {package['strict_gate_status']}\n\n"
        + "## 3. Artifacts\n\n"
        + "| Type | Source Path | Size Bytes | Scope |\n"
        + "|---|---|---:|---|\n"
        + f"{render_artifact_rows(package['artifacts'])}\n\n"
        + "## 4. Gate Issues\n\n"
        + f"{render_issue_rows(package['issues'])}\n\n"
        + "## 5. 推荐质量门禁\n\n"
        + "```bash\n"
        + f"{render_collection_command(package)}\n"
        + "python3 layout/scripts/validate_l3_batch3_user_export_manifest.py --root . --manifest "
        + f"{package['manifest_path']} --strict\n"
        + "python3 -m pytest tests/layout -k batch3_manifest_evidence_package\n"
        + "```\n\n"
        + "该门禁只验证 manifest-backed local evidence package collector；"
        + f"{render_gate_boundary_note(package)}\n"
    )


def write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(content, encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--manifest", type=Path, required=True)
    parser.add_argument("--fixture-mode", action="store_true")
    parser.add_argument("--json", action="store_true")
    parser.add_argument("--frontmatter", action="store_true")
    parser.add_argument("--output-json", type=Path)
    parser.add_argument("--output-md", type=Path)
    parser.add_argument("--strict", action="store_true")
    args = parser.parse_args()

    root = args.root.resolve()
    package = build_package(
        root,
        manifest_path=args.manifest,
        fixture_mode=args.fixture_mode,
    )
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
