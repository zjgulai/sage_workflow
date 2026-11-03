#!/usr/bin/env python3
"""Compile the fail-closed runtime Skill registry.

The registry is a generated, machine-readable projection. It does not replace
the authoring sources:

* ``skills/*/SKILL.md`` owns identity, version, description, and explicit
  runtime declarations.
* ``layout/skills_structure.csv`` owns the curated business classification.
* ``layout/routing_rules.yaml`` and ``layout/graph-testing/*.csv`` own routing
  and graph topology.

Missing security or execution declarations stay explicitly unclassified. The
compiler never infers permissions, side effects, risk, or typed contracts from
natural-language prose.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import re
import sys
from collections import Counter
from pathlib import Path
from typing import Any, Iterable

try:
    import yaml  # type: ignore
except ImportError:
    sys.stderr.write("PyYAML is required to build the runtime registry.\n")
    raise SystemExit(1)


REGISTRY_VERSION = "1.1.0"
FRONTMATTER_RE = re.compile(r"^---\s*\n(.*?)\n---\s*\n", re.DOTALL)
ENTRYPOINT_CANDIDATES = ("scripts/core.py", "scripts/run.py")
TRIGGER_KEYS = ("keywords", "phrases", "contexts")
LIST_SPLIT_RE = re.compile(r"[;,；，|]\s*")
RISK_LEVELS = {"low", "medium", "high", "critical", "unclassified"}
NETWORK_ACCESS_LEVELS = {"denied", "restricted", "allowed", "unknown"}
RELATIONSHIP_ALIASES = {
    "file-history": "file-history-manager",
    "marketingskills": "mkt-main-hub",
}


class RegistryError(ValueError):
    """Raised when canonical inventory sources cannot be reconciled."""


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(64 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def split_frontmatter(content: str, source: Path) -> tuple[dict[str, Any], str]:
    match = FRONTMATTER_RE.match(content)
    if not match:
        raise RegistryError(f"{source}: missing YAML frontmatter")
    try:
        raw = yaml.safe_load(match.group(1)) or {}
    except yaml.YAMLError as exc:
        raise RegistryError(f"{source}: invalid YAML frontmatter: {exc}") from exc
    if not isinstance(raw, dict):
        raise RegistryError(f"{source}: frontmatter must be an object")
    return raw, content[match.end() :]


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, list):
        value = " ".join(str(item) for item in value)
    text = str(value).replace("\r", " ").replace("\n", " ")
    return re.sub(r"\s+", " ", text).strip()


def normalize_list(value: Any) -> list[str]:
    if value is None:
        return []
    if isinstance(value, str):
        values: Iterable[Any] = LIST_SPLIT_RE.split(value)
    elif isinstance(value, (list, tuple, set)):
        values = value
    else:
        values = (value,)

    result: list[str] = []
    for item in values:
        text = normalize_text(item)
        if text and text not in result:
            result.append(text)
    return result


def normalize_triggers(value: Any) -> dict[str, list[str]]:
    result = {key: [] for key in TRIGGER_KEYS}
    if isinstance(value, dict):
        for key in TRIGGER_KEYS:
            result[key] = normalize_list(value.get(key))
    elif value is not None:
        # Historical list-style triggers are retained as keywords, but remain
        # explicit declarations rather than prose-derived guesses.
        result["keywords"] = normalize_list(value)
    return result


def load_catalog(path: Path) -> dict[str, dict[str, str]]:
    with path.open(encoding="utf-8-sig", newline="") as stream:
        rows = list(csv.DictReader(stream))

    catalog: dict[str, dict[str, str]] = {}
    for line_number, row in enumerate(rows, start=2):
        name = (row.get("name") or "").strip()
        if not name:
            raise RegistryError(f"{path}:{line_number}: missing name")
        if name in catalog:
            raise RegistryError(f"{path}:{line_number}: duplicate skill {name}")
        catalog[name] = {key: (value or "").strip() for key, value in row.items()}
    return catalog


def load_optional_yaml(path: Path) -> dict[str, Any]:
    if not path.exists():
        return {}
    try:
        value = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    except yaml.YAMLError as exc:
        raise RegistryError(f"{path}: invalid YAML: {exc}") from exc
    return value if isinstance(value, dict) else {}


def manifest_identity(manifest: dict[str, Any]) -> tuple[str, str]:
    nested_value = manifest.get("skill")
    nested = nested_value if isinstance(nested_value, dict) else {}
    name = nested.get("name") or manifest.get("name") or ""
    version = nested.get("version") or manifest.get("version") or ""
    return normalize_text(name), normalize_text(version)


def declared_source(value: Any) -> Any:
    if isinstance(value, (str, int, float, bool)) or value is None:
        return value
    if isinstance(value, list):
        return [declared_source(item) for item in value]
    if isinstance(value, dict):
        return {str(key): declared_source(item) for key, item in value.items()}
    return normalize_text(value)


def count_files(path: Path, patterns: tuple[str, ...] = ("*",)) -> int:
    if not path.is_dir():
        return 0
    files: set[Path] = set()
    for pattern in patterns:
        files.update(candidate for candidate in path.rglob(pattern) if candidate.is_file())
    return sum(
        1
        for candidate in files
        if "__pycache__" not in candidate.parts
        and candidate.name not in {".DS_Store", ".gitkeep"}
    )


def find_entrypoint(skill_dir: Path) -> str | None:
    for relative in ENTRYPOINT_CANDIDATES:
        if (skill_dir / relative).is_file():
            return relative
    return None


def explicit_schema(
    frontmatter: dict[str, Any], source: Path, *keys: str
) -> dict[str, Any] | None:
    for key in keys:
        if key not in frontmatter:
            continue
        value = frontmatter[key]
        if not isinstance(value, dict):
            raise RegistryError(f"{source}: {key} must be an object")
        return value
    return None


def runtime_declaration(frontmatter: dict[str, Any], source: Path) -> dict[str, Any]:
    runtime = frontmatter.get("runtime")
    if runtime is None:
        return {}
    if not isinstance(runtime, dict):
        raise RegistryError(f"{source}: runtime must be an object")
    return runtime


def runtime_value_with_source(
    runtime: dict[str, Any],
    frontmatter: dict[str, Any],
    field: str,
    legacy_frontmatter_keys: tuple[str, ...] = (),
) -> tuple[Any, str]:
    """Return a policy value and the declaration path that supplied it."""
    if field in runtime:
        return runtime.get(field), f"runtime.{field}"
    for key in legacy_frontmatter_keys:
        if key in frontmatter:
            return frontmatter.get(key), key
    return None, "default_fail_closed"


def normalize_runtime_list(value: Any, field: str, source: Path) -> list[str]:
    if value is None:
        return []
    if not isinstance(value, list) or any(not isinstance(item, str) for item in value):
        raise RegistryError(f"{source}: runtime.{field} must be a list of strings")
    return normalize_list(value)


def canonical_relationship_name(name: str) -> str:
    normalized = normalize_text(name)
    return RELATIONSHIP_ALIASES.get(normalized, normalized)


def build_skill_entry(
    repo_root: Path,
    skill_dir: Path,
    catalog_row: dict[str, str],
    active_names: set[str],
) -> dict[str, Any]:
    skill_file = skill_dir / "SKILL.md"
    content = skill_file.read_text(encoding="utf-8")
    frontmatter, _body = split_frontmatter(content, skill_file)

    declared_name = normalize_text(frontmatter.get("name"))
    if declared_name != skill_dir.name:
        raise RegistryError(
            f"{skill_file}: name={declared_name!r} does not match directory {skill_dir.name!r}"
        )

    version = normalize_text(frontmatter.get("version"))
    if not version:
        raise RegistryError(f"{skill_file}: missing version")
    description = normalize_text(frontmatter.get("description"))
    if not description:
        raise RegistryError(f"{skill_file}: missing description")

    runtime = runtime_declaration(frontmatter, skill_file)
    triggers = normalize_triggers(frontmatter.get("triggers"))
    negative_triggers = normalize_list(
        frontmatter.get("when_not_to_use") or frontmatter.get("negative_triggers")
    )

    input_schema = explicit_schema(
        frontmatter, skill_file, "input_schema", "inputSchema"
    )
    output_schema = explicit_schema(
        frontmatter, skill_file, "output_schema", "outputSchema"
    )
    if (input_schema is None) != (output_schema is None):
        raise RegistryError(
            f"{skill_file}: input_schema and output_schema must be declared together"
        )
    if input_schema is not None and output_schema is not None:
        contract_status = "typed"
    elif catalog_row.get("input") or catalog_row.get("output"):
        contract_status = "summary_only"
    else:
        contract_status = "unclassified"

    allowed_tools_source, allowed_tools_declaration = runtime_value_with_source(
        runtime,
        frontmatter,
        "allowed_tools",
        ("allowed_tools", "allowed-tools"),
    )
    allowed_tools = normalize_runtime_list(
        allowed_tools_source, "allowed_tools", skill_file
    )

    side_effects_source, side_effects_declaration = runtime_value_with_source(
        runtime,
        frontmatter,
        "side_effects",
        ("side_effects",),
    )
    declared_side_effects = normalize_runtime_list(
        side_effects_source, "side_effects", skill_file
    )
    side_effects = declared_side_effects or ["unknown"]
    risk_level_source, risk_level_declaration = runtime_value_with_source(
        runtime,
        frontmatter,
        "risk_level",
        ("risk_level",),
    )
    risk_level = normalize_text(risk_level_source) or "unclassified"
    if risk_level not in RISK_LEVELS:
        raise RegistryError(
            f"{skill_file}: runtime.risk_level must be one of {sorted(RISK_LEVELS)}"
        )
    network_access_source, network_access_declaration = runtime_value_with_source(
        runtime,
        frontmatter,
        "network_access",
    )
    network_access = normalize_text(network_access_source) or "unknown"
    if network_access not in NETWORK_ACCESS_LEVELS:
        raise RegistryError(
            f"{skill_file}: runtime.network_access must be one of "
            f"{sorted(NETWORK_ACCESS_LEVELS)}"
        )
    approval_required, approval_required_declaration = runtime_value_with_source(
        runtime,
        frontmatter,
        "approval_required",
    )
    if approval_required is not None and not isinstance(approval_required, bool):
        raise RegistryError(
            f"{skill_file}: runtime.approval_required must be boolean or null"
        )

    aliases_applied: dict[str, str] = {}
    related: list[str] = []
    raw_related = normalize_list(frontmatter.get("related_skills"))
    raw_related.extend(normalize_list(catalog_row.get("related_skills")))
    for raw_name in raw_related:
        canonical_name = canonical_relationship_name(raw_name)
        if canonical_name != raw_name:
            aliases_applied[raw_name] = canonical_name
        if canonical_name and canonical_name != declared_name and canonical_name not in related:
            related.append(canonical_name)

    raw_parent_skill = normalize_text(frontmatter.get("parent_skill"))
    parent_skill = canonical_relationship_name(raw_parent_skill) if raw_parent_skill else None
    if raw_parent_skill and parent_skill is not None and parent_skill != raw_parent_skill:
        aliases_applied[raw_parent_skill] = parent_skill
    unresolved = sorted(
        name
        for name in related + ([parent_skill] if parent_skill else [])
        if name not in active_names
    )

    manifest_path = skill_dir / ".skill-meta" / "manifest.yaml"
    manifest = load_optional_yaml(manifest_path)
    manifest_name, manifest_version = manifest_identity(manifest)
    manifest_consistent = bool(
        manifest
        and manifest_name == declared_name
        and manifest_version == version
    )

    entrypoint = find_entrypoint(skill_dir)
    relative_skill_dir = skill_dir.relative_to(repo_root).as_posix()
    relative_skill_file = skill_file.relative_to(repo_root).as_posix()
    relative_manifest = (
        manifest_path.relative_to(repo_root).as_posix() if manifest_path.exists() else None
    )

    return {
        "name": declared_name,
        "version": version,
        "status": "active",
        "description": description,
        "classification": {
            "domain": catalog_row.get("business_domain", ""),
            "tech_type": catalog_row.get("tech_type", ""),
            "complexity": normalize_text(frontmatter.get("complexity"))
            or catalog_row.get("complexity", ""),
        },
        "discovery": {
            "triggers": triggers,
            "negative_triggers": negative_triggers,
            "use_cases": catalog_row.get("use_cases", ""),
            "business_scenarios": catalog_row.get("ecommerce_scenarios", ""),
        },
        "contract": {
            "status": contract_status,
            "input_schema": input_schema,
            "output_schema": output_schema,
            "input_summary": catalog_row.get("input", ""),
            "output_summary": catalog_row.get("output", ""),
        },
        "runtime": {
            "entrypoint": entrypoint,
            "executable": entrypoint is not None,
            "allowed_tools": allowed_tools,
            "risk_level": risk_level,
            "side_effects": side_effects,
            "approval_required": approval_required,
            "network_access": network_access,
            "declaration_sources": {
                "allowed_tools": allowed_tools_declaration,
                "risk_level": risk_level_declaration,
                "side_effects": side_effects_declaration,
                "approval_required": approval_required_declaration,
                "network_access": network_access_declaration,
            },
        },
        "relationships": {
            "parent_skill": parent_skill,
            "related_skills": related,
            "aliases_applied": dict(sorted(aliases_applied.items())),
            "unresolved": unresolved,
        },
        "quality": {
            "manifest_exists": manifest_path.exists(),
            "manifest_consistent": manifest_consistent,
            "automated_test_files": count_files(skill_dir / "tests", ("test_*.py",)),
            "eval_report_files": count_files(skill_dir / "eval-reports"),
            "reference_files": count_files(skill_dir / "references"),
            "script_files": count_files(skill_dir / "scripts"),
        },
        "provenance": {
            "skill_dir": relative_skill_dir,
            "skill_file": relative_skill_file,
            "skill_sha256": sha256_file(skill_file),
            "manifest_file": relative_manifest,
            "manifest_name": manifest_name or None,
            "manifest_version": manifest_version or None,
            "declared_source": declared_source(frontmatter.get("source")),
        },
    }


def source_digest(repo_root: Path, relative_path: str) -> str | None:
    path = repo_root / relative_path
    return sha256_file(path) if path.is_file() else None


def build_registry(repo_root: Path) -> dict[str, Any]:
    skills_dir = repo_root / "skills"
    catalog_path = repo_root / "layout" / "skills_structure.csv"
    catalog = load_catalog(catalog_path)

    skill_dirs = sorted(
        path
        for path in skills_dir.iterdir()
        if path.is_dir() and not path.name.startswith(".") and (path / "SKILL.md").is_file()
    )
    directory_names = {path.name for path in skill_dirs}
    catalog_names = set(catalog)
    if directory_names != catalog_names:
        missing_from_catalog = sorted(directory_names - catalog_names)
        missing_from_skills = sorted(catalog_names - directory_names)
        raise RegistryError(
            "canonical inventory mismatch: "
            f"missing_from_catalog={missing_from_catalog}, "
            f"missing_from_skills={missing_from_skills}"
        )

    skills = {
        skill_dir.name: build_skill_entry(
            repo_root,
            skill_dir,
            catalog[skill_dir.name],
            directory_names,
        )
        for skill_dir in skill_dirs
    }

    stats = {
        "total_skills": len(skills),
        "with_structured_triggers": sum(
            any(entry["discovery"]["triggers"].values()) for entry in skills.values()
        ),
        "with_negative_triggers": sum(
            bool(entry["discovery"]["negative_triggers"]) for entry in skills.values()
        ),
        "with_typed_contracts": sum(
            entry["contract"]["status"] == "typed" for entry in skills.values()
        ),
        "with_runtime_entrypoints": sum(
            entry["runtime"]["executable"] for entry in skills.values()
        ),
        "with_classified_risk": sum(
            entry["runtime"]["risk_level"] != "unclassified" for entry in skills.values()
        ),
        "with_explicit_side_effects": sum(
            entry["runtime"]["side_effects"] != ["unknown"] for entry in skills.values()
        ),
        "with_complete_policy_declarations": sum(
            all(
                source != "default_fail_closed"
                for source in entry["runtime"]["declaration_sources"].values()
            )
            for entry in skills.values()
        ),
        "with_consistent_manifests": sum(
            entry["quality"]["manifest_consistent"] for entry in skills.values()
        ),
        "with_automated_tests": sum(
            entry["quality"]["automated_test_files"] > 0 for entry in skills.values()
        ),
        "with_eval_reports": sum(
            entry["quality"]["eval_report_files"] > 0 for entry in skills.values()
        ),
        "with_unresolved_relationships": sum(
            bool(entry["relationships"]["unresolved"]) for entry in skills.values()
        ),
        "by_domain": dict(
            sorted(Counter(entry["classification"]["domain"] for entry in skills.values()).items())
        ),
    }

    source_paths = (
        "layout/skills_structure.csv",
        "layout/routing_rules.yaml",
        "layout/graph-testing/graph-node-map.csv",
        "layout/graph-testing/graph-edge-map-normalized.csv",
        "layout/graph-testing/graph-route-map.csv",
    )
    return {
        "version": REGISTRY_VERSION,
        "generated_by": "layout/scripts/sync_runtime_registry.py",
        "sources": {
            "identity": "skills/*/SKILL.md",
            "classification": "layout/skills_structure.csv",
            "routing": "layout/routing_rules.yaml",
            "graph": "layout/graph-testing/*.csv",
            "digests": {
                path: source_digest(repo_root, path)
                for path in source_paths
            },
        },
        "policy_defaults": {
            "risk_level": "unclassified",
            "allowed_tools": [],
            "side_effects": ["unknown"],
            "network_access": "unknown",
            "typed_contract_required_for_activation": True,
            "note": "Unknown declarations are never interpreted as permission.",
        },
        "stats": stats,
        "skills": skills,
    }


def render_registry(registry: dict[str, Any]) -> str:
    return yaml.safe_dump(
        registry,
        allow_unicode=True,
        sort_keys=False,
        width=120,
    )


def print_summary(registry: dict[str, Any]) -> None:
    stats = registry["stats"]
    print(f"skills={stats['total_skills']}")
    print(f"structured_triggers={stats['with_structured_triggers']}")
    print(f"typed_contracts={stats['with_typed_contracts']}")
    print(f"runtime_entrypoints={stats['with_runtime_entrypoints']}")
    print(f"classified_risk={stats['with_classified_risk']}")
    print(f"consistent_manifests={stats['with_consistent_manifests']}")
    print(f"automated_tests={stats['with_automated_tests']}")
    print(f"eval_reports={stats['with_eval_reports']}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Compile the runtime Skill registry.")
    parser.add_argument(
        "--repo-root",
        type=Path,
        default=Path(__file__).resolve().parents[2],
        help="Repository root (default: inferred from script path)",
    )
    parser.add_argument(
        "--output",
        type=Path,
        help="Registry output path (default: layout/skill_runtime_registry.yaml)",
    )
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--dry-run", action="store_true", help="Build and print summary without writing.")
    mode.add_argument("--check", action="store_true", help="Fail if the generated registry is stale.")
    args = parser.parse_args()

    repo_root = args.repo_root.resolve()
    output_path = args.output or repo_root / "layout" / "skill_runtime_registry.yaml"
    if not output_path.is_absolute():
        output_path = repo_root / output_path

    try:
        registry = build_registry(repo_root)
    except (OSError, RegistryError) as exc:
        sys.stderr.write(f"registry_error={exc}\n")
        return 1

    rendered = render_registry(registry)
    print_summary(registry)

    if args.dry_run:
        print("mode=dry-run")
        return 0

    if args.check:
        current = output_path.read_text(encoding="utf-8") if output_path.exists() else ""
        if current != rendered:
            sys.stderr.write(f"registry_stale={output_path}\n")
            return 1
        print(f"registry_current={output_path}")
        return 0

    output_path.write_text(rendered, encoding="utf-8")
    print(f"saved={output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
