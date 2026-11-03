#!/usr/bin/env python3
"""Normalize runtime graph CSVs against the active Skill inventory.

``graph-node-map.csv`` remains the curated graph-membership overlay. This tool
normalizes historical aliases, rejects inactive/duplicate nodes, and adds every
active Skill as a catalog-visible node. ``graph-edge-map.csv`` is the curated
edge source; the normalized edge file is generated from it. Route-map aliases
are normalized in place.

The tool is intentionally conservative: it does not invent dependency edges
or executable route conditions for Skills that only exist in the catalog.
"""

from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from collections import defaultdict
from pathlib import Path
from typing import Any

try:
    import yaml  # type: ignore
except ImportError:
    sys.stderr.write("PyYAML is required to normalize graph maps.\n")
    raise SystemExit(1)


SKILL_ALIASES = {
    "bm-seo-geo-optimizer": "seo-geo-optimizer",
    "cbec-jungle-scout-analyzer": "cbec-product-data-analyzer",
    "scm-inventory-forecast-expert": "scm-inventory-forecaster",
    "scm-supplier-evaluation": "scm-supplier-evaluator",
}

CODE_OVERRIDES = {
    "cbec-product-data-analyzer": "PDA",
    "lute-skills-creator": "LSC",
    "lute-skills-eval": "LSE",
    "lute-skills-opt": "LSO",
}

GRAPH_OVERRIDES = {
    # These three nodes are explicitly documented by LUTE_CORE_SKILL_GRAPH.md.
    "lute-skills-creator": "LUTE_CORE",
    "lute-skills-eval": "LUTE_CORE",
    "lute-skills-opt": "LUTE_CORE",
}

# Raw edge sources retain historical graph-scoped codes for provenance. Keep
# those aliases explicit so a second sync/check remains idempotent after the
# canonical node map has already moved to the replacement code.
HISTORICAL_CODE_ALIASES = {
    ("CBEC_SKILLS", "JSA"): "cbec-product-data-analyzer",
    ("ECOMMERCE_OPERATION", "SIF"): "scm-inventory-forecaster",
    ("ECOMMERCE_OPERATION", "SSE"): "scm-supplier-evaluator",
    ("ECOMMERCE_OPERATION", "SGO"): "seo-geo-optimizer",
}

CATALOG_SOURCE_FILE = "layout/skills_structure.csv"
EDGE_SOURCE_FILE = "layout/graph-testing/graph-edge-map.csv"
GRAPH_SOURCE_FILES = {
    "skills/CBEC_CROSS_BORDER_SKILLS_GRAPH.md": "CBEC_CROSS_BORDER",
    "skills/CBEC_SKILLS_GRAPH.md": "CBEC_SKILLS",
    "skills/ECOMMERCE_OPERATION_GRAPH.md": "ECOMMERCE_OPERATION",
    "skills/KNOWLEDGE_ENGINEERING_GRAPH.md": "KNOWLEDGE_ENGINEERING",
    "skills/LUTE_CORE_SKILL_GRAPH.md": "LUTE_CORE",
}
ALLOWED_NODE_SOURCE_FILES = {
    CATALOG_SOURCE_FILE,
    EDGE_SOURCE_FILE,
    *GRAPH_SOURCE_FILES,
}

NODE_FIELDS = ("graph", "code", "skill", "role", "domain", "complexity", "source_file")
EDGE_FIELDS = (
    "graph",
    "from_skill",
    "to_skill",
    "dep_type",
    "note",
    "from_resolved",
    "to_resolved",
)
ROUTE_FIELDS = ("graph", "route", "entry_skill", "next_skill", "condition", "keywords")


class GraphSyncError(ValueError):
    """Raised when graph sources cannot be reconciled safely."""


def load_csv(path: Path) -> list[dict[str, str]]:
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return [
            {key: (value or "").strip() for key, value in row.items()}
            for row in csv.DictReader(stream)
        ]


def render_csv(rows: list[dict[str, str]], fieldnames: tuple[str, ...]) -> str:
    stream = io.StringIO(newline="")
    writer = csv.DictWriter(stream, fieldnames=fieldnames, lineterminator="\n")
    writer.writeheader()
    for row in rows:
        writer.writerow({field: row.get(field, "") for field in fieldnames})
    return stream.getvalue()


def normalize_skill_name(name: str) -> str:
    return SKILL_ALIASES.get(name.strip(), name.strip())


def load_catalog(path: Path) -> dict[str, dict[str, str]]:
    rows = load_csv(path)
    catalog: dict[str, dict[str, str]] = {}
    for row in rows:
        name = row.get("name", "")
        if not name:
            raise GraphSyncError(f"{path}: catalog row missing name")
        if name in catalog:
            raise GraphSyncError(f"{path}: duplicate skill {name}")
        catalog[name] = row
    return catalog


def load_master_codes(path: Path) -> dict[str, list[tuple[str, str]]]:
    data = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    result: dict[str, list[tuple[str, str]]] = defaultdict(list)
    section_graph = {
        "cbec_skills": "CBEC_CROSS_BORDER",
        "ecommerce_skills": "ECOMMERCE_OPERATION",
        "knowledge_engineering_skills": "KNOWLEDGE_ENGINEERING",
    }
    for section, graph in section_graph.items():
        for code, info in (data.get(section) or {}).items():
            if isinstance(info, dict) and info.get("name"):
                result[str(info["name"])].append((graph, str(code)))
    return result


def infer_graph(
    name: str,
    master_codes: dict[str, list[tuple[str, str]]],
) -> str:
    """Choose only an explicit documented/master graph; otherwise quarantine."""
    if name in GRAPH_OVERRIDES:
        return GRAPH_OVERRIDES[name]
    if master_codes.get(name):
        return master_codes[name][0][0]
    return "CATALOG_UNASSIGNED"


def choose_code(
    name: str,
    graph: str,
    master_codes: dict[str, list[tuple[str, str]]],
    used_codes: set[tuple[str, str]],
) -> str:
    candidates: list[str] = []
    if name in CODE_OVERRIDES:
        candidates.append(CODE_OVERRIDES[name])
    candidates.extend(code for preferred_graph, code in master_codes.get(name, []) if preferred_graph == graph)
    candidates.extend(code for _preferred_graph, code in master_codes.get(name, []))
    candidates.append(name)
    for candidate in candidates:
        if (graph, candidate) not in used_codes:
            return candidate
    raise GraphSyncError(f"cannot allocate graph-scoped code for {name} in {graph}")


def normalize_nodes(
    rows: list[dict[str, str]],
    catalog: dict[str, dict[str, str]],
    master_codes: dict[str, list[tuple[str, str]]],
) -> tuple[list[dict[str, str]], dict[str, int]]:
    active_names = set(catalog)
    result: list[dict[str, str]] = []
    covered_names: set[str] = set()
    seen_memberships: set[tuple[str, str]] = set()
    used_codes: set[tuple[str, str]] = set()
    stats = {"renamed": 0, "reassigned": 0, "added": 0}

    for row in rows:
        original_name = row.get("skill", "")
        name = normalize_skill_name(original_name)
        if name != original_name:
            stats["renamed"] += 1
        if name not in active_names:
            raise GraphSyncError(f"inactive graph node cannot be normalized: {original_name!r}")
        source_file = row.get("source_file", "")
        if source_file not in ALLOWED_NODE_SOURCE_FILES:
            raise GraphSyncError(
                f"unsupported graph node source_file for {name!r}: {source_file!r}"
            )
        if source_file == CATALOG_SOURCE_FILE:
            graph = infer_graph(name, master_codes)
            stats["reassigned"] += int(graph != row.get("graph"))
        elif source_file in GRAPH_SOURCE_FILES:
            graph = GRAPH_SOURCE_FILES[source_file]
            if row.get("graph") != graph:
                raise GraphSyncError(
                    f"graph source mismatch for {name!r}: {source_file!r} "
                    f"requires graph={graph!r}, got {row.get('graph')!r}"
                )
        else:
            graph = row.get("graph", "")
            if not graph:
                raise GraphSyncError(
                    f"edge-proven graph node {name!r} must declare graph"
                )
        membership = (graph, name)
        if membership in seen_memberships:
            raise GraphSyncError(f"duplicate graph-skill membership: {membership}")

        code = row.get("code", "")
        if name in CODE_OVERRIDES:
            code = CODE_OVERRIDES[name]
        if not code or (graph, code) in used_codes:
            code = choose_code(name, graph, master_codes, used_codes)

        catalog_row = catalog[name]
        normalized = {
            "graph": graph,
            "code": code,
            "skill": name,
            "role": row.get("role") or catalog_row.get("tech_type", ""),
            "domain": row.get("domain") or catalog_row.get("business_domain", ""),
            "complexity": catalog_row.get("complexity") or row.get("complexity", ""),
            "source_file": source_file,
        }
        result.append(normalized)
        covered_names.add(name)
        seen_memberships.add(membership)
        used_codes.add((graph, code))

    for name in sorted(active_names - covered_names):
        catalog_row = catalog[name]
        graph = infer_graph(name, master_codes)
        code = choose_code(name, graph, master_codes, used_codes)
        result.append(
            {
                "graph": graph,
                "code": code,
                "skill": name,
                "role": catalog_row.get("tech_type", ""),
                "domain": catalog_row.get("business_domain", ""),
                "complexity": catalog_row.get("complexity", ""),
                "source_file": CATALOG_SOURCE_FILE,
            }
        )
        covered_names.add(name)
        seen_memberships.add((graph, name))
        used_codes.add((graph, code))
        stats["added"] += 1

    if covered_names != active_names:
        raise GraphSyncError(
            "node coverage mismatch: "
            f"missing={sorted(active_names - covered_names)}, "
            f"stale={sorted(covered_names - active_names)}"
        )
    return result, stats


def validate_node_provenance(
    rows: list[dict[str, str]],
    edges: list[dict[str, str]],
    repo_root: Path,
) -> None:
    """Require each node membership to be backed by its declared repository source."""
    edge_memberships = {
        (edge.get("graph", ""), edge.get(endpoint, ""))
        for edge in edges
        for endpoint in ("from_resolved", "to_resolved")
    }
    document_cache: dict[str, str] = {}

    for row in rows:
        graph = row.get("graph", "")
        skill = row.get("skill", "")
        source_file = row.get("source_file", "")
        if source_file not in ALLOWED_NODE_SOURCE_FILES:
            raise GraphSyncError(
                f"unsupported graph node source_file for {skill!r}: {source_file!r}"
            )
        source_path = repo_root / source_file
        if not source_path.is_file():
            raise GraphSyncError(f"graph node source does not exist: {source_file}")

        if source_file in GRAPH_SOURCE_FILES:
            expected_graph = GRAPH_SOURCE_FILES[source_file]
            if graph != expected_graph:
                raise GraphSyncError(
                    f"graph source mismatch for {skill!r}: {source_file!r} "
                    f"requires graph={expected_graph!r}, got {graph!r}"
                )
            if source_file not in document_cache:
                document_cache[source_file] = source_path.read_text(encoding="utf-8")
            content = document_cache[source_file]
            skill_pattern = rf"(?<![a-z0-9-]){re.escape(skill)}(?![a-z0-9-])"
            if not re.search(skill_pattern, content):
                raise GraphSyncError(
                    f"graph document {source_file!r} does not reference skill {skill!r}"
                )
        elif source_file == EDGE_SOURCE_FILE and (graph, skill) not in edge_memberships:
            raise GraphSyncError(
                f"edge-sourced node has no endpoint evidence: {(graph, skill)!r}"
            )


def normalize_edges(
    rows: list[dict[str, str]],
    active_names: set[str],
    code_resolver: dict[tuple[str, str], str],
) -> tuple[list[dict[str, str]], int]:
    result: list[dict[str, str]] = []
    renamed = 0
    for line_number, row in enumerate(rows, start=2):
        graph = row.get("graph", "")
        source = row.get("from_skill", "")
        target = row.get("to_skill", "")
        source_resolved = code_resolver.get((graph, source), normalize_skill_name(source))
        target_resolved = code_resolver.get((graph, target), normalize_skill_name(target))
        renamed += int(source_resolved != source) + int(target_resolved != target)
        if source_resolved not in active_names or target_resolved not in active_names:
            raise GraphSyncError(
                f"graph-edge-map.csv:{line_number}: inactive endpoint "
                f"{source!r}->{target!r} resolves to {source_resolved!r}->{target_resolved!r}"
            )
        result.append(
            {
                "graph": graph,
                "from_skill": source,
                "to_skill": target,
                "dep_type": row.get("dep_type", ""),
                "note": row.get("note", ""),
                "from_resolved": source_resolved,
                "to_resolved": target_resolved,
            }
        )
    return result, renamed


def build_code_resolver(
    original_rows: list[dict[str, str]],
    normalized_rows: list[dict[str, str]],
) -> dict[tuple[str, str], str]:
    """Resolve graph-scoped historical and current codes to canonical Skill names."""
    resolver: dict[tuple[str, str], str] = {}

    def register(graph: str, code: str, skill: str, source: str) -> None:
        if not graph or not code or not skill:
            return
        key = (graph, code)
        existing = resolver.get(key)
        if existing is not None and existing != skill:
            raise GraphSyncError(
                f"conflicting graph-code mapping {key}: {existing!r} vs {skill!r} ({source})"
            )
        resolver[key] = skill

    for (graph, code), skill in HISTORICAL_CODE_ALIASES.items():
        register(graph, code, skill, "historical alias")
    for row in original_rows:
        register(
            row.get("graph", ""),
            row.get("code", ""),
            normalize_skill_name(row.get("skill", "")),
            "graph-node-map.csv",
        )
    for row in normalized_rows:
        register(
            row.get("graph", ""),
            row.get("code", ""),
            row.get("skill", ""),
            "normalized node map",
        )
    return resolver


def ensure_edge_memberships(
    nodes: list[dict[str, str]],
    edges: list[dict[str, str]],
    catalog: dict[str, dict[str, str]],
    master_codes: dict[str, list[tuple[str, str]]],
) -> int:
    """Add graph-scoped node memberships proven by curated edge sources."""
    memberships = {(row["graph"], row["skill"]) for row in nodes}
    used_codes = {(row["graph"], row["code"]) for row in nodes}
    added = 0

    for edge in edges:
        graph = edge["graph"]
        for raw_field, resolved_field in (
            ("from_skill", "from_resolved"),
            ("to_skill", "to_resolved"),
        ):
            name = edge[resolved_field]
            membership = (graph, name)
            if membership in memberships:
                continue

            raw_code = edge[raw_field]
            if raw_code not in catalog and (graph, raw_code) not in used_codes:
                code = raw_code
            else:
                code = choose_code(name, graph, master_codes, used_codes)
            catalog_row = catalog[name]
            nodes.append(
                {
                    "graph": graph,
                    "code": code,
                    "skill": name,
                    "role": catalog_row.get("tech_type", ""),
                    "domain": catalog_row.get("business_domain", ""),
                    "complexity": catalog_row.get("complexity", ""),
                    "source_file": EDGE_SOURCE_FILE,
                }
            )
            memberships.add(membership)
            used_codes.add((graph, code))
            added += 1
    return added


def normalize_routes(
    rows: list[dict[str, str]],
    active_names: set[str],
) -> tuple[list[dict[str, str]], int]:
    result: list[dict[str, str]] = []
    renamed = 0
    for line_number, row in enumerate(rows, start=2):
        normalized = dict(row)
        for field in ("entry_skill", "next_skill"):
            original = row.get(field, "")
            if not original:
                continue
            resolved = normalize_skill_name(original)
            renamed += int(resolved != original)
            if resolved not in active_names:
                raise GraphSyncError(
                    f"graph-route-map.csv:{line_number}: inactive {field}={original!r}"
                )
            normalized[field] = resolved
        result.append(normalized)
    return result, renamed


def compare_or_write(path: Path, rendered: str, check: bool, dry_run: bool) -> bool:
    current = path.read_text(encoding="utf-8") if path.exists() else ""
    if check:
        if current != rendered:
            print(f"stale={path}")
            return False
        print(f"current={path}")
        return True
    if not dry_run:
        path.write_text(rendered, encoding="utf-8")
        print(f"saved={path}")
    return True


def main() -> int:
    parser = argparse.ArgumentParser(description="Normalize runtime graph CSV maps.")
    parser.add_argument(
        "--repo-root",
        type=Path,
        default=Path(__file__).resolve().parents[2],
        help="Repository root (default: inferred from script path)",
    )
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--dry-run", action="store_true", help="Print the expected changes without writing.")
    mode.add_argument("--check", action="store_true", help="Fail when generated graph maps are stale.")
    args = parser.parse_args()

    repo_root = args.repo_root.resolve()
    layout_dir = repo_root / "layout"
    graph_dir = layout_dir / "graph-testing"
    node_path = graph_dir / "graph-node-map.csv"
    edge_source_path = graph_dir / "graph-edge-map.csv"
    edge_output_path = graph_dir / "graph-edge-map-normalized.csv"
    route_path = graph_dir / "graph-route-map.csv"

    try:
        catalog = load_catalog(layout_dir / "skills_structure.csv")
        master_codes = load_master_codes(layout_dir / "skills_master_index.yaml")
        original_nodes = load_csv(node_path)
        nodes, node_stats = normalize_nodes(original_nodes, catalog, master_codes)
        code_resolver = build_code_resolver(original_nodes, nodes)
        edges, edge_resolved_count = normalize_edges(
            load_csv(edge_source_path), set(catalog), code_resolver
        )
        node_stats["edge_added"] = ensure_edge_memberships(
            nodes, edges, catalog, master_codes
        )
        validate_node_provenance(nodes, edges, repo_root)
        routes, route_renamed = normalize_routes(load_csv(route_path), set(catalog))
    except (OSError, GraphSyncError, yaml.YAMLError) as exc:
        sys.stderr.write(f"graph_sync_error={exc}\n")
        return 1

    print(f"active_skills={len(catalog)}")
    print(f"nodes={len(nodes)}")
    print(f"node_renamed={node_stats['renamed']}")
    print(f"node_reassigned={node_stats['reassigned']}")
    print(f"node_added={node_stats['added']}")
    print(f"node_edge_memberships_added={node_stats['edge_added']}")
    print(f"edges={len(edges)}")
    print(f"edge_endpoint_resolutions={edge_resolved_count}")
    print(f"route_rows={len(routes)}")
    print(f"route_alias_resolutions={route_renamed}")

    results = (
        compare_or_write(node_path, render_csv(nodes, NODE_FIELDS), args.check, args.dry_run),
        compare_or_write(edge_output_path, render_csv(edges, EDGE_FIELDS), args.check, args.dry_run),
        compare_or_write(route_path, render_csv(routes, ROUTE_FIELDS), args.check, args.dry_run),
    )
    if args.dry_run:
        print("mode=dry-run")
    return 0 if all(results) else 1


if __name__ == "__main__":
    raise SystemExit(main())
