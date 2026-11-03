#!/usr/bin/env python3
"""Validate the canonical Skill inventory, runtime registry, and graph assets."""

from __future__ import annotations

import csv
import hashlib
import re
import sys
from pathlib import Path
from typing import Any

import yaml  # type: ignore

import sync_graph_runtime_maps as graph_sync
from evaluate_skill_discovery import (
    BenchmarkError,
    summarize_case_evidence,
    validate_benchmark,
    validate_context_policy,
    validate_pilot_scope,
)
from sync_runtime_registry import REGISTRY_VERSION, RegistryError, build_registry

PROJECT_ROOT = Path(__file__).parent.parent.parent
LAYOUT_DIR = PROJECT_ROOT / "layout"
SKILLS_DIR = PROJECT_ROOT / "skills"

GRAPH_SECTIONS = ("cbec_skills", "ecommerce_skills", "knowledge_engineering_skills")
ROUTING_METADATA_KEYS = {"version", "updated", "stats", "conflict_codes", "hub_interfaces"}
INVENTORY_REQUIRED_FIELDS = ("name", "dir", "domain", "capability", "complexity")
GRAPH_REQUIRED_FIELDS = ("code", "name", "dir", "domain", "capability", "complexity")
GRAPH_FILES = (
    ("CBEC_CROSS_BORDER", SKILLS_DIR / "CBEC_CROSS_BORDER_SKILLS_GRAPH.md"),
    ("CBEC_SKILLS", SKILLS_DIR / "CBEC_SKILLS_GRAPH.md"),
    ("ECOMMERCE_OPERATION", SKILLS_DIR / "ECOMMERCE_OPERATION_GRAPH.md"),
    ("KNOWLEDGE_ENGINEERING", SKILLS_DIR / "KNOWLEDGE_ENGINEERING_GRAPH.md"),
    ("LUTE_CORE", SKILLS_DIR / "LUTE_CORE_SKILL_GRAPH.md"),
)
GRAPH_DIR = LAYOUT_DIR / "graph-testing"
NODE_MAP = GRAPH_DIR / "graph-node-map.csv"
EDGE_SOURCE_MAP = GRAPH_DIR / "graph-edge-map.csv"
EDGE_NORMALIZED_MAP = GRAPH_DIR / "graph-edge-map-normalized.csv"
ROUTE_MAP = GRAPH_DIR / "graph-route-map.csv"
RUNTIME_REGISTRY = LAYOUT_DIR / "skill_runtime_registry.yaml"
DISCOVERY_BENCHMARK = LAYOUT_DIR / "benchmarks" / "skill-discovery-benchmark.yaml"
DISCOVERY_CONTEXT_POLICY = LAYOUT_DIR / "discovery_contexts.yaml"

CODE_ALIASES = {
    # ECOMMERCE_OPERATION graph uses short aliases for duplicated CBEC codes.
    "SGO": "SGO_ECOM",
    "SIF": "SIF_ECOM",
    "SSE": "SSE_ECOM",
}
NON_SKILL_CODE_TOKENS = {
    "ACOS",
    "AI",
    "API",
    "BMC",
    "CSV",
    "DUPLICATE",
    "FLEXIBLE",
    "GEO",
    "GREEN",
    "GTM",
    "HTML",
    "JSON",
    "KPI",
    "LLM",
    "MECE",
    "OCR",
    "PRD",
    "PUBLISH",
    "RAG",
    "RED",
    "REFACTOR",
    "ROI",
    "SCM",
    "SEO",
    "SKU",
    "STRICT",
    "URL",
    "BUCKET_OVERFLOW",
    "CONFLICT",
    "LOW_CONFIDENCE",
    "TERMINOLOGY_VARIANT",
}
RISK_LEVELS = {"low", "medium", "high", "critical", "unclassified"}
NETWORK_ACCESS_LEVELS = {"denied", "restricted", "allowed", "unknown"}
NON_SKILL_NAME_TOKENS = {"auto-fixable", "manual-review"}
SKILL_NAME_HEADERS = {"Skill 名称", "全称", "推荐入口"}
GRAPH_CODE_TOKEN_RE = re.compile(r"\b[A-Z][A-Z0-9_]{1,30}\b")
SKILL_NAME_TOKEN_RE = re.compile(r"\b[a-z][a-z0-9]+(?:-[a-z0-9]+)+\b")


def load_yaml(filepath: Path) -> dict[str, Any]:
    with filepath.open("r", encoding="utf-8") as f:
        value = yaml.safe_load(f) or {}
    if not isinstance(value, dict):
        raise ValueError(f"{filepath} 顶层必须是对象")
    return value


def load_csv(filepath: Path) -> list[dict[str, str]]:
    with filepath.open("r", encoding="utf-8-sig", newline="") as stream:
        return [
            {key: (value or "").strip() for key, value in row.items()}
            for row in csv.DictReader(stream)
        ]


def sha256_file(filepath: Path) -> str:
    digest = hashlib.sha256()
    with filepath.open("rb") as stream:
        for chunk in iter(lambda: stream.read(64 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def missing_fields(info: dict[str, Any], required_fields: tuple[str, ...]) -> list[str]:
    return [field for field in required_fields if field not in info]


def iter_routing_rules(routing_rules: dict[str, Any]) -> list[dict[str, Any]]:
    routes: list[dict[str, Any]] = []
    for domain, domain_routes in routing_rules.items():
        if domain in ROUTING_METADATA_KEYS or not isinstance(domain_routes, list):
            continue
        routes.extend(route for route in domain_routes if isinstance(route, dict))
    return routes


def parse_markdown_row(line: str) -> list[str]:
    return [cell.strip() for cell in line.strip().strip("|").split("|")]


def is_markdown_separator(cells: list[str]) -> bool:
    return bool(cells) and all(
        bool(re.fullmatch(r":?-{3,}:?", cell.replace(" ", ""))) for cell in cells
    )


def iter_markdown_table_rows(content: str) -> list[list[tuple[str, str]]]:
    lines = content.splitlines()
    rows: list[list[tuple[str, str]]] = []
    index = 0
    while index + 1 < len(lines):
        header_line = lines[index].strip()
        separator_line = lines[index + 1].strip()
        if not header_line.startswith("|") or not separator_line.startswith("|"):
            index += 1
            continue
        headers = [re.sub(r"[*`]", "", cell).strip() for cell in parse_markdown_row(header_line)]
        separator_cells = parse_markdown_row(separator_line)
        if not is_markdown_separator(separator_cells):
            index += 1
            continue

        index += 2
        while index < len(lines) and lines[index].strip().startswith("|"):
            cells = parse_markdown_row(lines[index])
            cells.extend([""] * max(0, len(headers) - len(cells)))
            rows.append(list(zip(headers, cells[: len(headers)])))
            index += 1
    return rows


def iter_markdown_table_cells(content: str) -> list[str]:
    return [cell for row in iter_markdown_table_rows(content) for _header, cell in row if cell]


def is_route_id(token: str) -> bool:
    return bool(re.fullmatch(r"(?:[A-Z]+_)?R\d+", token))


def is_priority_token(token: str) -> bool:
    return bool(re.fullmatch(r"P\d+", token))


def should_report_unknown_code(token: str) -> bool:
    if token in NON_SKILL_CODE_TOKENS or is_route_id(token) or is_priority_token(token):
        return False
    return True


def is_code_reference_cell(cell: str) -> bool:
    cleaned = re.sub(r"[*`]", "", cell).strip()
    if not GRAPH_CODE_TOKEN_RE.search(cleaned):
        return False
    return bool(re.fullmatch(r"[A-Z0-9_,\s~>\-/]+", cleaned))


def extract_graph_references(
    content: str,
    graph_codes: set[str],
    active_skill_names: set[str],
) -> tuple[set[str], set[str], set[str], set[str]]:
    code_refs: set[str] = set()
    skill_name_refs: set[str] = set()
    unknown_code_refs: set[str] = set()
    unknown_skill_name_refs: set[str] = set()

    for row in iter_markdown_table_rows(content):
        for header, cell in row:
            if is_code_reference_cell(cell):
                for token in GRAPH_CODE_TOKEN_RE.findall(cell):
                    resolved_code = CODE_ALIASES.get(token, token)
                    if token in graph_codes:
                        code_refs.add(token)
                    elif resolved_code in graph_codes:
                        code_refs.add(resolved_code)
                    elif should_report_unknown_code(token):
                        unknown_code_refs.add(token)

            if header not in SKILL_NAME_HEADERS:
                continue
            for token in SKILL_NAME_TOKEN_RE.findall(cell):
                if token in active_skill_names:
                    skill_name_refs.add(token)
                elif token not in NON_SKILL_NAME_TOKENS:
                    unknown_skill_name_refs.add(token)

    return code_refs, skill_name_refs, unknown_code_refs, unknown_skill_name_refs


def validate_master_index() -> tuple[bool, set[str], set[str], int]:
    print("🔍 验证 master index...")

    master_index = load_yaml(LAYOUT_DIR / "skills_master_index.yaml")

    active_skill_names: set[str] = set()
    graph_codes: set[str] = set()
    errors: list[str] = []

    # Full inventory keyed by skill name.
    inventory = master_index.get("skills", {}) or {}
    for name, info in inventory.items():
        if not isinstance(info, dict):
            errors.append(f"❌ skills.{name} 不是对象")
            continue
        active_skill_names.add(name)
        for field in missing_fields(info, INVENTORY_REQUIRED_FIELDS):
            errors.append(f"❌ skills.{name} 缺少必需字段: {field}")
        skill_dir = PROJECT_ROOT / info.get("dir", "")
        if info.get("dir") and not skill_dir.exists():
            errors.append(f"❌ skills.{name} 目录不存在: {info.get('dir')}")

    # Graph code sections are retained for routing and graph docs.
    for section in GRAPH_SECTIONS:
        skills = master_index.get(section, {}) or {}
        if not isinstance(skills, dict):
            errors.append(f"❌ {section} 不是对象")
            continue
        for code, info in skills.items():
            graph_codes.add(code)
            for field in missing_fields(info, GRAPH_REQUIRED_FIELDS):
                errors.append(f"❌ {section}.{code} 缺少必需字段: {field}")
            if info.get("name") not in inventory:
                errors.append(f"❌ {section}.{code} 引用未登记 skill: {info.get('name')}")

    print(f"   总计 Skills: {len(active_skill_names)}")
    print(f"   图谱 Codes: {len(graph_codes)}")

    if errors:
        print("\n".join(errors))
        return False, active_skill_names, graph_codes, len(active_skill_names)

    print("✅ Master index 验证通过")
    return True, active_skill_names, graph_codes, len(active_skill_names)


def validate_routing_rules(graph_codes: set[str]) -> bool:
    print("\n🔍 验证路由规则...")

    routing_rules = load_yaml(LAYOUT_DIR / "routing_rules.yaml")
    errors: list[str] = []

    all_routes = iter_routing_rules(routing_rules)

    # 验证每条路由
    for route in all_routes:
        from_skill = route.get("from")
        to_skill = route.get("to")
        rule_id = route.get("rule_id", "UNKNOWN")

        if from_skill not in graph_codes:
            errors.append(f"❌ 路由 {rule_id}: from={from_skill} 不存在于 master index")
        if to_skill not in graph_codes:
            errors.append(f"❌ 路由 {rule_id}: to={to_skill} 不存在于 master index")

    print(f"   总计路由规则: {len(all_routes)}")

    if errors:
        print("\n".join(errors))
        return False

    print("✅ 路由规则验证通过")
    return True


def validate_runtime_graph_csvs(
    active_skill_names: set[str],
) -> tuple[
    bool,
    dict[str, set[str]],
    dict[str, set[str]],
    int,
    int,
    int,
]:
    print("\n🔍 验证 runtime graph CSV...")
    errors: list[str] = []
    try:
        nodes = load_csv(NODE_MAP)
        raw_edges = load_csv(EDGE_SOURCE_MAP)
        edges = load_csv(EDGE_NORMALIZED_MAP)
        routes = load_csv(ROUTE_MAP)
    except (OSError, csv.Error) as exc:
        print(f"❌ runtime graph CSV 读取失败: {exc}")
        return False, {}, {}, 0, 0, 0

    try:
        catalog = graph_sync.load_catalog(LAYOUT_DIR / "skills_structure.csv")
        master_codes = graph_sync.load_master_codes(LAYOUT_DIR / "skills_master_index.yaml")
        expected_nodes, _node_stats = graph_sync.normalize_nodes(
            nodes, catalog, master_codes
        )
        resolver = graph_sync.build_code_resolver(nodes, expected_nodes)
        expected_edges, _edge_resolution_count = graph_sync.normalize_edges(
            raw_edges, set(catalog), resolver
        )
        graph_sync.ensure_edge_memberships(
            expected_nodes, expected_edges, catalog, master_codes
        )
        graph_sync.validate_node_provenance(
            expected_nodes, expected_edges, PROJECT_ROOT
        )
        expected_routes, _route_resolution_count = graph_sync.normalize_routes(
            routes, set(catalog)
        )
    except (OSError, graph_sync.GraphSyncError, yaml.YAMLError) as exc:
        errors.append(f"❌ runtime graph 无法从权威源重建: {exc}")
    else:
        generated_assets = (
            (NODE_MAP, graph_sync.render_csv(expected_nodes, graph_sync.NODE_FIELDS)),
            (
                EDGE_NORMALIZED_MAP,
                graph_sync.render_csv(expected_edges, graph_sync.EDGE_FIELDS),
            ),
            (ROUTE_MAP, graph_sync.render_csv(expected_routes, graph_sync.ROUTE_FIELDS)),
        )
        for path, expected_content in generated_assets:
            if path.read_text(encoding="utf-8") != expected_content:
                errors.append(f"❌ 生成 graph asset 已漂移，请重新同步: {path.name}")

    node_codes_by_graph: dict[str, set[str]] = {}
    node_names_by_graph: dict[str, set[str]] = {}
    node_names: set[str] = set()
    memberships: set[tuple[str, str]] = set()
    scoped_codes: set[tuple[str, str]] = set()
    for line_number, row in enumerate(nodes, start=2):
        graph = row.get("graph", "")
        code = row.get("code", "")
        skill = row.get("skill", "")
        if not graph or not code or not skill:
            errors.append(f"❌ {NODE_MAP.name}:{line_number} graph/code/skill 不得为空")
            continue
        if skill not in active_skill_names:
            errors.append(f"❌ {NODE_MAP.name}:{line_number} 引用未登记 skill: {skill}")
        membership = (graph, skill)
        scoped_code = (graph, code)
        if membership in memberships:
            errors.append(f"❌ {NODE_MAP.name}:{line_number} 重复 graph-skill: {membership}")
        if scoped_code in scoped_codes:
            errors.append(f"❌ {NODE_MAP.name}:{line_number} 重复 graph-code: {scoped_code}")
        memberships.add(membership)
        scoped_codes.add(scoped_code)
        node_codes_by_graph.setdefault(graph, set()).add(code)
        node_names_by_graph.setdefault(graph, set()).add(skill)
        node_names.add(skill)

    missing_nodes = sorted(active_skill_names - node_names)
    stale_nodes = sorted(node_names - active_skill_names)
    if missing_nodes or stale_nodes:
        errors.append(
            "❌ graph node inventory 不一致: "
            f"missing={missing_nodes}, stale={stale_nodes}"
        )

    if len(raw_edges) != len(edges):
        errors.append(
            f"❌ edge source/normalized 行数不一致: {len(raw_edges)} != {len(edges)}"
        )
    edge_keys: set[tuple[str, str, str, str]] = set()
    source_fields = ("graph", "from_skill", "to_skill", "dep_type", "note")
    allowed_edge_types = {"hard", "soft", "parallel", "upstream"}
    for line_number, row in enumerate(edges, start=2):
        raw = raw_edges[line_number - 2] if line_number - 2 < len(raw_edges) else {}
        for field in source_fields:
            if raw.get(field, "") != row.get(field, ""):
                errors.append(
                    f"❌ {EDGE_NORMALIZED_MAP.name}:{line_number} 与原始 edge 的 {field} 不一致"
                )
        graph = row.get("graph", "")
        source = row.get("from_resolved", "")
        target = row.get("to_resolved", "")
        dep_type = row.get("dep_type", "")
        if dep_type not in allowed_edge_types:
            errors.append(
                f"❌ {EDGE_NORMALIZED_MAP.name}:{line_number} 未知 dep_type: {dep_type!r}"
            )
        for field, endpoint in (("from_resolved", source), ("to_resolved", target)):
            if endpoint not in active_skill_names:
                errors.append(
                    f"❌ {EDGE_NORMALIZED_MAP.name}:{line_number} {field} 未登记: {endpoint!r}"
                )
            elif (graph, endpoint) not in memberships:
                errors.append(
                    f"❌ {EDGE_NORMALIZED_MAP.name}:{line_number} {field} 缺少 graph-scoped node: "
                    f"{graph}/{endpoint}"
                )
        edge_key = (graph, source, target, dep_type)
        if edge_key in edge_keys:
            errors.append(f"❌ {EDGE_NORMALIZED_MAP.name}:{line_number} 重复 edge: {edge_key}")
        edge_keys.add(edge_key)

    for line_number, row in enumerate(routes, start=2):
        graph = row.get("graph", "")
        route = row.get("route", "")
        if not graph or not route:
            errors.append(f"❌ {ROUTE_MAP.name}:{line_number} graph/route 不得为空")
        for field in ("entry_skill", "next_skill"):
            endpoint = row.get(field, "")
            if not endpoint:
                continue
            if endpoint not in active_skill_names:
                errors.append(f"❌ {ROUTE_MAP.name}:{line_number} {field} 未登记: {endpoint}")
            elif (graph, endpoint) not in memberships:
                errors.append(
                    f"❌ {ROUTE_MAP.name}:{line_number} {field} 缺少 graph-scoped node: "
                    f"{graph}/{endpoint}"
                )

    print(f"   唯一 Skills: {len(node_names)}")
    print(f"   graph-scoped nodes: {len(nodes)}")
    print(f"   normalized edges: {len(edges)}")
    print(f"   route rows: {len(routes)}")
    if errors:
        print("\n".join(errors))
        return (
            False,
            node_codes_by_graph,
            node_names_by_graph,
            len(nodes),
            len(edges),
            len(routes),
        )
    print("✅ Runtime graph CSV 验证通过")
    return (
        True,
        node_codes_by_graph,
        node_names_by_graph,
        len(nodes),
        len(edges),
        len(routes),
    )


def validate_runtime_registry(active_skill_names: set[str]) -> tuple[bool, dict[str, int]]:
    print("\n🔍 验证 fail-closed Runtime Registry...")
    errors: list[str] = []
    coverage = {
        "structured_triggers": 0,
        "typed_contracts": 0,
        "classified_risk": 0,
        "runtime_entrypoints": 0,
        "policy_provenance": 0,
        "complete_policy_declarations": 0,
    }
    try:
        registry = load_yaml(RUNTIME_REGISTRY)
    except (OSError, ValueError, yaml.YAMLError) as exc:
        print(f"❌ Runtime Registry 读取失败: {exc}")
        return False, coverage

    try:
        expected_registry = build_registry(PROJECT_ROOT)
    except (OSError, RegistryError) as exc:
        errors.append(f"❌ Runtime Registry 无法从权威源重建: {exc}")
    else:
        if registry != expected_registry:
            errors.append("❌ Runtime Registry 与权威源重建结果不一致，请重新生成")

    if registry.get("version") != REGISTRY_VERSION:
        errors.append(f"❌ Runtime Registry version 非预期: {registry.get('version')!r}")
    if registry.get("generated_by") != "layout/scripts/sync_runtime_registry.py":
        errors.append(f"❌ Runtime Registry generated_by 非预期: {registry.get('generated_by')!r}")

    defaults = registry.get("policy_defaults")
    expected_defaults = {
        "risk_level": "unclassified",
        "allowed_tools": [],
        "side_effects": ["unknown"],
        "network_access": "unknown",
        "typed_contract_required_for_activation": True,
    }
    if not isinstance(defaults, dict):
        errors.append("❌ Runtime Registry 缺少 policy_defaults")
    else:
        for field, expected in expected_defaults.items():
            if defaults.get(field) != expected:
                errors.append(
                    f"❌ policy_defaults.{field}={defaults.get(field)!r}, expected={expected!r}"
                )

    sources_value = registry.get("sources")
    sources = sources_value if isinstance(sources_value, dict) else {}
    digests_value = sources.get("digests")
    digests = digests_value if isinstance(digests_value, dict) else {}
    if not isinstance(digests, dict) or not digests:
        errors.append("❌ Runtime Registry 缺少 source digests")
    else:
        for relative, expected_digest in digests.items():
            relative_path = Path(str(relative))
            if relative_path.is_absolute() or ".." in relative_path.parts:
                errors.append(f"❌ Runtime Registry source path 非法: {relative}")
                continue
            source_path = PROJECT_ROOT / relative_path
            actual_digest = sha256_file(source_path) if source_path.is_file() else None
            if actual_digest != expected_digest:
                errors.append(f"❌ Runtime Registry source digest 漂移: {relative}")

    skills = registry.get("skills")
    if not isinstance(skills, dict):
        errors.append("❌ Runtime Registry skills 必须是按名称索引的对象")
        skills = {}
    registry_names = set(skills)
    if registry_names != active_skill_names:
        errors.append(
            "❌ Runtime Registry inventory 不一致: "
            f"missing={sorted(active_skill_names - registry_names)}, "
            f"stale={sorted(registry_names - active_skill_names)}"
        )

    required_sections = (
        "classification",
        "discovery",
        "contract",
        "runtime",
        "relationships",
        "quality",
        "provenance",
    )
    for name, entry in skills.items():
        if not isinstance(entry, dict):
            errors.append(f"❌ Runtime Registry {name} 不是对象")
            continue
        if entry.get("name") != name or not entry.get("version"):
            errors.append(f"❌ Runtime Registry {name} identity/version 无效")
        for section in required_sections:
            if not isinstance(entry.get(section), dict):
                errors.append(f"❌ Runtime Registry {name}.{section} 必须是对象")

        discovery_value = entry.get("discovery")
        discovery = discovery_value if isinstance(discovery_value, dict) else {}
        triggers = discovery.get("triggers")
        if not isinstance(triggers, dict) or not all(
            isinstance(triggers.get(key), list) for key in ("keywords", "phrases", "contexts")
        ):
            errors.append(f"❌ Runtime Registry {name}.discovery.triggers 结构无效")
        elif any(triggers.values()):
            coverage["structured_triggers"] += 1

        contract_value = entry.get("contract")
        contract = contract_value if isinstance(contract_value, dict) else {}
        contract_status = contract.get("status")
        if contract_status not in {"typed", "summary_only", "unclassified"}:
            errors.append(f"❌ Runtime Registry {name}.contract.status 无效: {contract_status!r}")
        elif contract_status == "typed":
            if not isinstance(contract.get("input_schema"), dict) or not isinstance(
                contract.get("output_schema"), dict
            ):
                errors.append(f"❌ Runtime Registry {name} typed contract 缺少 schema")
            coverage["typed_contracts"] += 1

        runtime_value = entry.get("runtime")
        runtime = runtime_value if isinstance(runtime_value, dict) else {}
        if not isinstance(runtime.get("allowed_tools"), list):
            errors.append(f"❌ Runtime Registry {name}.runtime.allowed_tools 必须是列表")
        if not isinstance(runtime.get("side_effects"), list) or not runtime.get("side_effects"):
            errors.append(f"❌ Runtime Registry {name}.runtime.side_effects 必须显式非空")
        if runtime.get("risk_level") not in RISK_LEVELS:
            errors.append(
                f"❌ Runtime Registry {name}.runtime.risk_level 无效: "
                f"{runtime.get('risk_level')!r}"
            )
        if runtime.get("network_access") not in NETWORK_ACCESS_LEVELS:
            errors.append(
                f"❌ Runtime Registry {name}.runtime.network_access 无效: "
                f"{runtime.get('network_access')!r}"
            )
        if runtime.get("approval_required") is not None and not isinstance(
            runtime.get("approval_required"), bool
        ):
            errors.append(
                f"❌ Runtime Registry {name}.runtime.approval_required 必须为 boolean/null"
            )
        declaration_sources = runtime.get("declaration_sources")
        allowed_declaration_sources = {
            "allowed_tools": {
                "runtime.allowed_tools",
                "allowed_tools",
                "allowed-tools",
                "default_fail_closed",
            },
            "risk_level": {
                "runtime.risk_level",
                "risk_level",
                "default_fail_closed",
            },
            "side_effects": {
                "runtime.side_effects",
                "side_effects",
                "default_fail_closed",
            },
            "approval_required": {
                "runtime.approval_required",
                "default_fail_closed",
            },
            "network_access": {
                "runtime.network_access",
                "default_fail_closed",
            },
        }
        if not isinstance(declaration_sources, dict) or set(
            declaration_sources
        ) != set(allowed_declaration_sources):
            errors.append(
                f"❌ Runtime Registry {name}.runtime.declaration_sources 结构无效"
            )
        elif any(
            declaration_sources.get(field) not in allowed_values
            for field, allowed_values in allowed_declaration_sources.items()
        ):
            errors.append(
                f"❌ Runtime Registry {name}.runtime.declaration_sources 来源无效"
            )
        else:
            coverage["policy_provenance"] += 1
            if all(
                source != "default_fail_closed"
                for source in declaration_sources.values()
            ):
                coverage["complete_policy_declarations"] += 1
        if runtime.get("risk_level") != "unclassified":
            coverage["classified_risk"] += 1
        if runtime.get("executable"):
            coverage["runtime_entrypoints"] += 1

        relationships_value = entry.get("relationships")
        relationships = relationships_value if isinstance(relationships_value, dict) else {}
        unresolved = relationships.get("unresolved")
        if not isinstance(unresolved, list):
            errors.append(f"❌ Runtime Registry {name}.relationships.unresolved 必须是列表")
        elif unresolved:
            errors.append(
                f"❌ Runtime Registry {name} 存在未解析关系: {sorted(str(item) for item in unresolved)}"
            )

        provenance_value = entry.get("provenance")
        provenance = provenance_value if isinstance(provenance_value, dict) else {}
        expected_skill_path = f"skills/{name}/SKILL.md"
        if provenance.get("skill_file") != expected_skill_path:
            errors.append(f"❌ Runtime Registry {name}.provenance.skill_file 非预期")
        skill_path = PROJECT_ROOT / expected_skill_path
        actual_skill_digest = sha256_file(skill_path) if skill_path.is_file() else None
        if provenance.get("skill_sha256") != actual_skill_digest:
            errors.append(f"❌ Runtime Registry {name} SKILL.md digest 漂移")

    stats_value = registry.get("stats")
    stats = stats_value if isinstance(stats_value, dict) else {}
    if stats.get("total_skills") != len(active_skill_names):
        errors.append("❌ Runtime Registry stats.total_skills 与 inventory 不一致")
    if stats.get("with_complete_policy_declarations") != coverage[
        "complete_policy_declarations"
    ]:
        errors.append(
            "❌ Runtime Registry stats.with_complete_policy_declarations 与 entries 不一致"
        )

    print(f"   Skills: {len(skills)}")
    print(f"   structured triggers: {coverage['structured_triggers']}")
    print(f"   typed contracts: {coverage['typed_contracts']}")
    print(f"   classified risk: {coverage['classified_risk']}")
    print(f"   runtime entrypoints: {coverage['runtime_entrypoints']}")
    print(f"   policy provenance: {coverage['policy_provenance']}")
    print(
        "   complete policy declarations: "
        f"{coverage['complete_policy_declarations']}"
    )
    if errors:
        print("\n".join(errors))
        return False, coverage
    print("✅ Runtime Registry 结构、来源与 fail-closed 默认值验证通过")
    return True, coverage


def validate_discovery_benchmark() -> tuple[bool, int]:
    print("\n🔍 验证 Skill discovery benchmark...")
    try:
        benchmark = load_yaml(DISCOVERY_BENCHMARK)
        registry = load_yaml(RUNTIME_REGISTRY)
        registry_skills = registry.get("skills")
        if not isinstance(registry_skills, dict):
            raise BenchmarkError("Runtime Registry skills must be an object")
        context_policy = validate_context_policy(
            load_yaml(DISCOVERY_CONTEXT_POLICY), set(registry_skills)
        )
        cases, top_k = validate_benchmark(
            benchmark,
            registry_skills,
            PROJECT_ROOT,
            context_policy,
        )
        pilot = validate_pilot_scope(benchmark, registry_skills)
    except (OSError, ValueError, yaml.YAMLError, BenchmarkError) as exc:
        print(f"❌ Skill discovery benchmark 验证失败: {exc}")
        return False, 0

    print(f"   status: {benchmark.get('status')}")
    print(f"   pilot workflow: {pilot.get('workflow')}")
    print(f"   pilot Skills: {len(pilot.get('primary_skills', []))}")
    print(f"   runtime stage: {pilot.get('runtime_stage')}")
    evidence_summary = summarize_case_evidence(cases)
    print(f"   total cases: {len(cases)}")
    print(f"   reviewed real cases: {evidence_summary['reviewed_real_cases']}")
    print(f"   fixture cases: {evidence_summary['fixture_cases']}")
    print(f"   synthetic cases: {evidence_summary['synthetic_cases']}")
    print(f"   default top-k: {top_k}")
    print(f"   interaction contexts: {len(context_policy['contexts'])}")
    if not cases:
        print("⚠️  Benchmark schema 有效，但尚无真实业务样本，未评估业务效果")
    else:
        print("✅ Skill discovery benchmark schema 验证通过")
    return True, int(evidence_summary["reviewed_real_cases"])


def validate_graph_references(
    graph_file: Path,
    graph_codes: set[str],
    active_skill_names: set[str],
    expected_skill_names: set[str],
) -> bool:
    print(f"\n🔍 验证 {graph_file.name}...")

    content = graph_file.read_text(encoding="utf-8")
    code_refs, skill_name_refs, unknown_code_refs, unknown_skill_name_refs = extract_graph_references(
        content,
        graph_codes,
        active_skill_names,
    )

    print(f"   引用 codes: {len(code_refs)}")
    print(f"   引用 skill names: {len(skill_name_refs)}")

    if unknown_code_refs:
        for code in sorted(unknown_code_refs):
            resolved_code = CODE_ALIASES.get(code, code)
            print(f"❌ 图谱引用未知 code: {code} (resolved: {resolved_code})")
        return False

    if unknown_skill_name_refs:
        for name in sorted(unknown_skill_name_refs):
            print(f"❌ 图谱引用未知 skill name: {name}")
        return False

    missing_skill_names = expected_skill_names - skill_name_refs
    unexpected_skill_names = skill_name_refs - expected_skill_names
    if missing_skill_names or unexpected_skill_names:
        print(
            "❌ 图谱文档与 graph node membership 不一致: "
            f"missing={sorted(missing_skill_names)}, "
            f"unexpected={sorted(unexpected_skill_names)}"
        )
        return False

    print(f"✅ {graph_file.name} 验证通过")
    return True


def main() -> None:
    print("=" * 60)
    print("Skills Graph 一致性验证")
    print("=" * 60)

    # 1. 验证 master index
    valid, active_skill_names, graph_codes, inventory_count = validate_master_index()
    if not valid:
        print("\n❌ Master index 验证失败")
        sys.exit(1)

    # 2. 验证路由规则
    if not validate_routing_rules(graph_codes):
        print("\n❌ 路由规则验证失败")
        sys.exit(1)

    # 3. 验证 runtime graph CSV 与 active inventory 的一致性
    (
        graph_csv_valid,
        node_codes_by_graph,
        node_names_by_graph,
        node_count,
        edge_count,
        route_count,
    ) = validate_runtime_graph_csvs(active_skill_names)
    if not graph_csv_valid:
        print("\n❌ Runtime graph CSV 验证失败")
        sys.exit(1)

    # 4. 验证生成 Registry 的结构、来源与 fail-closed 默认值
    registry_valid, registry_coverage = validate_runtime_registry(active_skill_names)
    if not registry_valid:
        print("\n❌ Runtime Registry 验证失败")
        sys.exit(1)

    # 5. 验证 discovery benchmark contract；无真实样本时只证明 schema 有效。
    benchmark_valid, benchmark_case_count = validate_discovery_benchmark()
    if not benchmark_valid:
        print("\n❌ Skill discovery benchmark 验证失败")
        sys.exit(1)

    # 6. 按 graph scope 验证所有图谱文档，避免跨图 code 误通过。
    for graph_name, graph_file in GRAPH_FILES:
        if not graph_file.exists():
            print(f"\n❌ 图谱文件不存在: {graph_file}")
            sys.exit(1)
        if not validate_graph_references(
            graph_file,
            node_codes_by_graph.get(graph_name, set()),
            active_skill_names,
            node_names_by_graph.get(graph_name, set()),
        ):
            print(f"\n❌ {graph_file.name} 验证失败")
            sys.exit(1)

    print("\n" + "=" * 60)
    print("✅ 所有验证通过！")
    print("=" * 60)
    print(f"\n统计:")
    print(f"  - Skills 总数: {inventory_count}")
    print(f"  - 图谱 code 数: {len(graph_codes)}")
    print(f"  - 图谱文件数: {len(GRAPH_FILES)}")
    print(f"  - graph-scoped nodes: {node_count}")
    print(f"  - normalized edges: {edge_count}")
    print(f"  - graph route rows: {route_count}")
    print(f"  - discovery real cases: {benchmark_case_count}")
    print(f"  - structured triggers: {registry_coverage['structured_triggers']}")
    print(f"  - typed contracts: {registry_coverage['typed_contracts']}")
    print(f"  - classified risk: {registry_coverage['classified_risk']}")


if __name__ == "__main__":
    main()
