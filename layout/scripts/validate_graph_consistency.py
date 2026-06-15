#!/usr/bin/env python3
"""Validate graph files, routing rules, and the master skill index."""

from __future__ import annotations

import re
import sys
from pathlib import Path
from typing import Any

import yaml  # type: ignore

PROJECT_ROOT = Path(__file__).parent.parent.parent
LAYOUT_DIR = PROJECT_ROOT / "layout"
SKILLS_DIR = PROJECT_ROOT / "skills"

GRAPH_SECTIONS = ("cbec_skills", "ecommerce_skills", "knowledge_engineering_skills")
ROUTING_METADATA_KEYS = {"version", "updated", "stats", "conflict_codes", "hub_interfaces"}
INVENTORY_REQUIRED_FIELDS = ("name", "dir", "domain", "capability", "complexity")
GRAPH_REQUIRED_FIELDS = ("code", "name", "dir", "domain", "capability", "complexity")
GRAPH_FILES = (
    SKILLS_DIR / "CBEC_CROSS_BORDER_SKILLS_GRAPH.md",
    SKILLS_DIR / "ECOMMERCE_OPERATION_GRAPH.md",
    SKILLS_DIR / "KNOWLEDGE_ENGINEERING_GRAPH.md",
)

CODE_ALIASES = {
    # ECOMMERCE_OPERATION graph uses short aliases for duplicated CBEC codes.
    "SGO": "SGO_ECOM",
    "SIF": "SIF_ECOM",
    "SSE": "SSE_ECOM",
}
TABLE_HEADER_CELLS = {"代码", "代号", "从", "到", "Skill 名称"}
NON_SKILL_CODE_TOKENS = {
    "ACOS",
    "AI",
    "API",
    "BMC",
    "CSV",
    "DUPLICATE",
    "FLEXIBLE",
    "GEO",
    "GTM",
    "HTML",
    "JSON",
    "KPI",
    "LLM",
    "MECE",
    "OCR",
    "PRD",
    "RAG",
    "RED",
    "ROI",
    "SEO",
    "SKU",
    "STRICT",
    "URL",
}
GRAPH_CODE_TOKEN_RE = re.compile(r"\b[A-Z][A-Z0-9_]{1,30}\b")
SKILL_NAME_TOKEN_RE = re.compile(r"\b[a-z][a-z0-9]+(?:-[a-z0-9]+)+\b")


def load_yaml(filepath: Path) -> dict[str, Any]:
    with filepath.open("r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def missing_fields(info: dict[str, Any], required_fields: tuple[str, ...]) -> list[str]:
    return [field for field in required_fields if field not in info]


def iter_routing_rules(routing_rules: dict[str, Any]) -> list[dict[str, Any]]:
    routes: list[dict[str, Any]] = []
    for domain, domain_routes in routing_rules.items():
        if domain in ROUTING_METADATA_KEYS or not isinstance(domain_routes, list):
            continue
        routes.extend(route for route in domain_routes if isinstance(route, dict))
    return routes


def iter_markdown_table_cells(content: str) -> list[str]:
    cells: list[str] = []
    for line in content.splitlines():
        stripped = line.strip()
        if not stripped.startswith("|"):
            continue
        row_cells = [cell.strip() for cell in stripped.strip("|").split("|")]
        if all(cell and set(cell.replace(":", "").strip()) <= {"-"} for cell in row_cells):
            continue
        cells.extend(cell for cell in row_cells if cell and cell not in TABLE_HEADER_CELLS)
    return cells


def is_route_id(token: str) -> bool:
    return bool(re.fullmatch(r"(?:[A-Z]+_)?R\d+", token))


def is_priority_token(token: str) -> bool:
    return bool(re.fullmatch(r"P\d+", token))


def should_report_unknown_code(token: str) -> bool:
    if token in NON_SKILL_CODE_TOKENS or is_route_id(token) or is_priority_token(token):
        return False
    return len(token) <= 4 or token.startswith(("KE_", "SIF_", "SGO_", "SSE_"))


def is_code_reference_cell(cell: str) -> bool:
    cleaned = re.sub(r"[*`]", "", cell).strip()
    if not GRAPH_CODE_TOKEN_RE.search(cleaned):
        return False
    return bool(re.fullmatch(r"[A-Z0-9_,\s~>\-/]+", cleaned))


def extract_graph_references(
    content: str,
    graph_codes: set[str],
    active_skill_names: set[str],
) -> tuple[set[str], set[str], set[str]]:
    code_refs: set[str] = set()
    skill_name_refs: set[str] = set()
    unknown_code_refs: set[str] = set()

    for cell in iter_markdown_table_cells(content):
        if is_code_reference_cell(cell):
            for token in GRAPH_CODE_TOKEN_RE.findall(cell):
                resolved_code = CODE_ALIASES.get(token, token)
                if resolved_code in graph_codes:
                    code_refs.add(resolved_code)
                elif should_report_unknown_code(token):
                    unknown_code_refs.add(token)

        for token in SKILL_NAME_TOKEN_RE.findall(cell):
            if token in active_skill_names:
                skill_name_refs.add(token)

    return code_refs, skill_name_refs, unknown_code_refs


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


def validate_graph_references(
    graph_file: Path,
    graph_codes: set[str],
    active_skill_names: set[str],
) -> bool:
    print(f"\n🔍 验证 {graph_file.name}...")

    content = graph_file.read_text(encoding="utf-8")
    code_refs, skill_name_refs, unknown_code_refs = extract_graph_references(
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

    # 3. 验证各个图谱
    for graph_file in GRAPH_FILES:
        if graph_file.exists():
            if not validate_graph_references(graph_file, graph_codes, active_skill_names):
                print(f"\n❌ {graph_file.name} 验证失败")
                sys.exit(1)

    print("\n" + "=" * 60)
    print("✅ 所有验证通过！")
    print("=" * 60)
    print(f"\n统计:")
    print(f"  - Skills 总数: {inventory_count}")
    print(f"  - 图谱 code 数: {len(graph_codes)}")
    print(f"  - 图谱文件数: {len(GRAPH_FILES)}")


if __name__ == "__main__":
    main()
