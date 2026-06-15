#!/usr/bin/env python3
"""
Sync layout/skills_master_index.yaml from layout/skills_structure.csv.

The CSV is the canonical inventory of active skills. The graph code sections are
kept for routing compatibility with routing_rules.yaml and graph documents.
"""

from __future__ import annotations

import argparse
import csv
import re
from collections import Counter
from datetime import date
from pathlib import Path
from typing import Any

import yaml  # type: ignore


FIELD_REQUIRED = ("name", "business_domain", "tech_type", "complexity")
GRAPH_SECTIONS = ("cbec_skills", "ecommerce_skills", "knowledge_engineering_skills")
DOMAIN_MAP = {
    "跨境电商": "CBEC",
    "知识工程": "KNOWLEDGE_ENGINEERING",
    "Skill管理": "SKILL_MANAGEMENT",
    "开发工具": "DEVTOOLS",
    "数据分析": "DATA_ANALYTICS",
    "数据洞察": "DATA_INSIGHTS",
    "文档处理": "DOCUMENT_PROCESSING",
}


def load_csv(csv_path: Path) -> list[dict[str, str]]:
    with csv_path.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    for idx, row in enumerate(rows, start=2):
        missing = [field for field in FIELD_REQUIRED if not row.get(field)]
        if missing:
            raise ValueError(f"{csv_path}:{idx} missing required fields: {', '.join(missing)}")
        if "[TODO]" in "".join(row.values()):
            raise ValueError(f"{csv_path}:{idx} still contains [TODO]: {row.get('name')}")
    return rows


def load_existing_graph_sections(master_path: Path, active_names: set[str]) -> dict[str, dict[str, Any]]:
    if not master_path.exists():
        return {section: {} for section in GRAPH_SECTIONS}
    data = yaml.safe_load(master_path.read_text(encoding="utf-8")) or {}
    graph_sections: dict[str, dict[str, Any]] = {}
    for section in GRAPH_SECTIONS:
        entries = data.get(section, {}) or {}
        filtered = {
            code: info
            for code, info in entries.items()
            if isinstance(info, dict) and info.get("name") in active_names
        }
        graph_sections[section] = filtered
    return graph_sections


def make_entry(row: dict[str, str]) -> dict[str, Any]:
    name = row["name"]
    return {
        "name": name,
        "dir": f"skills/{name}",
        "domain": DOMAIN_MAP.get(row["business_domain"], normalize_code(row["business_domain"])),
        "business_domain": row["business_domain"],
        "tech_type": row["tech_type"],
        "capability": first_non_empty(row.get("core_function"), row.get("description"), row.get("quick_tip")),
        "complexity": row["complexity"],
        "ecommerce_scenarios": row.get("ecommerce_scenarios", ""),
        "quick_tip": row.get("quick_tip", ""),
        "compatibility": row.get("compatibility", ""),
        "dependencies": row.get("dependencies", ""),
        "related_skills": split_list(row.get("related_skills", "")),
    }


def normalize_code(value: str) -> str:
    code = re.sub(r"[^A-Za-z0-9]+", "_", value).strip("_").upper()
    return code or "UNKNOWN"


def first_non_empty(*values: str | None) -> str:
    for value in values:
        if value:
            return value.strip()
    return ""


def split_list(value: str) -> list[str]:
    if not value:
        return []
    parts = re.split(r"[;,；，|]\s*", value)
    return [part.strip() for part in parts if part.strip()]


def build_index(rows: list[dict[str, str]], graph_sections: dict[str, dict[str, Any]]) -> dict[str, Any]:
    skills = {row["name"]: make_entry(row) for row in rows}
    by_business_domain = Counter(row["business_domain"] for row in rows)
    by_complexity = Counter(row["complexity"] for row in rows)
    by_tech_type = Counter(row["tech_type"] for row in rows)

    graph_code_entries = sum(len(entries) for entries in graph_sections.values())
    index: dict[str, Any] = {
        "version": "2.0.0",
        "updated": date.today().isoformat(),
        "source": "layout/skills_structure.csv",
        "notes": [
            "skills is the canonical full active inventory.",
            "graph code sections are retained for routing_rules.yaml and graph document compatibility.",
        ],
        "skills": skills,
    }
    index.update(graph_sections)
    index["stats"] = {
        "total_skills": len(skills),
        "graph_code_entries": graph_code_entries,
        "by_business_domain": dict(sorted(by_business_domain.items())),
        "by_complexity": dict(sorted(by_complexity.items())),
        "by_tech_type": dict(sorted(by_tech_type.items())),
    }
    return index


def main() -> int:
    parser = argparse.ArgumentParser(description="Sync skills_master_index.yaml from skills_structure.csv.")
    parser.add_argument(
        "--repo-root",
        type=Path,
        default=Path(__file__).resolve().parents[2],
        help="Repository root (default: inferred from script path)",
    )
    parser.add_argument("--dry-run", action="store_true", help="Print summary without writing YAML.")
    args = parser.parse_args()

    repo_root = args.repo_root.resolve()
    csv_path = repo_root / "layout" / "skills_structure.csv"
    master_path = repo_root / "layout" / "skills_master_index.yaml"

    rows = load_csv(csv_path)
    active_names = {row["name"] for row in rows}
    graph_sections = load_existing_graph_sections(master_path, active_names)
    index = build_index(rows, graph_sections)

    print(f"skills={len(index['skills'])}")
    print(f"graph_code_entries={index['stats']['graph_code_entries']}")
    print(f"source={csv_path}")

    if args.dry_run:
        return 0

    master_path.write_text(
        yaml.safe_dump(index, allow_unicode=True, sort_keys=False, width=120),
        encoding="utf-8",
    )
    print(f"saved={master_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
