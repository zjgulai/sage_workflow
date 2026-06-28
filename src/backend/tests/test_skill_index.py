from __future__ import annotations

import csv
import os
from pathlib import Path

import yaml

from app.core.config import Settings, get_settings
from app.services.routing_rules import RoutingRulesService
from app.services.skill_index import SkillIndexService

CATALOG_FIELDS = [
    "business_domain",
    "tech_type",
    "name",
    "description",
    "core_function",
    "input",
    "output",
    "use_cases",
    "related_skills",
    "ecommerce_scenarios",
    "complexity",
    "dependencies",
    "compatibility",
    "quick_tip",
]


def write_catalog(
    repository_root: Path,
    skill_names: list[str],
    mtime_ns: int,
) -> None:
    layout_dir = repository_root / "layout"
    layout_dir.mkdir(exist_ok=True)
    catalog_path = layout_dir / "skills_structure.csv"

    with catalog_path.open("w", newline="", encoding="utf-8") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=CATALOG_FIELDS)
        writer.writeheader()
        for name in skill_names:
            writer.writerow(
                {
                    "business_domain": "跨境电商",
                    "tech_type": "Marketing",
                    "name": name,
                    "description": f"{name} description",
                    "core_function": f"{name} core function",
                    "input": "input",
                    "output": "output",
                    "use_cases": "use case",
                    "related_skills": "",
                    "ecommerce_scenarios": "scenario",
                    "complexity": "standard",
                    "dependencies": "Python 3.8+",
                    "compatibility": "Claude",
                    "quick_tip": f"use {name}",
                }
            )

    os.utime(catalog_path, ns=(mtime_ns, mtime_ns))


def test_skill_index_loads_repository_catalog() -> None:
    service = SkillIndexService(get_settings())

    skills = service.list_skills()

    assert len(skills) > 20
    assert service.get_skill("bm-brand-voice-extractor") is not None


def test_skill_index_filters_by_search_query() -> None:
    service = SkillIndexService(get_settings())

    skills = service.list_skills(q="brand voice")

    assert any(skill.name == "bm-brand-voice-extractor" for skill in skills)


def test_skill_index_refreshes_when_catalog_file_changes(tmp_path: Path) -> None:
    write_catalog(tmp_path, ["old-skill"], 1_700_000_000_000_000_000)
    service = SkillIndexService(Settings(repository_root=tmp_path))

    assert service.get_skill("old-skill") is not None

    write_catalog(tmp_path, ["new-skill"], 1_700_000_001_000_000_000)

    assert service.get_skill("new-skill") is not None
    assert service.get_skill("old-skill") is None


def write_routing_rules(
    repository_root: Path,
    rule_ids: list[str],
    mtime_ns: int,
) -> None:
    layout_dir = repository_root / "layout"
    layout_dir.mkdir(exist_ok=True)
    routing_path = layout_dir / "routing_rules.yaml"
    routing_path.write_text(
        yaml.safe_dump(
            {
                "version": "test",
                "updated": "2026-06-11",
                "conflict_codes": [],
                "cbec_routing": [
                    {
                        "rule_id": rule_id,
                        "from": "SRC",
                        "to": "DST",
                        "condition": "test_condition",
                        "threshold": 0.5,
                        "priority": index + 1,
                        "fallback": "",
                        "conflict_codes": [],
                        "description": "test rule",
                    }
                    for index, rule_id in enumerate(rule_ids)
                ],
                "ecommerce_routing": [],
                "ke_routing": [],
            },
            allow_unicode=True,
        ),
        encoding="utf-8",
    )
    os.utime(routing_path, ns=(mtime_ns, mtime_ns))


def test_routing_rules_refresh_when_yaml_file_changes(tmp_path: Path) -> None:
    write_routing_rules(tmp_path, ["CBEC_R001"], 1_700_000_000_000_000_000)
    service = RoutingRulesService(Settings(repository_root=tmp_path))

    assert service.list_rules().total == 1

    write_routing_rules(
        tmp_path,
        ["CBEC_R001", "CBEC_R002"],
        1_700_000_001_000_000_000,
    )

    assert service.list_rules().total == 2
