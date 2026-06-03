from __future__ import annotations

import importlib.util
from pathlib import Path
from types import ModuleType

import yaml


REPO_ROOT = Path(__file__).resolve().parents[2]


def load_module(name: str, path: Path) -> ModuleType:
    spec = importlib.util.spec_from_file_location(name, path)
    assert spec is not None
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


sync_skills = load_module("sync_skills", REPO_ROOT / "layout/scripts/sync_skills.py")
sync_master_index = load_module(
    "sync_master_index", REPO_ROOT / "layout/scripts/sync_master_index.py"
)
validate_graph = load_module(
    "validate_graph_consistency",
    REPO_ROOT / "layout/scripts/validate_graph_consistency.py",
)


def test_extract_related_skills_only_accepts_known_skills() -> None:
    body = """
## Output

Save to `cross-border-claude-skills-daily-YYYYMMDD.md`.
Do not treat `cbec-intelligence-radar-YYYYMMDD` as a real skill.
Do not treat the current skill name `demo-skill` as related.

## Related Skills

- [mkt-paid-ads](./mkt-paid-ads)
- so-amazon-ppc-analyzer
- cbec-intelligence-radar-YYYYMMDD
"""

    related = sync_skills.extract_related_skills(
        body,
        {"demo-skill", "mkt-paid-ads", "so-amazon-ppc-analyzer"},
        "demo-skill",
    )

    assert related == "mkt-paid-ads, so-amazon-ppc-analyzer"


def test_parse_skill_md_filters_related_skills_from_inventory(tmp_path: Path) -> None:
    skill_dir = tmp_path / "demo-skill"
    skill_dir.mkdir()
    (skill_dir / "SKILL.md").write_text(
        """---
name: demo-skill
description: Use when testing related skill extraction.
complexity: standard
compatibility:
  claude: { status: "native" }
---

# Demo Skill

This body mentions cbec-intelligence-radar-YYYYMMDD as an output directory.

## Related Skills

- mkt-paid-ads
- not-a-real-skill
""",
        encoding="utf-8",
    )

    info = sync_skills.parse_skill_md(skill_dir, {"demo-skill", "mkt-paid-ads"})

    assert info is not None
    assert info.related_skills == "mkt-paid-ads"


def test_build_index_preserves_inventory_and_graph_sections() -> None:
    rows = [
        {
            "name": "mkt-paid-ads",
            "business_domain": "跨境电商",
            "tech_type": "Marketing",
            "description": "Paid ads audit",
            "core_function": "Audit paid advertising accounts",
            "complexity": "standard",
            "ecommerce_scenarios": "ads audit; budget allocation",
            "quick_tip": "Provide budget and platform data",
            "compatibility": "Claude/Kimi",
            "dependencies": "Python 3.8+",
            "related_skills": "so-amazon-ppc-analyzer；pp-jtbd-analyzer",
        }
    ]
    graph_sections = {
        "cbec_skills": {
            "ADS": {
                "code": "ADS",
                "name": "mkt-paid-ads",
                "dir": "skills/mkt-paid-ads",
                "domain": "CBEC",
                "capability": "Audit paid advertising accounts",
                "complexity": "standard",
            }
        },
        "ecommerce_skills": {},
        "knowledge_engineering_skills": {},
    }

    index = sync_master_index.build_index(rows, graph_sections)

    assert index["skills"]["mkt-paid-ads"]["domain"] == "CBEC"
    assert index["skills"]["mkt-paid-ads"]["related_skills"] == [
        "so-amazon-ppc-analyzer",
        "pp-jtbd-analyzer",
    ]
    assert index["stats"]["total_skills"] == 1
    assert index["stats"]["graph_code_entries"] == 1
    assert index["cbec_skills"]["ADS"]["name"] == "mkt-paid-ads"


def test_load_existing_graph_sections_filters_removed_skills(tmp_path: Path) -> None:
    master_path = tmp_path / "skills_master_index.yaml"
    master_path.write_text(
        yaml.safe_dump(
            {
                "cbec_skills": {
                    "KEEP": {"name": "mkt-paid-ads"},
                    "DROP": {"name": "removed-skill"},
                },
                "ecommerce_skills": {},
                "knowledge_engineering_skills": {},
            },
            allow_unicode=True,
        ),
        encoding="utf-8",
    )

    sections = sync_master_index.load_existing_graph_sections(
        master_path,
        {"mkt-paid-ads"},
    )

    assert set(sections["cbec_skills"]) == {"KEEP"}


def test_validate_master_index_accepts_valid_inventory(tmp_path: Path, monkeypatch) -> None:
    layout_dir = tmp_path / "layout"
    skill_dir = tmp_path / "skills/mkt-paid-ads"
    layout_dir.mkdir()
    skill_dir.mkdir(parents=True)
    (layout_dir / "skills_master_index.yaml").write_text(
        yaml.safe_dump(
            {
                "skills": {
                    "mkt-paid-ads": {
                        "name": "mkt-paid-ads",
                        "dir": "skills/mkt-paid-ads",
                        "domain": "CBEC",
                        "capability": "Audit paid advertising accounts",
                        "complexity": "standard",
                    }
                },
                "cbec_skills": {
                    "ADS": {
                        "code": "ADS",
                        "name": "mkt-paid-ads",
                        "dir": "skills/mkt-paid-ads",
                        "domain": "CBEC",
                        "capability": "Audit paid advertising accounts",
                        "complexity": "standard",
                    }
                },
                "ecommerce_skills": {},
                "knowledge_engineering_skills": {},
            },
            allow_unicode=True,
        ),
        encoding="utf-8",
    )
    monkeypatch.setattr(validate_graph, "PROJECT_ROOT", tmp_path)
    monkeypatch.setattr(validate_graph, "LAYOUT_DIR", layout_dir)

    valid, active_names, graph_codes, inventory_count = validate_graph.validate_master_index()

    assert valid is True
    assert active_names == {"mkt-paid-ads"}
    assert graph_codes == {"ADS"}
    assert inventory_count == 1


def test_validate_master_index_rejects_missing_skill_directory(
    tmp_path: Path,
    monkeypatch,
) -> None:
    layout_dir = tmp_path / "layout"
    layout_dir.mkdir()
    (layout_dir / "skills_master_index.yaml").write_text(
        yaml.safe_dump(
            {
                "skills": {
                    "mkt-paid-ads": {
                        "name": "mkt-paid-ads",
                        "dir": "skills/mkt-paid-ads",
                        "domain": "CBEC",
                        "capability": "Audit paid advertising accounts",
                        "complexity": "standard",
                    }
                },
                "cbec_skills": {},
                "ecommerce_skills": {},
                "knowledge_engineering_skills": {},
            },
            allow_unicode=True,
        ),
        encoding="utf-8",
    )
    monkeypatch.setattr(validate_graph, "PROJECT_ROOT", tmp_path)
    monkeypatch.setattr(validate_graph, "LAYOUT_DIR", layout_dir)

    valid, _, _, _ = validate_graph.validate_master_index()

    assert valid is False


def test_validate_routing_rules_rejects_unknown_graph_code(
    tmp_path: Path,
    monkeypatch,
) -> None:
    layout_dir = tmp_path / "layout"
    layout_dir.mkdir()
    (layout_dir / "routing_rules.yaml").write_text(
        yaml.safe_dump(
            {
                "version": "test",
                "cbec": [
                    {
                        "rule_id": "R001",
                        "from": "ADS",
                        "to": "MISSING",
                    }
                ],
            },
            allow_unicode=True,
        ),
        encoding="utf-8",
    )
    monkeypatch.setattr(validate_graph, "LAYOUT_DIR", layout_dir)

    assert validate_graph.validate_routing_rules({"ADS"}) is False
