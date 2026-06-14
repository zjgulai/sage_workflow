from __future__ import annotations

import hashlib
import importlib.util
import json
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
audit_skill_cases = load_module(
    "audit_skill_case_coverage",
    REPO_ROOT / "layout/scripts/audit_skill_case_coverage.py",
)
audit_skill_docs = load_module(
    "audit_skill_document_debt",
    REPO_ROOT / "layout/scripts/audit_skill_document_debt.py",
)
validate_golden_fixtures = load_module(
    "validate_golden_fixtures",
    REPO_ROOT / "layout/scripts/validate_golden_fixtures.py",
)
plan_readonly_evidence = load_module(
    "plan_production_readonly_evidence",
    REPO_ROOT / "layout/scripts/plan_production_readonly_evidence.py",
)
plan_l3_readonly_collection = load_module(
    "plan_l3_readonly_evidence_collection",
    REPO_ROOT / "layout/scripts/plan_l3_readonly_evidence_collection.py",
)
collect_l3_readonly_package = load_module(
    "collect_l3_readonly_evidence_package",
    REPO_ROOT / "layout/scripts/collect_l3_readonly_evidence_package.py",
)
validate_l3_readonly_package = load_module(
    "validate_l3_readonly_evidence_package",
    REPO_ROOT / "layout/scripts/validate_l3_readonly_evidence_package.py",
)
build_l3_readonly_registry = load_module(
    "build_l3_readonly_evidence_registry",
    REPO_ROOT / "layout/scripts/build_l3_readonly_evidence_registry.py",
)
plan_l3_batch3_strategy = load_module(
    "plan_l3_batch3_candidate_strategy",
    REPO_ROOT / "layout/scripts/plan_l3_batch3_candidate_strategy.py",
)
validate_l3_batch3_user_export_manifest = load_module(
    "validate_l3_batch3_user_export_manifest",
    REPO_ROOT / "layout/scripts/validate_l3_batch3_user_export_manifest.py",
)
build_l3_batch3_manifest_preflight_sop = load_module(
    "build_l3_batch3_manifest_preflight_sop",
    REPO_ROOT / "layout/scripts/build_l3_batch3_manifest_preflight_sop.py",
)
run_l3_batch3_manifest_intake_dry_run = load_module(
    "run_l3_batch3_manifest_intake_dry_run",
    REPO_ROOT / "layout/scripts/run_l3_batch3_manifest_intake_dry_run.py",
)
plan_l3_batch3_manifest_evidence_package = load_module(
    "plan_l3_batch3_manifest_evidence_package",
    REPO_ROOT / "layout/scripts/plan_l3_batch3_manifest_evidence_package.py",
)
collect_l3_batch3_manifest_evidence_package = load_module(
    "collect_l3_batch3_manifest_evidence_package",
    REPO_ROOT / "layout/scripts/collect_l3_batch3_manifest_evidence_package.py",
)
plan_legacy_momcozy = load_module(
    "plan_legacy_momcozy_remediation",
    REPO_ROOT / "layout/scripts/plan_legacy_momcozy_remediation.py",
)
preflight_legacy_momcozy = load_module(
    "preflight_legacy_momcozy_remediation",
    REPO_ROOT / "layout/scripts/preflight_legacy_momcozy_remediation.py",
)
plan_legacy_execution = load_module(
    "plan_legacy_momcozy_execution",
    REPO_ROOT / "layout/scripts/plan_legacy_momcozy_execution.py",
)
execute_legacy_momcozy = load_module(
    "execute_legacy_momcozy_remediation",
    REPO_ROOT / "layout/scripts/execute_legacy_momcozy_remediation.py",
)
plan_empty_momcozy_cleanup = load_module(
    "plan_empty_momcozy_directory_cleanup",
    REPO_ROOT / "layout/scripts/plan_empty_momcozy_directory_cleanup.py",
)
execute_empty_momcozy_cleanup = load_module(
    "execute_empty_momcozy_directory_cleanup",
    REPO_ROOT / "layout/scripts/execute_empty_momcozy_directory_cleanup.py",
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


def write_markdown(path: Path, title: str, module: str, topic: str, body: str = "") -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        f"""---
title: {title}
doc_type: other
module: {module}
topic: {topic}
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# {title}

{body}
""",
        encoding="utf-8",
    )


def write_skill_catalog(root: Path, rows: list[dict[str, str]]) -> None:
    layout_dir = root / "layout"
    layout_dir.mkdir()
    fields = ["business_domain", "tech_type", "name", "description", "complexity"]
    lines = [",".join(fields)]
    for row in rows:
        lines.append(",".join(row.get(field, "") for field in fields))
    (layout_dir / "skills_structure.csv").write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_golden_fixture(path: Path, overrides: dict | None = None) -> None:
    payload = {
        "schema_version": "2026-06-12.batch9z.v1",
        "skill": "demo-skill",
        "case_slug": "demo-case",
        "contract_type": "demo_contract",
        "evidence_grade": "L2-fixture-or-dry-run",
        "required_output_fields": ["field_a", "field_b", "evidence_boundary"],
        "contract_rules": ["fixture output must preserve evidence boundary"],
        "failure_modes": [
            "missing evidence boundary",
            "claiming production execution",
            "dropping required field",
        ],
        "forbidden_claims": [
            "Do not claim production execution.",
            "Do not claim customer approval.",
            "Do not claim live side effects.",
        ],
        "evidence_boundary": "fixture-only demo contract; no production execution",
    }
    if overrides:
        payload.update(overrides)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False) + "\n", encoding="utf-8")


def write_readonly_collection_case(root: Path, skill_name: str) -> None:
    skill_dir = root / "skills" / skill_name
    (skill_dir / "SKILL.md").parent.mkdir(parents=True, exist_ok=True)
    (skill_dir / "SKILL.md").write_text(
        f"---\nname: {skill_name}\ndescription: Analyze local skill assets.\n---\n",
        encoding="utf-8",
    )
    case_dir = skill_dir / "tests/cases/demo-case"
    write_golden_fixture(
        case_dir / "golden-fixture.json",
        {
            "skill": skill_name,
            "case_slug": "demo-case",
            "evidence_boundary": "fixture-only local governance contract; no production write",
        },
    )
    write_markdown(
        case_dir / "scenario-output.md",
        f"{skill_name} 输出",
        skill_name,
        "test-output-demo-case",
    )
    (case_dir / "validation.json").write_text(
        '{"skill": "%s", "case_slug": "demo-case", "result": "pass"}\n' % skill_name,
        encoding="utf-8",
    )


def write_sample_l3_readonly_package(root: Path, monkeypatch) -> tuple[dict, Path, Path]:
    write_skill_catalog(
        root,
        [
            {
                "business_domain": "知识工程",
                "tech_type": "Knowledge",
                "name": "kee-semantic-bucketer",
                "description": "Bucket local skill governance tags",
                "complexity": "complex",
            },
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "lute-skills-eval",
                "description": "Evaluate local skill assets",
                "complexity": "complex",
            },
        ],
    )
    (root / "layout/skills_master_index.yaml").write_text("{}\n", encoding="utf-8")
    for skill_name in ["kee-semantic-bucketer", "lute-skills-eval"]:
        write_readonly_collection_case(root, skill_name)

    monkeypatch.setattr(
        collect_l3_readonly_package,
        "repository_commit",
        lambda package_root: "abc123",
    )
    package = collect_l3_readonly_package.build_package(root)

    package_json_path = (
        root
        / "docs/workflows/workflow-l3-readonly-evidence-package-batch1-data-stable.json"
    )
    package_md_path = (
        root / "docs/workflows/workflow-l3-readonly-evidence-package-batch1-stable.md"
    )
    package_json_path.parent.mkdir(parents=True, exist_ok=True)
    package_json_path.write_text(
        json.dumps(package, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    package_md_path.write_text(
        collect_l3_readonly_package.render_markdown(package, include_frontmatter=True),
        encoding="utf-8",
    )
    return package, package_json_path, package_md_path


def write_sample_l3_readonly_registry_assets(root: Path, monkeypatch) -> None:
    write_skill_catalog(
        root,
        [
            {
                "business_domain": "知识工程",
                "tech_type": "Knowledge",
                "name": "kee-semantic-bucketer",
                "description": "Bucket local skill governance tags",
                "complexity": "complex",
            },
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "lute-skills-eval",
                "description": "Evaluate local skill assets",
                "complexity": "complex",
            },
            {
                "business_domain": "品牌",
                "tech_type": "Research",
                "name": "bm-brand-voice-extractor",
                "description": "Analyze local brand materials",
                "complexity": "standard",
            },
            {
                "business_domain": "跨境电商",
                "tech_type": "MarketReport",
                "name": "cbec-category-sourcing-report",
                "description": "Generate local category sourcing report",
                "complexity": "minimal",
            },
        ],
    )
    (root / "layout/skills_master_index.yaml").write_text("{}\n", encoding="utf-8")
    for skill_name in [
        "kee-semantic-bucketer",
        "lute-skills-eval",
        "bm-brand-voice-extractor",
        "cbec-category-sourcing-report",
    ]:
        write_readonly_collection_case(root, skill_name)

    monkeypatch.setattr(
        collect_l3_readonly_package,
        "repository_commit",
        lambda package_root: "abc123",
    )
    output_dir = root / "docs/workflows"
    output_dir.mkdir(parents=True, exist_ok=True)
    for batch_id in ["local-assets-batch1", "local-assets-batch2"]:
        package = collect_l3_readonly_package.build_package(root, batch_id=batch_id)
        batch_number = "batch1" if batch_id == "local-assets-batch1" else "batch2"
        (output_dir / f"workflow-l3-readonly-evidence-package-{batch_number}-data-stable.json").write_text(
            json.dumps(package, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        (output_dir / f"workflow-l3-readonly-evidence-package-{batch_number}-stable.md").write_text(
            collect_l3_readonly_package.render_markdown(
                package,
                include_frontmatter=True,
            ),
            encoding="utf-8",
        )


def write_sample_l3_batch3_strategy_assets(root: Path, monkeypatch) -> None:
    write_skill_catalog(
        root,
        [
            {
                "business_domain": "知识工程",
                "tech_type": "Knowledge",
                "name": "kee-semantic-bucketer",
                "description": "Bucket local skill governance tags",
                "complexity": "complex",
            },
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "lute-skills-eval",
                "description": "Evaluate local skill assets",
                "complexity": "complex",
            },
            {
                "business_domain": "品牌",
                "tech_type": "Research",
                "name": "bm-brand-voice-extractor",
                "description": "Analyze local brand materials",
                "complexity": "standard",
            },
            {
                "business_domain": "跨境电商",
                "tech_type": "MarketReport",
                "name": "cbec-category-sourcing-report",
                "description": "Generate local category sourcing report",
                "complexity": "minimal",
            },
            {
                "business_domain": "跨境电商",
                "tech_type": "VOC",
                "name": "cbec-customer-voice-analyzer",
                "description": "Analyze ecommerce platform export and review export",
                "complexity": "standard",
            },
            {
                "business_domain": "GTM",
                "tech_type": "Research",
                "name": "gtm-icp-research",
                "description": "Profile ICP from readonly export and query result",
                "complexity": "standard",
            },
            {
                "business_domain": "SEO",
                "tech_type": "Audit",
                "name": "seo-technical-audit",
                "description": "Analyze SEO crawl report and search console export",
                "complexity": "complex",
            },
        ],
    )
    (root / "layout/skills_master_index.yaml").write_text("{}\n", encoding="utf-8")
    for skill_name in [
        "kee-semantic-bucketer",
        "lute-skills-eval",
        "bm-brand-voice-extractor",
        "cbec-category-sourcing-report",
        "cbec-customer-voice-analyzer",
        "gtm-icp-research",
        "seo-technical-audit",
    ]:
        write_readonly_collection_case(root, skill_name)

    monkeypatch.setattr(
        collect_l3_readonly_package,
        "repository_commit",
        lambda package_root: "abc123",
    )
    output_dir = root / "docs/workflows"
    output_dir.mkdir(parents=True, exist_ok=True)
    for batch_id in ["local-assets-batch1", "local-assets-batch2"]:
        package = collect_l3_readonly_package.build_package(root, batch_id=batch_id)
        batch_number = "batch1" if batch_id == "local-assets-batch1" else "batch2"
        (
            output_dir
            / f"workflow-l3-readonly-evidence-package-{batch_number}-data-stable.json"
        ).write_text(
            json.dumps(package, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        (
            output_dir
            / f"workflow-l3-readonly-evidence-package-{batch_number}-stable.md"
        ).write_text(
            collect_l3_readonly_package.render_markdown(
                package,
                include_frontmatter=True,
            ),
            encoding="utf-8",
        )


def write_sample_l3_batch3_manifest_preflight_assets(root: Path, monkeypatch) -> None:
    write_sample_l3_batch3_strategy_assets(root, monkeypatch)
    scripts_dir = root / "layout/scripts"
    scripts_dir.mkdir(parents=True, exist_ok=True)
    for script_name in [
        "validate_l3_batch3_user_export_manifest.py",
        "plan_l3_batch3_candidate_strategy.py",
    ]:
        (scripts_dir / script_name).write_text("# test reference path\n", encoding="utf-8")

    output_dir = root / "docs/workflows"
    strategy = plan_l3_batch3_strategy.build_strategy(root)
    (output_dir / "workflow-l3-batch3-candidate-strategy-data-stable.json").write_text(
        json.dumps(strategy, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    template = validate_l3_batch3_user_export_manifest.build_template(
        skill="cbec-customer-voice-analyzer",
        source_type="user_provided_platform_export_snapshot",
    )
    (output_dir / "workflow-l3-batch3-user-export-manifest-template-data-stable.json").write_text(
        json.dumps(template, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    sample = validate_l3_batch3_user_export_manifest.build_sample_manifest(
        skill="cbec-customer-voice-analyzer",
        source_type="user_provided_platform_export_snapshot",
    )
    (output_dir / "workflow-l3-batch3-user-export-manifest-sample-valid-data-stable.json").write_text(
        json.dumps(sample, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )


def write_l3_batch3_collector_case(
    root: Path,
    monkeypatch,
    *,
    source_exists: bool = True,
    template_manifest: bool = False,
    size_override: int | None = None,
    sha_override: str | None = None,
) -> tuple[Path, Path]:
    write_sample_l3_batch3_manifest_preflight_assets(root, monkeypatch)
    monkeypatch.setattr(
        collect_l3_batch3_manifest_evidence_package,
        "repository_commit",
        lambda package_root: "abc123",
    )

    export_rel = (
        "tmp/outputs/tmp-user-provided-redacted-export-cbec-customer-voice-analyzer-"
        "user_provided_platform_export_snapshot-20260613-01.csv"
    )
    export_path = root / export_rel
    export_content = (
        "export_date,marketplace,review_theme,mention_count\n"
        "2026-06-01,US,battery-life,4\n"
        "2026-06-01,US,pump-noise,3\n"
    )
    export_bytes = export_content.encode("utf-8")
    if source_exists:
        export_path.parent.mkdir(parents=True, exist_ok=True)
        export_path.write_text(export_content, encoding="utf-8")

    if template_manifest:
        manifest = validate_l3_batch3_user_export_manifest.build_template(
            skill="cbec-customer-voice-analyzer",
            source_type="user_provided_platform_export_snapshot",
        )
    else:
        manifest = validate_l3_batch3_user_export_manifest.build_sample_manifest(
            skill="cbec-customer-voice-analyzer",
            source_type="user_provided_platform_export_snapshot",
        )
    manifest.update(
        {
            "source_file_path": export_rel,
            "source_file_size_bytes": (
                size_override if size_override is not None else len(export_bytes)
            ),
            "sha256": sha_override or hashlib.sha256(export_bytes).hexdigest(),
        }
    )

    manifest_path = (
        root
        / "tmp/outputs/tmp-user-provided-manifest-cbec-customer-voice-analyzer-user_provided_platform_export_snapshot-20260613-01.json"
    )
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    return manifest_path, export_path


def test_audit_skill_case_coverage_reports_levels_and_zero_issues(tmp_path: Path) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "demo-skill",
                "description": "Demo skill",
                "complexity": "complex",
            }
        ],
    )
    skill_dir = tmp_path / "skills/demo-skill"
    (skill_dir / "tests/cases/demo-case").mkdir(parents=True)
    (skill_dir / "SKILL.md").write_text("---\nname: demo-skill\n---\n", encoding="utf-8")
    write_markdown(
        skill_dir / "examples/demo-skill-success-case-demo-case-stable.md",
        "demo-skill 成功案例：Demo Case",
        "demo-skill",
        "success-case-demo-case",
    )
    for filename, topic in [
        ("scenario-input.md", "test-input-demo-case"),
        ("scenario-output.md", "test-output-demo-case"),
        ("acceptance-checklist.md", "acceptance-demo-case"),
        ("optimization-notes.md", "optimization-demo-case"),
    ]:
        write_markdown(
            skill_dir / "tests/cases/demo-case" / filename,
            f"demo-skill {filename}",
            "demo-skill",
            topic,
        )
    (skill_dir / "tests/cases/demo-case/validation.json").write_text(
        """{
  "skill": "demo-skill",
  "case_slug": "demo-case",
  "result": "pass",
  "checks": {
    "trigger_accuracy": "pass",
    "input_completeness": "pass",
    "output_boundary": "pass",
    "evidence_traceability": "pass",
    "no_fabrication": "pass",
    "actionability": "pass",
    "residual_risk": "pass"
  },
  "success_case_path": "examples/demo-skill-success-case-demo-case-stable.md"
}
""",
        encoding="utf-8",
    )

    report = audit_skill_cases.build_report(tmp_path)

    assert report["total_skills"] == 1
    assert report["with_case_tests"] == 1
    assert report["with_success_cases"] == 1
    assert report["coverage_levels"]["L2"] == 1
    assert report["issue_count"] == 0


def test_audit_skill_case_coverage_flags_invalid_validation(tmp_path: Path) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "broken-skill",
                "description": "Broken skill",
                "complexity": "complex",
            }
        ],
    )
    case_dir = tmp_path / "skills/broken-skill/tests/cases/broken-case"
    case_dir.mkdir(parents=True)
    (tmp_path / "skills/broken-skill/SKILL.md").write_text(
        "---\nname: broken-skill\n---\n",
        encoding="utf-8",
    )
    write_markdown(
        case_dir / "scenario-output.md",
        "broken-skill 输出",
        "broken-skill",
        "test-output-broken-case",
    )
    (case_dir / "validation.json").write_text(
        '{"skill": "broken-skill", "case_slug": "broken-case"}\n',
        encoding="utf-8",
    )

    report = audit_skill_cases.build_report(tmp_path)
    codes = {issue["code"] for issue in report["issues"]}

    assert report["issue_count"] > 0
    assert "CASE001" in codes
    assert "VAL002" in codes


def test_audit_skill_case_coverage_markdown_report_has_frontmatter(tmp_path: Path) -> None:
    report = {
        "total_skills": 0,
        "with_momcozy_output": 0,
        "with_case_tests": 0,
        "with_success_cases": 0,
        "with_py_tests": 0,
        "coverage_levels": {"L0": 0, "L1": 0, "L2": 0, "L3": 0, "missing": 0},
        "issue_count": 0,
        "issues": [],
        "next_case_upgrade_queue": [],
        "skills": [],
    }

    markdown = audit_skill_cases.render_markdown(report, include_frontmatter=True)

    assert markdown.startswith("---\ntitle: Skill 案例覆盖率审计报告")
    assert "Gate issues: 0" in markdown


def test_audit_skill_document_debt_tracks_legacy_momcozy_without_blocking(tmp_path: Path) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "demo-skill",
                "description": "Demo skill",
                "complexity": "complex",
            }
        ],
    )
    skill_dir = tmp_path / "skills/demo-skill"
    write_markdown(
        skill_dir / "examples/demo-skill-success-case-demo-case-stable.md",
        "demo-skill 成功案例：Demo Case",
        "demo-skill",
        "success-case-demo-case",
    )
    write_markdown(
        skill_dir / "tests/cases/demo-case/scenario-output.md",
        "demo-skill 输出",
        "demo-skill",
        "test-output-demo-case",
    )
    momcozy_dir = skill_dir / "tests/momcozy"
    momcozy_dir.mkdir(parents=True)
    (momcozy_dir / "scenario-output.md").write_text(
        "# Legacy Momcozy output\n",
        encoding="utf-8",
    )
    (momcozy_dir / "README.md").write_text(
        "# Legacy Momcozy case\n",
        encoding="utf-8",
    )
    (momcozy_dir / "phase-a-validation.json").write_text(
        '{"result": "pass"}\n',
        encoding="utf-8",
    )

    report = audit_skill_docs.build_report(tmp_path)

    assert report["blocking_issue_count"] == 0
    assert report["debt_issue_count"] == 2
    assert report["legacy_momcozy_skill_count"] == 1
    assert report["legacy_only_needs_case_count"] == 0
    assert report["no_case_evidence_count"] == 0
    assert report["strict_gate_status"] == "pass"
    assert report["legacy_debt_policy"] == "non_blocking_when_superseded_by_tests_cases"
    assert report["recommended_legacy_action"] == "retain_legacy_momcozy_in_place_and_track_debt"
    assert report["skills"][0]["legacy_state"] == "legacy_superseded_by_cases"


def test_audit_skill_document_debt_blocks_legacy_only_momcozy(
    tmp_path: Path,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "legacy-only-skill",
                "description": "Legacy only skill",
                "complexity": "complex",
            }
        ],
    )
    momcozy_dir = tmp_path / "skills/legacy-only-skill/tests/momcozy"
    momcozy_dir.mkdir(parents=True)
    (momcozy_dir / "scenario-output.md").write_text(
        "# Legacy Momcozy output\n",
        encoding="utf-8",
    )

    report = audit_skill_docs.build_report(tmp_path)
    codes = {issue["code"] for issue in report["issues"]}

    assert report["blocking_issue_count"] == 1
    assert report["legacy_only_needs_case_count"] == 1
    assert report["strict_gate_status"] == "fail"
    assert "DOC003" in codes


def test_audit_skill_document_debt_blocks_missing_case_evidence(
    tmp_path: Path,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "missing-case-skill",
                "description": "Missing case skill",
                "complexity": "complex",
            }
        ],
    )
    (tmp_path / "skills/missing-case-skill").mkdir(parents=True)

    report = audit_skill_docs.build_report(tmp_path)
    codes = {issue["code"] for issue in report["issues"]}

    assert report["blocking_issue_count"] == 1
    assert report["no_case_evidence_count"] == 1
    assert report["strict_gate_status"] == "fail"
    assert "DOC004" in codes


def test_audit_skill_document_debt_flags_formal_markdown_without_frontmatter(
    tmp_path: Path,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "broken-skill",
                "description": "Broken skill",
                "complexity": "complex",
            }
        ],
    )
    formal_path = tmp_path / "skills/broken-skill/tests/cases/broken-case/scenario-output.md"
    formal_path.parent.mkdir(parents=True)
    formal_path.write_text("# Missing frontmatter\n", encoding="utf-8")

    report = audit_skill_docs.build_report(tmp_path)

    assert report["blocking_issue_count"] == 1
    assert report["issues"][0]["severity"] == "error"
    assert report["issues"][0]["code"] == "DOC001"


def test_audit_skill_document_debt_markdown_report_has_frontmatter() -> None:
    report = {
        "total_skills": 0,
        "formal_markdown_count": 0,
        "formal_frontmatter_issue_count": 0,
        "legacy_momcozy_skill_count": 0,
        "legacy_momcozy_markdown_count": 0,
        "legacy_momcozy_json_count": 0,
        "legacy_momcozy_missing_frontmatter_count": 0,
        "legacy_only_needs_case_count": 0,
        "no_case_evidence_count": 0,
        "blocking_issue_count": 0,
        "debt_issue_count": 0,
        "strict_gate_status": "pass",
        "legacy_debt_policy": "non_blocking_when_superseded_by_tests_cases",
        "recommended_legacy_action": "no_document_debt_action_required",
        "issues": [],
        "skills": [],
    }

    markdown = audit_skill_docs.render_markdown(report, include_frontmatter=True)

    assert markdown.startswith("---\ntitle: Skill 文档债务与旧证据关系审计报告")
    assert "Blocking issues: 0" in markdown
    assert "Strict gate status: pass" in markdown


def test_validate_golden_fixtures_accepts_repo_style_fixture(tmp_path: Path) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "demo-skill",
                "description": "Demo skill",
                "complexity": "complex",
            }
        ],
    )
    write_golden_fixture(
        tmp_path / "skills/demo-skill/tests/cases/demo-case/golden-fixture.json",
        {
            "metric_formulas": [
                {"name": "demo_ratio", "formula": "demo_count / total_count"}
            ],
            "threshold_rules": ["missing denominator blocks ratio calculation"],
        },
    )

    report = validate_golden_fixtures.build_report(tmp_path)

    assert report["total_skills"] == 1
    assert report["case_dir_count"] == 1
    assert report["golden_fixture_count"] == 1
    assert report["valid_fixture_count"] == 1
    assert report["schema_issue_count"] == 0
    assert report["strict_gate_status"] == "pass"
    assert report["evidence_grade_counts"] == {"L2-fixture-or-dry-run": 1}


def test_validate_golden_fixtures_flags_missing_and_invalid_json(tmp_path: Path) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "missing-skill",
                "description": "Missing fixture skill",
                "complexity": "complex",
            },
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "invalid-skill",
                "description": "Invalid fixture skill",
                "complexity": "complex",
            },
        ],
    )
    (tmp_path / "skills/missing-skill/tests/cases/missing-case").mkdir(parents=True)
    invalid_path = tmp_path / "skills/invalid-skill/tests/cases/invalid-case/golden-fixture.json"
    invalid_path.parent.mkdir(parents=True)
    invalid_path.write_text("{not-json}\n", encoding="utf-8")

    report = validate_golden_fixtures.build_report(tmp_path)
    codes = {issue["code"] for issue in report["issues"]}

    assert report["case_dir_count"] == 2
    assert report["missing_golden_fixture_count"] == 1
    assert report["schema_issue_count"] == 2
    assert report["strict_gate_status"] == "fail"
    assert {"GF001", "GF002"}.issubset(codes)


def test_validate_golden_fixtures_rejects_schema_drift(tmp_path: Path) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "demo-skill",
                "description": "Demo skill",
                "complexity": "complex",
            }
        ],
    )
    write_golden_fixture(
        tmp_path / "skills/demo-skill/tests/cases/demo-case/golden-fixture.json",
        {
            "skill": "other-skill",
            "case_slug": "other-case",
            "contract_type": "demo",
            "evidence_grade": "L4-authorized-live",
            "evidence_boundary": "production proof claimed",
            "forbidden_claims": ["Production execution happened."],
            "unexpected_field": "drift",
        },
    )

    report = validate_golden_fixtures.build_report(tmp_path)
    codes = {issue["code"] for issue in report["issues"]}

    assert report["valid_fixture_count"] == 0
    assert report["strict_gate_status"] == "fail"
    assert {"GF005", "GF006", "GF007", "GF008", "GF009", "GF016", "GF017"}.issubset(
        codes
    )


def test_validate_golden_fixtures_markdown_report_has_frontmatter() -> None:
    report = {
        "total_skills": 0,
        "case_dir_count": 0,
        "golden_fixture_count": 0,
        "valid_fixture_count": 0,
        "missing_golden_fixture_count": 0,
        "schema_issue_count": 0,
        "strict_gate_status": "pass",
        "expected_evidence_grade": "L2-fixture-or-dry-run",
        "evidence_grade_counts": {},
        "schema_version_counts": {},
        "issues": [],
        "fixtures": [],
    }

    markdown = validate_golden_fixtures.render_markdown(report, include_frontmatter=True)

    assert markdown.startswith("---\ntitle: Golden Fixture Schema 门禁报告")
    assert "Strict gate status: pass" in markdown
    assert "证据等级：`L2-fixture-or-dry-run`" in markdown


def test_plan_production_readonly_evidence_classifies_all_categories(
    tmp_path: Path,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "知识工程",
                "tech_type": "Knowledge",
                "name": "kee-semantic-bucketer",
                "description": "Bucket local knowledge tags",
                "complexity": "complex",
            },
            {
                "business_domain": "营销",
                "tech_type": "Marketing",
                "name": "mkt-email-sequence",
                "description": "Prepare email sequence",
                "complexity": "standard",
            },
            {
                "business_domain": "品牌",
                "tech_type": "Design",
                "name": "cbec-logo-designer",
                "description": "Generate logo directions",
                "complexity": "standard",
            },
        ],
    )
    write_golden_fixture(
        tmp_path / "skills/kee-semantic-bucketer/tests/cases/demo-case/golden-fixture.json",
        {
            "skill": "kee-semantic-bucketer",
            "case_slug": "demo-case",
            "evidence_boundary": "fixture-only local knowledge contract; no production write",
        },
    )
    write_golden_fixture(
        tmp_path / "skills/mkt-email-sequence/tests/cases/demo-case/golden-fixture.json",
        {
            "skill": "mkt-email-sequence",
            "case_slug": "demo-case",
            "forbidden_claims": [
                "Do not claim emails were sent.",
                "Do not claim customer approval.",
                "Do not claim live side effects.",
            ],
            "evidence_boundary": "fixture-only email contract; no external send",
        },
    )
    write_golden_fixture(
        tmp_path / "skills/cbec-logo-designer/tests/cases/demo-case/golden-fixture.json",
        {
            "skill": "cbec-logo-designer",
            "case_slug": "demo-case",
            "evidence_boundary": "fixture-only creative contract; no brand approval",
        },
    )

    plan = plan_readonly_evidence.build_plan(tmp_path)
    categories = {entry["skill"]: entry["category"] for entry in plan["entries"]}

    assert plan["total_skills"] == 3
    assert plan["classified_skill_count"] == 3
    assert plan["category_counts"] == {
        "l3_candidate_readonly": 1,
        "l2_fixture_only": 1,
        "l4_requires_authorization": 1,
    }
    assert categories["kee-semantic-bucketer"] == "l3_candidate_readonly"
    assert categories["mkt-email-sequence"] == "l4_requires_authorization"
    assert categories["cbec-logo-designer"] == "l2_fixture_only"
    assert plan["blocking_issue_count"] == 0
    assert plan["strict_gate_status"] == "pass"


def test_plan_production_readonly_evidence_is_plan_only(tmp_path: Path) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "lute-skills-eval",
                "description": "Evaluate local skill assets",
                "complexity": "complex",
            }
        ],
    )
    write_golden_fixture(
        tmp_path / "skills/lute-skills-eval/tests/cases/demo-case/golden-fixture.json",
        {
            "skill": "lute-skills-eval",
            "case_slug": "demo-case",
            "evidence_boundary": "fixture-only eval contract; no production write",
        },
    )

    plan = plan_readonly_evidence.build_plan(tmp_path)

    assert plan["evidence_grade"] == "L2-fixture-or-dry-run"
    assert plan["mutation_mode"] == "plan-only"
    assert plan["network_access_required"] is False
    assert plan["external_system_read_performed"] is False
    assert plan["live_side_effect_performed"] is False
    assert plan["entries"][0]["proposed_max_grade_without_authorization"] == (
        "L3-production-read-only"
    )


def test_plan_production_readonly_evidence_uses_token_marker_matching(
    tmp_path: Path,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "demo-analyzer",
                "description": "Analyze compatibility and business ability evidence",
                "complexity": "complex",
            }
        ],
    )
    write_golden_fixture(
        tmp_path / "skills/demo-analyzer/tests/cases/demo-case/golden-fixture.json",
        {
            "skill": "demo-analyzer",
            "case_slug": "demo-case",
            "evidence_boundary": "fixture-only analyzer contract; no production write",
        },
    )

    plan = plan_readonly_evidence.build_plan(tmp_path)

    assert "user_provided_bi_snapshot" not in plan["entries"][0]["readonly_sources"]


def test_plan_production_readonly_evidence_blocks_missing_fixture_context(
    tmp_path: Path,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "数据分析",
                "tech_type": "Audit",
                "name": "demo-analyzer",
                "description": "Analyze local exports",
                "complexity": "complex",
            }
        ],
    )
    (tmp_path / "skills/demo-analyzer").mkdir(parents=True)

    plan = plan_readonly_evidence.build_plan(tmp_path)
    codes = {issue["code"] for issue in plan["issues"]}

    assert plan["blocking_issue_count"] == 1
    assert plan["strict_gate_status"] == "fail"
    assert "PRO002" in codes


def test_plan_production_readonly_evidence_markdown_report_has_frontmatter() -> None:
    plan = {
        "evidence_grade": "L2-fixture-or-dry-run",
        "mutation_mode": "plan-only",
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "total_skills": 0,
        "classified_skill_count": 0,
        "category_counts": {
            "l3_candidate_readonly": 0,
            "l2_fixture_only": 0,
            "l4_requires_authorization": 0,
        },
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "issues": [],
        "entries": [],
    }

    markdown = plan_readonly_evidence.render_markdown(plan, include_frontmatter=True)

    assert markdown.startswith("---\ntitle: 生产只读证据采集预案")
    assert "Mutation mode: `plan-only`" in markdown
    assert "不连接外部系统" in markdown


def test_plan_l3_readonly_collection_selects_local_low_risk_batch(
    tmp_path: Path,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "知识工程",
                "tech_type": "Knowledge",
                "name": "kee-semantic-bucketer",
                "description": "Bucket local skill governance tags",
                "complexity": "complex",
            },
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "lute-skills-eval",
                "description": "Evaluate local skill assets",
                "complexity": "complex",
            },
            {
                "business_domain": "品牌",
                "tech_type": "Research",
                "name": "bm-brand-voice-extractor",
                "description": "Analyze local brand examples",
                "complexity": "standard",
            },
        ],
    )
    for skill_name in [
        "kee-semantic-bucketer",
        "lute-skills-eval",
        "bm-brand-voice-extractor",
    ]:
        write_readonly_collection_case(tmp_path, skill_name)

    plan = plan_l3_readonly_collection.build_plan(tmp_path)
    selected = [entry["skill"] for entry in plan["entries"]]

    assert selected == ["kee-semantic-bucketer", "lute-skills-eval"]
    assert plan["source_candidate_count"] == 3
    assert plan["local_low_risk_candidate_count"] == 2
    assert plan["eligible_candidate_count"] == 2
    assert plan["excluded_prefix_candidate_count"] == 0
    assert plan["batch_id"] == "local-assets-batch1"
    assert plan["selected_skill_count"] == 2
    assert plan["collection_mode"] == "plan-only"
    assert plan["network_access_required"] is False
    assert plan["external_system_read_performed"] is False
    assert plan["live_side_effect_performed"] is False
    assert plan["strict_gate_status"] == "pass"


def test_plan_l3_readonly_collection_batch2_selects_non_prefix_local_only_batch(
    tmp_path: Path,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "知识工程",
                "tech_type": "Knowledge",
                "name": "kee-semantic-bucketer",
                "description": "Bucket local skill governance tags",
                "complexity": "complex",
            },
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "lute-skills-eval",
                "description": "Evaluate local skill assets",
                "complexity": "complex",
            },
            {
                "business_domain": "品牌",
                "tech_type": "Research",
                "name": "bm-brand-voice-extractor",
                "description": "Analyze local brand materials",
                "complexity": "standard",
            },
            {
                "business_domain": "跨境电商",
                "tech_type": "MarketReport",
                "name": "cbec-category-sourcing-report",
                "description": "Generate local category sourcing report",
                "complexity": "minimal",
            },
            {
                "business_domain": "SEO",
                "tech_type": "Audit",
                "name": "seo-technical-audit",
                "description": "Analyze SEO platform crawl exports",
                "complexity": "complex",
            },
        ],
    )
    for skill_name in [
        "kee-semantic-bucketer",
        "lute-skills-eval",
        "bm-brand-voice-extractor",
        "cbec-category-sourcing-report",
        "seo-technical-audit",
    ]:
        write_readonly_collection_case(tmp_path, skill_name)

    plan = plan_l3_readonly_collection.build_plan(
        tmp_path,
        batch_id="local-assets-batch2",
    )
    selected = [entry["skill"] for entry in plan["entries"]]
    exclusions = {
        item["skill"]: item["reason"] for item in plan["excluded_l3_candidates"]
    }

    assert selected == ["bm-brand-voice-extractor", "cbec-category-sourcing-report"]
    assert plan["batch_id"] == "local-assets-batch2"
    assert plan["source_candidate_count"] == 5
    assert plan["eligible_candidate_count"] == 2
    assert plan["local_low_risk_candidate_count"] == 2
    assert plan["excluded_prefix_candidate_count"] == 2
    assert plan["excluded_user_provided_candidate_count"] == 1
    assert plan["batch_underfill_allowed"] is True
    assert plan["selected_skill_count"] == 2
    assert plan["strict_gate_status"] == "pass"
    assert exclusions["kee-semantic-bucketer"] == "excluded_batch1_prefix"
    assert exclusions["lute-skills-eval"] == "excluded_batch1_prefix"
    assert exclusions["seo-technical-audit"] == "excluded_user_provided_source"


def test_plan_l3_readonly_collection_requires_local_evidence_paths(
    tmp_path: Path,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "知识工程",
                "tech_type": "Knowledge",
                "name": "kee-semantic-bucketer",
                "description": "Bucket local skill governance tags",
                "complexity": "complex",
            }
        ],
    )
    write_golden_fixture(
        tmp_path / "skills/kee-semantic-bucketer/tests/cases/demo-case/golden-fixture.json",
        {
            "skill": "kee-semantic-bucketer",
            "case_slug": "demo-case",
            "evidence_boundary": "fixture-only local governance contract; no production write",
        },
    )

    plan = plan_l3_readonly_collection.build_plan(tmp_path)
    codes = {issue["code"] for issue in plan["issues"]}

    assert plan["blocking_issue_count"] > 0
    assert plan["strict_gate_status"] == "fail"
    assert "L3RO003" in codes


def test_plan_l3_readonly_collection_markdown_report_has_frontmatter() -> None:
    plan = {
        "batch_id": "local-assets-batch1",
        "current_evidence_grade": "L2-fixture-or-dry-run",
        "source_candidate_count": 0,
        "eligible_candidate_count": 0,
        "excluded_user_provided_candidate_count": 0,
        "excluded_prefix_candidate_count": 0,
        "selected_skill_count": 0,
        "collection_mode": "plan-only",
        "batch_underfill_allowed": True,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "selection_policy": "local-only",
        "issues": [],
        "entries": [],
    }

    markdown = plan_l3_readonly_collection.render_markdown(
        plan,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: L3 只读证据采集清单 Batch 1")
    assert "Collection mode: `plan-only`" in markdown
    assert "不得将对象声明为 L3" in markdown


def test_plan_l3_readonly_collection_batch2_markdown_report_has_frontmatter() -> None:
    plan = {
        "batch_id": "local-assets-batch2",
        "current_evidence_grade": "L2-fixture-or-dry-run",
        "source_candidate_count": 0,
        "eligible_candidate_count": 0,
        "excluded_user_provided_candidate_count": 0,
        "excluded_prefix_candidate_count": 0,
        "selected_skill_count": 0,
        "collection_mode": "plan-only",
        "batch_underfill_allowed": True,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "selection_policy": "local-only non-prefix",
        "issues": [],
        "entries": [],
    }

    markdown = plan_l3_readonly_collection.render_markdown(
        plan,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: L3 只读证据采集清单 Batch 2")
    assert "topic: l3-readonly-evidence-collection-batch2" in markdown
    assert "--batch-id local-assets-batch2 --strict" in markdown
    assert "不得依赖用户提供的平台导出" in markdown


def test_collect_l3_readonly_evidence_package_records_artifact_manifests(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "知识工程",
                "tech_type": "Knowledge",
                "name": "kee-semantic-bucketer",
                "description": "Bucket local skill governance tags",
                "complexity": "complex",
            },
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "lute-skills-eval",
                "description": "Evaluate local skill assets",
                "complexity": "complex",
            },
        ],
    )
    (tmp_path / "layout/skills_master_index.yaml").write_text("{}\n", encoding="utf-8")
    for skill_name in ["kee-semantic-bucketer", "lute-skills-eval"]:
        write_readonly_collection_case(tmp_path, skill_name)

    monkeypatch.setattr(
        collect_l3_readonly_package,
        "repository_commit",
        lambda root: "abc123",
    )

    package = collect_l3_readonly_package.build_package(tmp_path)
    artifacts = [
        artifact
        for skill_package in package["skill_packages"]
        for artifact in skill_package["artifacts"]
    ]

    assert package["batch_id"] == "local-assets-batch1"
    assert package["evidence_grade"] == "L3-production-read-only"
    assert package["evidence_grade_scope"] == "repository-local artifacts only"
    assert package["selected_skill_count"] == 2
    assert package["required_artifact_count"] == 8
    assert package["artifact_count"] >= 8
    assert package["network_access_required"] is False
    assert package["external_system_read_performed"] is False
    assert package["live_side_effect_performed"] is False
    assert package["package_content_policy"].startswith("manifest-only")
    assert package["strict_gate_status"] == "pass"
    assert all(artifact["repository_commit"] == "abc123" for artifact in artifacts)
    assert all(len(artifact["sha256"]) == 64 for artifact in artifacts)
    assert all(artifact["side_effect_confirmed_false"] is True for artifact in artifacts)
    assert all("content" not in artifact for artifact in artifacts)


def test_collect_l3_readonly_evidence_package_batch2_records_non_prefix_manifests(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "知识工程",
                "tech_type": "Knowledge",
                "name": "kee-semantic-bucketer",
                "description": "Bucket local skill governance tags",
                "complexity": "complex",
            },
            {
                "business_domain": "品牌",
                "tech_type": "Research",
                "name": "bm-brand-voice-extractor",
                "description": "Analyze local brand materials",
                "complexity": "standard",
            },
            {
                "business_domain": "跨境电商",
                "tech_type": "MarketReport",
                "name": "cbec-category-sourcing-report",
                "description": "Generate local category sourcing report",
                "complexity": "minimal",
            },
            {
                "business_domain": "SEO",
                "tech_type": "Audit",
                "name": "seo-technical-audit",
                "description": "Analyze SEO platform crawl exports",
                "complexity": "complex",
            },
        ],
    )
    (tmp_path / "layout/skills_master_index.yaml").write_text("{}\n", encoding="utf-8")
    for skill_name in [
        "kee-semantic-bucketer",
        "bm-brand-voice-extractor",
        "cbec-category-sourcing-report",
        "seo-technical-audit",
    ]:
        write_readonly_collection_case(tmp_path, skill_name)

    monkeypatch.setattr(
        collect_l3_readonly_package,
        "repository_commit",
        lambda root: "abc123",
    )

    package = collect_l3_readonly_package.build_package(
        tmp_path,
        batch_id="local-assets-batch2",
    )
    selected = [skill_package["skill"] for skill_package in package["skill_packages"]]
    artifacts = [
        artifact
        for skill_package in package["skill_packages"]
        for artifact in skill_package["artifacts"]
    ]

    assert package["batch_id"] == "local-assets-batch2"
    assert selected == ["bm-brand-voice-extractor", "cbec-category-sourcing-report"]
    assert package["selected_skill_count"] == 2
    assert package["required_artifact_count"] == 8
    assert package["artifact_count"] >= 8
    assert package["strict_gate_status"] == "pass"
    assert {artifact["skill"] for artifact in artifacts} == set(selected)
    assert all(artifact["repository_commit"] == "abc123" for artifact in artifacts)
    assert all(artifact["side_effect_confirmed_false"] is True for artifact in artifacts)
    assert all("content" not in artifact for artifact in artifacts)


def test_collect_l3_readonly_evidence_package_blocks_failed_source_plan(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "知识工程",
                "tech_type": "Knowledge",
                "name": "kee-semantic-bucketer",
                "description": "Bucket local skill governance tags",
                "complexity": "complex",
            }
        ],
    )
    write_readonly_collection_case(tmp_path, "kee-semantic-bucketer")
    (tmp_path / "skills/kee-semantic-bucketer/tests/cases/demo-case/validation.json").unlink()
    monkeypatch.setattr(
        collect_l3_readonly_package,
        "repository_commit",
        lambda root: "abc123",
    )

    package = collect_l3_readonly_package.build_package(tmp_path)
    codes = {issue["code"] for issue in package["issues"]}

    assert package["blocking_issue_count"] == 1
    assert package["strict_gate_status"] == "fail"
    assert "L3PKG001" in codes


def test_collect_l3_readonly_evidence_package_markdown_has_frontmatter() -> None:
    package = {
        "evidence_grade": "L3-production-read-only",
        "evidence_grade_scope": "repository-local artifacts only",
        "repository_commit": "abc123",
        "selected_skill_count": 0,
        "artifact_count": 0,
        "required_artifact_count": 0,
        "optional_artifact_count": 0,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "package_content_policy": "manifest-only; source file contents are not embedded",
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "issues": [],
        "skill_packages": [],
    }

    markdown = collect_l3_readonly_package.render_markdown(
        package,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: L3 本地只读证据包 Batch 1")
    assert "证据等级：`L3-production-read-only`" in markdown
    assert "source file contents are not embedded" in markdown


def test_collect_l3_readonly_evidence_package_batch2_markdown_has_frontmatter() -> None:
    package = {
        "batch_id": "local-assets-batch2",
        "evidence_grade": "L3-production-read-only",
        "evidence_grade_scope": "repository-local artifacts only",
        "repository_commit": "abc123",
        "selected_skill_count": 0,
        "artifact_count": 0,
        "required_artifact_count": 0,
        "optional_artifact_count": 0,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "package_content_policy": "manifest-only; source file contents are not embedded",
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "issues": [],
        "skill_packages": [],
    }

    markdown = collect_l3_readonly_package.render_markdown(
        package,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: L3 本地只读证据包 Batch 2")
    assert "topic: l3-readonly-evidence-package-batch2" in markdown
    assert "validate_l3_readonly_evidence_package.py" in markdown
    assert "workflow-l3-readonly-evidence-package-batch2-data-stable.json" in markdown
    assert "--batch-id local-assets-batch2 --strict" in markdown
    assert "不读取用户提供的平台导出" in markdown


def test_validate_l3_readonly_evidence_package_verifies_manifest_and_checksums(
    tmp_path: Path,
    monkeypatch,
) -> None:
    package, package_json_path, package_md_path = write_sample_l3_readonly_package(
        tmp_path,
        monkeypatch,
    )

    report = validate_l3_readonly_package.build_report(
        tmp_path,
        package_path=package_json_path,
        package_markdown_path=package_md_path,
    )

    assert report["validated_package_schema_version"] == package["schema_version"]
    assert report["validated_package_commit"] == "abc123"
    assert report["evidence_grade"] == "L3-production-read-only"
    assert report["evidence_grade_scope"] == "repository-local artifacts only"
    assert report["selected_skill_count"] == 2
    assert report["artifact_count"] == package["artifact_count"]
    assert report["checked_artifact_count"] == package["artifact_count"]
    assert report["markdown_frontmatter_validated"] is True
    assert report["network_access_required"] is False
    assert report["external_system_read_performed"] is False
    assert report["live_side_effect_performed"] is False
    assert report["schema_issue_count"] == 0
    assert report["strict_gate_status"] == "pass"


def test_validate_l3_readonly_evidence_package_flags_checksum_drift(
    tmp_path: Path,
    monkeypatch,
) -> None:
    _, package_json_path, package_md_path = write_sample_l3_readonly_package(
        tmp_path,
        monkeypatch,
    )
    skill_path = tmp_path / "skills/kee-semantic-bucketer/SKILL.md"
    skill_path.write_text(
        skill_path.read_text(encoding="utf-8") + "\n# checksum drift\n",
        encoding="utf-8",
    )

    report = validate_l3_readonly_package.build_report(
        tmp_path,
        package_path=package_json_path,
        package_markdown_path=package_md_path,
    )
    codes = {issue["code"] for issue in report["issues"]}

    assert report["strict_gate_status"] == "fail"
    assert report["checksum_issue_count"] > 0
    assert "L3PKGV030" in codes


def test_validate_l3_readonly_evidence_package_rejects_content_and_side_effects(
    tmp_path: Path,
    monkeypatch,
) -> None:
    package, package_json_path, package_md_path = write_sample_l3_readonly_package(
        tmp_path,
        monkeypatch,
    )
    package["live_side_effect_performed"] = True
    first_artifact = package["skill_packages"][0]["artifacts"][0]
    first_artifact["side_effect_confirmed_false"] = False
    first_artifact["content"] = "embedded source content"
    package_json_path.write_text(
        json.dumps(package, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    report = validate_l3_readonly_package.build_report(
        tmp_path,
        package_path=package_json_path,
        package_markdown_path=package_md_path,
    )
    codes = {issue["code"] for issue in report["issues"]}

    assert report["strict_gate_status"] == "fail"
    assert report["side_effect_issue_count"] >= 2
    assert report["content_policy_issue_count"] > 0
    assert {"L3PKGV006", "L3PKGV023", "L3PKGV025"}.issubset(codes)


def test_validate_l3_readonly_evidence_package_markdown_has_frontmatter() -> None:
    report = {
        "validation_scope": "repository-local manifest/schema/checksum/frontmatter gate",
        "evidence_grade": "L3-production-read-only",
        "evidence_grade_scope": "repository-local artifacts only",
        "validated_package_path": "docs/workflows/package.json",
        "validated_package_markdown_path": "docs/workflows/package.md",
        "validated_package_schema_version": "2026-06-13.readonly-evidence-package.v1",
        "validated_package_commit": "abc123",
        "selected_skill_count": 0,
        "artifact_count": 0,
        "checked_artifact_count": 0,
        "required_artifact_count": 0,
        "optional_artifact_count": 0,
        "markdown_frontmatter_validated": True,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "schema_issue_count": 0,
        "checksum_issue_count": 0,
        "missing_artifact_count": 0,
        "side_effect_issue_count": 0,
        "content_policy_issue_count": 0,
        "strict_gate_status": "pass",
        "issues": [],
    }

    markdown = validate_l3_readonly_package.render_markdown(
        report,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: L3 本地只读证据包校验报告")
    assert "Checked artifacts: 0" in markdown
    assert "不授权任何外部读取或 live action" in markdown


def test_build_l3_readonly_evidence_registry_tracks_packages_and_validator_commands(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_readonly_registry_assets(tmp_path, monkeypatch)

    registry = build_l3_readonly_registry.build_registry(tmp_path)
    packages = {entry["batch_id"]: entry for entry in registry["packages"]}

    assert registry["package_count"] == 2
    assert registry["batch_ids"] == ["local-assets-batch1", "local-assets-batch2"]
    assert registry["total_selected_skill_count"] == 4
    assert registry["total_artifact_count"] >= 16
    assert registry["total_checked_artifact_count"] == registry["total_artifact_count"]
    assert registry["package_validation_issue_count"] == 0
    assert registry["blocking_issue_count"] == 0
    assert registry["strict_gate_status"] == "pass"
    assert packages["local-assets-batch1"]["validation_strict_gate_status"] == "pass"
    assert packages["local-assets-batch2"]["validation_strict_gate_status"] == "pass"
    assert "validate_l3_readonly_evidence_package.py" in packages["local-assets-batch2"][
        "validator_command"
    ]
    assert packages["local-assets-batch2"]["package_json_sha256"]
    assert packages["local-assets-batch2"]["package_markdown_sha256"]


def test_build_l3_readonly_evidence_registry_fails_closed_on_package_drift(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_readonly_registry_assets(tmp_path, monkeypatch)
    package_path = (
        tmp_path
        / "docs/workflows/workflow-l3-readonly-evidence-package-batch2-data-stable.json"
    )
    package = json.loads(package_path.read_text(encoding="utf-8"))
    package["skill_packages"][0]["artifacts"][0]["sha256"] = "0" * 64
    package_path.write_text(
        json.dumps(package, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    registry = build_l3_readonly_registry.build_registry(tmp_path)
    codes = {issue["code"] for issue in registry["issues"]}

    assert registry["strict_gate_status"] == "fail"
    assert registry["package_validation_issue_count"] > 0
    assert registry["blocking_issue_count"] > 0
    assert "L3REG002" in codes


def test_build_l3_readonly_evidence_registry_markdown_has_frontmatter() -> None:
    registry = {
        "registry_scope": "repository-local evidence package registry",
        "evidence_grade": "L3-production-read-only",
        "evidence_grade_scope": "repository-local artifacts only",
        "evidence_boundary": "repository-local artifacts only",
        "package_count": 0,
        "batch_ids": [],
        "total_selected_skill_count": 0,
        "total_artifact_count": 0,
        "total_checked_artifact_count": 0,
        "total_required_artifact_count": 0,
        "total_optional_artifact_count": 0,
        "package_validation_issue_count": 0,
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "registry_content_policy": "registry-only; source file contents are not embedded",
        "issues": [],
        "packages": [],
    }

    markdown = build_l3_readonly_registry.render_markdown(
        registry,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: L3 本地只读证据包 Registry")
    assert "Registry scope: `repository-local evidence package registry`" in markdown
    assert "不授权任何外部读取或 live action" in markdown


def test_plan_l3_batch3_strategy_requires_user_provided_redacted_exports(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_strategy_assets(tmp_path, monkeypatch)

    strategy = plan_l3_batch3_strategy.build_strategy(
        tmp_path,
        recommended_batch_size=2,
    )
    candidate_skills = {entry["skill"] for entry in strategy["candidate_pool"]}
    recommended_skills = {
        entry["skill"] for entry in strategy["recommended_batch3_candidates"]
    }

    assert strategy["strategy_mode"] == "candidate-pool-only"
    assert strategy["current_evidence_grade"] == "L2-fixture-or-dry-run"
    assert strategy["target_evidence_grade_after_redacted_export"] == (
        "L3-production-read-only"
    )
    assert strategy["registry_package_count"] == 2
    assert strategy["covered_skill_count"] == 4
    assert strategy["remaining_l3_candidate_count"] == 3
    assert strategy["pure_repository_local_remaining_count"] == 0
    assert strategy["user_provided_candidate_count"] == 3
    assert strategy["recommended_candidate_count"] == 2
    assert strategy["network_access_required"] is False
    assert strategy["external_system_read_performed"] is False
    assert strategy["live_side_effect_performed"] is False
    assert strategy["strict_gate_status"] == "pass"
    assert "cbec-customer-voice-analyzer" in candidate_skills
    assert "gtm-icp-research" in candidate_skills
    assert "seo-technical-audit" in candidate_skills
    assert recommended_skills.issubset(candidate_skills)
    assert all(
        entry["candidate_status"] == "requires_user_provided_redacted_export"
        for entry in strategy["candidate_pool"]
    )
    assert strategy["source_type_counts"]["user_provided_review_export"] == 1
    assert "side_effect_confirmed_false" in strategy["required_export_manifest_fields"]


def test_plan_l3_batch3_strategy_fails_closed_without_registry(
    tmp_path: Path,
) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "跨境电商",
                "tech_type": "VOC",
                "name": "cbec-customer-voice-analyzer",
                "description": "Analyze ecommerce platform export and review export",
                "complexity": "standard",
            },
        ],
    )
    write_readonly_collection_case(tmp_path, "cbec-customer-voice-analyzer")

    strategy = plan_l3_batch3_strategy.build_strategy(tmp_path)
    codes = {issue["code"] for issue in strategy["issues"]}

    assert strategy["registry_package_count"] == 0
    assert strategy["strict_gate_status"] == "fail"
    assert strategy["blocking_issue_count"] >= 2
    assert {"B3STRAT002", "B3STRAT003"}.issubset(codes)


def test_plan_l3_batch3_strategy_markdown_has_frontmatter() -> None:
    strategy = {
        "strategy_id": "user-provided-readonly-batch3",
        "strategy_mode": "candidate-pool-only",
        "current_evidence_grade": "L2-fixture-or-dry-run",
        "registry_package_count": 0,
        "covered_skill_count": 0,
        "source_l3_candidate_count": 0,
        "remaining_l3_candidate_count": 0,
        "pure_repository_local_remaining_count": 0,
        "user_provided_candidate_count": 0,
        "recommended_candidate_count": 0,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "recommended_batch3_candidates": [],
        "source_type_counts": {},
        "live_action_counts": {},
        "allowed_user_provided_sources": [
            "user_provided_platform_export_snapshot",
        ],
        "required_export_manifest_fields": [
            "side_effect_confirmed_false",
        ],
        "issues": [],
    }

    markdown = plan_l3_batch3_strategy.render_markdown(
        strategy,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: L3 Batch 3 用户提供只读导出候选池策略")
    assert "Strategy mode: `candidate-pool-only`" in markdown
    assert "用户提供脱敏只读导出" in markdown
    assert "不授权任何 live action" in markdown


def test_validate_l3_batch3_user_export_manifest_accepts_template_mode(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_strategy_assets(tmp_path, monkeypatch)
    template = validate_l3_batch3_user_export_manifest.build_template(
        skill="cbec-customer-voice-analyzer",
        source_type="user_provided_platform_export_snapshot",
    )
    manifest_path = (
        tmp_path
        / "docs/workflows/workflow-l3-batch3-user-export-manifest-template-data-stable.json"
    )
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(
        json.dumps(template, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    report = validate_l3_batch3_user_export_manifest.build_report(
        tmp_path,
        manifest_path=manifest_path,
        allow_template=True,
    )

    assert report["strict_gate_status"] == "pass"
    assert report["validation_mode"] == "template-only"
    assert report["manifest_template_mode"] is True
    assert report["candidate_pool_match"] is True
    assert report["source_type_allowed_for_skill"] is True
    assert report["source_file_content_read"] is False
    assert report["network_access_required"] is False
    assert report["external_system_read_performed"] is False
    assert report["live_side_effect_performed"] is False
    assert report["blocking_issue_count"] == 0


def test_validate_l3_batch3_user_export_manifest_rejects_template_as_real_manifest(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_strategy_assets(tmp_path, monkeypatch)
    template = validate_l3_batch3_user_export_manifest.build_template(
        skill="cbec-customer-voice-analyzer",
        source_type="user_provided_platform_export_snapshot",
    )
    manifest_path = tmp_path / "docs/workflows/template.json"
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(
        json.dumps(template, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    report = validate_l3_batch3_user_export_manifest.build_report(
        tmp_path,
        manifest_path=manifest_path,
    )
    codes = {issue["code"] for issue in report["issues"]}

    assert report["strict_gate_status"] == "fail"
    assert report["template_placeholder_issue_count"] > 0
    assert "B3MAN008" in codes


def test_validate_l3_batch3_user_export_manifest_rejects_content_and_unknown_skill(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_strategy_assets(tmp_path, monkeypatch)
    manifest = validate_l3_batch3_user_export_manifest.build_template(
        skill="not-a-batch3-skill",
        source_type="user_provided_platform_export_snapshot",
    )
    manifest.update(
        {
            "template_manifest": False,
            "source_system": "platform-export",
            "source_file_path": "tmp/outputs/redacted-platform-export.csv",
            "redaction_summary": "Removed direct identifiers and credentials.",
            "row_count_or_record_count": 25,
            "sha256": "a" * 64,
            "source_file_content_embedded": True,
            "records": [{"email": "person@example.com"}],
        }
    )
    manifest_path = tmp_path / "docs/workflows/bad-manifest.json"
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    report = validate_l3_batch3_user_export_manifest.build_report(
        tmp_path,
        manifest_path=manifest_path,
    )
    codes = {issue["code"] for issue in report["issues"]}

    assert report["strict_gate_status"] == "fail"
    assert report["forbidden_content_issue_count"] > 0
    assert report["safety_flag_issue_count"] > 0
    assert report["strategy_issue_count"] > 0
    assert {"B3MAN006", "B3MAN010", "B3MAN013"}.issubset(codes)


def test_validate_l3_batch3_user_export_manifest_accepts_minimal_real_sample(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_strategy_assets(tmp_path, monkeypatch)
    manifest = validate_l3_batch3_user_export_manifest.build_sample_manifest(
        skill="cbec-customer-voice-analyzer",
        source_type="user_provided_platform_export_snapshot",
    )
    manifest_path = tmp_path / "docs/workflows/sample-valid-manifest.json"
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    report = validate_l3_batch3_user_export_manifest.build_report(
        tmp_path,
        manifest_path=manifest_path,
    )

    assert report["strict_gate_status"] == "pass"
    assert report["validation_mode"] == "real-manifest"
    assert report["manifest_template_mode"] is False
    assert report["candidate_pool_match"] is True
    assert report["source_type_allowed_for_skill"] is True
    assert report["source_file_content_read"] is False
    assert report["template_placeholder_issue_count"] == 0
    assert report["blocking_issue_count"] == 0


def test_validate_l3_batch3_user_export_manifest_rejects_wrong_source_type(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_strategy_assets(tmp_path, monkeypatch)
    manifest = validate_l3_batch3_user_export_manifest.build_sample_manifest(
        skill="cbec-customer-voice-analyzer",
        source_type="user_provided_search_console_export",
    )
    manifest_path = tmp_path / "docs/workflows/wrong-source-type-manifest.json"
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    report = validate_l3_batch3_user_export_manifest.build_report(
        tmp_path,
        manifest_path=manifest_path,
    )
    codes = {issue["code"] for issue in report["issues"]}

    assert report["strict_gate_status"] == "fail"
    assert report["candidate_pool_match"] is True
    assert report["source_type_allowed_for_skill"] is False
    assert report["strategy_issue_count"] == 1
    assert "B3MAN011" in codes


def test_validate_l3_batch3_user_export_manifest_markdown_has_frontmatter() -> None:
    report = {
        "validation_scope": "user-provided redacted export manifest-only gate",
        "validated_manifest_path": "docs/workflows/manifest.json",
        "validation_mode": "template-only",
        "allow_template": True,
        "manifest_template_mode": True,
        "manifest_skill": "cbec-customer-voice-analyzer",
        "manifest_source_type": "user_provided_platform_export_snapshot",
        "candidate_pool_match": True,
        "source_type_allowed_for_skill": True,
        "evidence_grade": "L2-fixture-or-dry-run",
        "target_evidence_grade_after_validation": "L3-production-read-only",
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "source_file_content_read": False,
        "required_key_issue_count": 0,
        "schema_issue_count": 0,
        "template_placeholder_issue_count": 0,
        "strategy_issue_count": 0,
        "safety_flag_issue_count": 0,
        "forbidden_content_issue_count": 0,
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "issues": [],
    }

    markdown = validate_l3_batch3_user_export_manifest.render_markdown(
        report,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: L3 Batch 3 用户提供导出 Manifest 门禁报告")
    assert "Validation mode: `template-only`" in markdown
    assert "不读取导出文件正文" in markdown
    assert "真实脱敏导出文件仍需单独 evidence package" in markdown


def test_validate_l3_batch3_user_export_manifest_sample_markdown_has_frontmatter() -> None:
    sample = validate_l3_batch3_user_export_manifest.build_sample_manifest()

    markdown = validate_l3_batch3_user_export_manifest.render_sample_markdown(
        sample,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: L3 Batch 3 用户提供导出 Manifest 最小合规样例")
    assert "Template manifest: `False`" in markdown
    assert "不读取导出文件正文" in markdown
    assert "不得用于声明 `L3-production-read-only`" in markdown


def test_build_l3_batch3_manifest_preflight_sop_reports_intake_rules(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_manifest_preflight_assets(tmp_path, monkeypatch)

    sop = build_l3_batch3_manifest_preflight_sop.build_sop(tmp_path)

    assert sop["strict_gate_status"] == "pass"
    assert sop["evidence_grade"] == "L2-fixture-or-dry-run"
    assert sop["candidate_pool_count"] == 3
    assert sop["incoming_manifest_directory"] == "tmp/outputs/"
    assert sop["validated_report_directory"] == "docs/workflows/"
    assert sop["source_file_content_read"] is False
    assert sop["network_access_required"] is False
    assert sop["external_system_read_performed"] is False
    assert sop["live_side_effect_performed"] is False
    assert "template_manifest" in sop["required_manifest_fields"]
    assert "source_file_content_embedded" in sop["required_false_flags"]
    assert "side_effect_confirmed_false" in sop["required_true_flags"]
    assert "records" in sop["forbidden_content_keys"]
    assert sop["incoming_manifest_pattern"].startswith("tmp/outputs/")
    assert any(
        "validate_l3_batch3_user_export_manifest.py" in command
        for command in sop["audit_commands"]
    )


def test_build_l3_batch3_manifest_preflight_sop_fails_closed_on_missing_reference(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_manifest_preflight_assets(tmp_path, monkeypatch)
    (
        tmp_path
        / "docs/workflows/workflow-l3-batch3-user-export-manifest-template-data-stable.json"
    ).unlink()

    sop = build_l3_batch3_manifest_preflight_sop.build_sop(tmp_path)
    codes = {issue["code"] for issue in sop["issues"]}

    assert sop["strict_gate_status"] == "fail"
    assert sop["blocking_issue_count"] == 1
    assert "B3PRE002" in codes


def test_build_l3_batch3_manifest_preflight_sop_markdown_has_frontmatter() -> None:
    sop = {
        "sop_id": "l3-batch3-user-export-manifest-intake-preflight",
        "evidence_grade": "L2-fixture-or-dry-run",
        "candidate_pool_count": 0,
        "incoming_manifest_directory": "tmp/outputs/",
        "incoming_redacted_export_directory": "tmp/outputs/",
        "validated_report_directory": "docs/workflows/",
        "source_file_content_read": False,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "intake_checklist": [],
        "incoming_manifest_pattern": "tmp/outputs/tmp-user-provided-manifest-[skill].json",
        "incoming_redacted_export_pattern": "tmp/outputs/tmp-user-provided-redacted-export-[skill].csv",
        "validated_report_pattern": "docs/workflows/workflow-l3-batch3-user-export-manifest-[skill]-validator-stable.md",
        "required_manifest_fields": ["template_manifest"],
        "required_false_flags": ["source_file_content_embedded"],
        "required_true_flags": ["side_effect_confirmed_false"],
        "forbidden_content_keys": ["records"],
        "supported_claims": ["manifest intake preflight has a reproducible checklist"],
        "forbidden_claims": ["do not claim production read-only evidence has been collected"],
        "audit_commands": [
            "python3 layout/scripts/validate_l3_batch3_user_export_manifest.py --root . --manifest tmp/outputs/example.json --strict"
        ],
        "issues": [],
    }

    markdown = build_l3_batch3_manifest_preflight_sop.render_markdown(
        sop,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: L3 Batch 3 Manifest 接收前 Preflight SOP")
    assert "当前证据等级：`L2-fixture-or-dry-run`" in markdown
    assert "tmp/outputs/" in markdown
    assert "不接收真实导出文件" in markdown


def test_run_l3_batch3_manifest_intake_dry_run_allows_empty_queue(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_manifest_preflight_assets(tmp_path, monkeypatch)

    report = run_l3_batch3_manifest_intake_dry_run.build_report(tmp_path)

    assert report["strict_gate_status"] == "pass"
    assert report["intake_mode"] == "dry-run"
    assert report["manifest_count"] == 0
    assert report["empty_queue_allowed"] is True
    assert report["source_file_content_read"] is False
    assert report["file_move_performed"] is False
    assert report["archive_performed"] is False
    assert report["evidence_grade_promoted"] is False
    assert report["blocking_issue_count"] == 0


def test_run_l3_batch3_manifest_intake_dry_run_validates_matching_manifest(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_manifest_preflight_assets(tmp_path, monkeypatch)
    manifest = validate_l3_batch3_user_export_manifest.build_sample_manifest(
        skill="cbec-customer-voice-analyzer",
        source_type="user_provided_platform_export_snapshot",
    )
    manifest_path = (
        tmp_path
        / "tmp/outputs/tmp-user-provided-manifest-cbec-customer-voice-analyzer-user_provided_platform_export_snapshot-20260613-01.json"
    )
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    report = run_l3_batch3_manifest_intake_dry_run.build_report(tmp_path)
    manifest_report = report["manifest_reports"][0]

    assert report["strict_gate_status"] == "pass"
    assert report["manifest_count"] == 1
    assert report["valid_manifest_count"] == 1
    assert report["failed_manifest_count"] == 0
    assert manifest_report["manifest_skill"] == "cbec-customer-voice-analyzer"
    assert manifest_report["strict_gate_status"] == "pass"
    assert manifest_report["source_file_content_read"] is False


def test_run_l3_batch3_manifest_intake_dry_run_fails_invalid_manifest(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_manifest_preflight_assets(tmp_path, monkeypatch)
    manifest = validate_l3_batch3_user_export_manifest.build_sample_manifest(
        skill="cbec-customer-voice-analyzer",
        source_type="user_provided_search_console_export",
    )
    manifest_path = (
        tmp_path
        / "tmp/outputs/tmp-user-provided-manifest-cbec-customer-voice-analyzer-user_provided_search_console_export-20260613-01.json"
    )
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    report = run_l3_batch3_manifest_intake_dry_run.build_report(tmp_path)
    codes = {issue["code"] for issue in report["issues"]}

    assert report["strict_gate_status"] == "fail"
    assert report["manifest_count"] == 1
    assert report["valid_manifest_count"] == 0
    assert report["failed_manifest_count"] == 1
    assert report["manifest_validator_issue_count"] > 0
    assert "B3INTAKE003" in codes


def test_run_l3_batch3_manifest_intake_dry_run_markdown_has_frontmatter() -> None:
    report = {
        "intake_mode": "dry-run",
        "evidence_grade": "L2-fixture-or-dry-run",
        "manifest_glob": "tmp/outputs/tmp-user-provided-manifest-*.json",
        "empty_queue_allowed": True,
        "manifest_count": 0,
        "valid_manifest_count": 0,
        "failed_manifest_count": 0,
        "manifest_validator_issue_count": 0,
        "source_file_content_read": False,
        "file_move_performed": False,
        "archive_performed": False,
        "evidence_grade_promoted": False,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "preflight_sop_status": "pass",
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "audit_commands": [
            "python3 layout/scripts/run_l3_batch3_manifest_intake_dry_run.py --root . --strict"
        ],
        "issues": [],
        "manifest_reports": [],
    }

    markdown = run_l3_batch3_manifest_intake_dry_run.render_markdown(
        report,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: L3 Batch 3 Manifest Intake Dry-run 报告")
    assert "Intake mode: `dry-run`" in markdown
    assert "不移动文件" in markdown
    assert "不读取导出正文" in markdown


def test_plan_l3_batch3_manifest_evidence_package_allows_empty_queue(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_manifest_preflight_assets(tmp_path, monkeypatch)

    plan = plan_l3_batch3_manifest_evidence_package.build_plan(tmp_path)

    assert plan["strict_gate_status"] == "pass"
    assert plan["plan_mode"] == "plan-only"
    assert plan["intake_manifest_count"] == 0
    assert plan["package_candidate_count"] == 0
    assert plan["source_file_content_read"] is False
    assert plan["file_move_performed"] is False
    assert plan["archive_performed"] is False
    assert plan["package_generation_performed"] is False
    assert plan["evidence_grade_promoted"] is False


def test_plan_l3_batch3_manifest_evidence_package_plans_valid_manifest_candidate(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_manifest_preflight_assets(tmp_path, monkeypatch)
    manifest = validate_l3_batch3_user_export_manifest.build_sample_manifest(
        skill="cbec-customer-voice-analyzer",
        source_type="user_provided_platform_export_snapshot",
    )
    manifest_path = (
        tmp_path
        / "tmp/outputs/tmp-user-provided-manifest-cbec-customer-voice-analyzer-user_provided_platform_export_snapshot-20260613-01.json"
    )
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    plan = plan_l3_batch3_manifest_evidence_package.build_plan(tmp_path)
    candidate = plan["package_candidates"][0]

    assert plan["strict_gate_status"] == "pass"
    assert plan["intake_manifest_count"] == 1
    assert plan["valid_manifest_count"] == 1
    assert plan["package_candidate_count"] == 1
    assert candidate["skill"] == "cbec-customer-voice-analyzer"
    assert candidate["source_type"] == "user_provided_platform_export_snapshot"
    assert candidate["referenced_redacted_export_path"].startswith("tmp/outputs/")
    assert candidate["package_readiness"] == (
        "ready_for_package_collection_after_explicit_confirmation"
    )
    assert manifest_path.relative_to(tmp_path).as_posix() in candidate[
        "required_package_artifacts"
    ]
    assert plan["package_generation_performed"] is False
    assert plan["source_file_content_read"] is False


def test_plan_l3_batch3_manifest_evidence_package_blocks_invalid_manifest(
    tmp_path: Path,
    monkeypatch,
) -> None:
    write_sample_l3_batch3_manifest_preflight_assets(tmp_path, monkeypatch)
    manifest = validate_l3_batch3_user_export_manifest.build_sample_manifest(
        skill="cbec-customer-voice-analyzer",
        source_type="user_provided_search_console_export",
    )
    manifest_path = (
        tmp_path
        / "tmp/outputs/tmp-user-provided-manifest-cbec-customer-voice-analyzer-user_provided_search_console_export-20260613-01.json"
    )
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    plan = plan_l3_batch3_manifest_evidence_package.build_plan(tmp_path)
    codes = {issue["code"] for issue in plan["issues"]}

    assert plan["strict_gate_status"] == "fail"
    assert plan["failed_manifest_count"] == 1
    assert plan["package_candidate_count"] == 0
    assert {"B3PKGPLAN001", "B3PKGPLAN002"}.issubset(codes)


def test_plan_l3_batch3_manifest_evidence_package_markdown_has_frontmatter() -> None:
    plan = {
        "plan_id": "l3-batch3-manifest-backed-evidence-package-plan",
        "plan_mode": "plan-only",
        "current_evidence_grade": "L2-fixture-or-dry-run",
        "manifest_glob": "tmp/outputs/tmp-user-provided-manifest-*.json",
        "intake_dry_run_status": "pass",
        "intake_manifest_count": 0,
        "valid_manifest_count": 0,
        "failed_manifest_count": 0,
        "package_candidate_count": 0,
        "source_file_content_read": False,
        "source_file_content_embedded": False,
        "file_move_performed": False,
        "archive_performed": False,
        "package_generation_performed": False,
        "evidence_grade_promoted": False,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "package_candidates": [],
        "issues": [],
    }

    markdown = plan_l3_batch3_manifest_evidence_package.render_markdown(
        plan,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: L3 Batch 3 Manifest Evidence Package 预案")
    assert "Plan mode: `plan-only`" in markdown
    assert "不生成 evidence package" in markdown
    assert "不读取导出正文" in markdown


def test_collect_l3_batch3_manifest_evidence_package_fixture_pass(
    tmp_path: Path,
    monkeypatch,
) -> None:
    manifest_path, export_path = write_l3_batch3_collector_case(tmp_path, monkeypatch)

    package = collect_l3_batch3_manifest_evidence_package.build_package(
        tmp_path,
        manifest_path=manifest_path,
        fixture_mode=True,
    )

    assert package["strict_gate_status"] == "pass"
    assert package["collection_mode"] == "fixture-dry-run"
    assert package["evidence_grade"] == "L2-fixture-or-dry-run"
    assert package["manifest_validator_status"] == "pass"
    assert package["source_file_size_bytes_declared"] == export_path.stat().st_size
    assert package["source_file_size_bytes_observed"] == export_path.stat().st_size
    assert package["source_file_sha256_declared"] == package["source_file_sha256_observed"]
    assert package["source_file_bytes_read_for_checksum"] is True
    assert package["source_file_content_embedded"] is False
    assert package["file_move_performed"] is False
    assert package["archive_performed"] is False
    assert package["artifact_count"] == 2
    assert all(artifact["content_embedded"] is False for artifact in package["artifacts"])


def test_collect_l3_batch3_manifest_evidence_package_flags_checksum_mismatch(
    tmp_path: Path,
    monkeypatch,
) -> None:
    manifest_path, _ = write_l3_batch3_collector_case(
        tmp_path,
        monkeypatch,
        sha_override="a" * 64,
    )

    package = collect_l3_batch3_manifest_evidence_package.build_package(
        tmp_path,
        manifest_path=manifest_path,
        fixture_mode=True,
    )
    codes = {issue["code"] for issue in package["issues"]}

    assert package["strict_gate_status"] == "fail"
    assert "B3PKGCOL007" in codes


def test_collect_l3_batch3_manifest_evidence_package_flags_size_mismatch(
    tmp_path: Path,
    monkeypatch,
) -> None:
    manifest_path, _ = write_l3_batch3_collector_case(
        tmp_path,
        monkeypatch,
        size_override=1,
    )

    package = collect_l3_batch3_manifest_evidence_package.build_package(
        tmp_path,
        manifest_path=manifest_path,
        fixture_mode=True,
    )
    codes = {issue["code"] for issue in package["issues"]}

    assert package["strict_gate_status"] == "fail"
    assert "B3PKGCOL006" in codes


def test_collect_l3_batch3_manifest_evidence_package_flags_missing_export(
    tmp_path: Path,
    monkeypatch,
) -> None:
    manifest_path, _ = write_l3_batch3_collector_case(
        tmp_path,
        monkeypatch,
        source_exists=False,
    )

    package = collect_l3_batch3_manifest_evidence_package.build_package(
        tmp_path,
        manifest_path=manifest_path,
        fixture_mode=True,
    )
    codes = {issue["code"] for issue in package["issues"]}

    assert package["strict_gate_status"] == "fail"
    assert "B3PKGCOL004" in codes


def test_collect_l3_batch3_manifest_evidence_package_rejects_template_manifest(
    tmp_path: Path,
    monkeypatch,
) -> None:
    manifest_path, _ = write_l3_batch3_collector_case(
        tmp_path,
        monkeypatch,
        template_manifest=True,
    )

    package = collect_l3_batch3_manifest_evidence_package.build_package(
        tmp_path,
        manifest_path=manifest_path,
        fixture_mode=True,
    )
    codes = {issue["code"] for issue in package["issues"]}

    assert package["strict_gate_status"] == "fail"
    assert {"B3PKGCOL001", "B3PKGCOL003"}.issubset(codes)


def test_collect_l3_batch3_manifest_evidence_package_markdown_has_frontmatter() -> None:
    package = {
        "package_id": "l3-batch3-manifest-backed-evidence-package",
        "collection_mode": "fixture-dry-run",
        "fixture_mode": True,
        "manifest_path": "tests/fixtures/manifest.json",
        "manifest_validator_status": "pass",
        "skill": "cbec-customer-voice-analyzer",
        "source_type": "user_provided_platform_export_snapshot",
        "source_file_path": "tests/fixtures/export.csv",
        "source_file_size_bytes_declared": 10,
        "source_file_size_bytes_observed": 10,
        "source_file_sha256_declared": "a" * 64,
        "source_file_sha256_observed": "a" * 64,
        "evidence_grade": "L2-fixture-or-dry-run",
        "evidence_grade_scope": "fixture-local redacted export checksum only",
        "source_file_bytes_read_for_checksum": True,
        "source_file_content_embedded": False,
        "file_move_performed": False,
        "archive_performed": False,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "artifact_count": 0,
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "issues": [],
        "artifacts": [],
    }

    markdown = collect_l3_batch3_manifest_evidence_package.render_markdown(
        package,
        include_frontmatter=True,
    )

    assert markdown.startswith(
        "---\ntitle: L3 Batch 3 Manifest Evidence Package Collector 报告"
    )
    assert "Collection mode: `fixture-dry-run`" in markdown
    assert (
        "collect_l3_batch3_manifest_evidence_package.py --root . --manifest "
        "tests/fixtures/manifest.json --fixture-mode --strict"
    ) in markdown
    assert "不嵌入 source file 正文" in markdown
    assert "fixture 模式不得写成真实用户导出" in markdown


def test_collect_l3_batch3_manifest_evidence_package_real_markdown_command_omits_fixture_mode() -> None:
    package = {
        "package_id": "l3-batch3-manifest-backed-evidence-package",
        "collection_mode": "manifest-backed-local",
        "fixture_mode": False,
        "manifest_path": "tmp/outputs/manifest.json",
        "manifest_validator_status": "pass",
        "skill": "cbec-product-attribute-analyzer",
        "source_type": "user_provided_platform_export_snapshot",
        "source_file_path": "tmp/outputs/export.csv",
        "source_file_size_bytes_declared": 10,
        "source_file_size_bytes_observed": 10,
        "source_file_sha256_declared": "a" * 64,
        "source_file_sha256_observed": "a" * 64,
        "evidence_grade": "L3-production-read-only",
        "evidence_grade_scope": "repository-local user-provided redacted export artifact only",
        "source_file_bytes_read_for_checksum": True,
        "source_file_content_embedded": False,
        "file_move_performed": False,
        "archive_performed": False,
        "network_access_required": False,
        "external_system_read_performed": False,
        "live_side_effect_performed": False,
        "artifact_count": 0,
        "blocking_issue_count": 0,
        "strict_gate_status": "pass",
        "issues": [],
        "artifacts": [],
    }

    markdown = collect_l3_batch3_manifest_evidence_package.render_markdown(
        package,
        include_frontmatter=True,
    )

    assert "Collection mode: `manifest-backed-local`" in markdown
    assert (
        "collect_l3_batch3_manifest_evidence_package.py --root . --manifest "
        "tmp/outputs/manifest.json --strict"
    ) in markdown
    assert "--fixture-mode --strict" not in markdown
    assert "manifest-backed-local 模式只支持 repository-local artifact 证据" in markdown


def test_plan_legacy_momcozy_remediation_is_plan_only(tmp_path: Path) -> None:
    write_skill_catalog(
        tmp_path,
        [
            {
                "business_domain": "Skill管理",
                "tech_type": "Audit",
                "name": "demo-skill",
                "description": "Demo skill",
                "complexity": "complex",
            }
        ],
    )
    momcozy_dir = tmp_path / "skills/demo-skill/tests/momcozy"
    momcozy_dir.mkdir(parents=True)
    (momcozy_dir / "scenario-output.md").write_text(
        "# Legacy Momcozy output\n",
        encoding="utf-8",
    )
    (momcozy_dir / "README.md").write_text(
        "# Legacy Momcozy case\n",
        encoding="utf-8",
    )
    (momcozy_dir / "phase-a-validation.json").write_text(
        '{"result": "pass"}\n',
        encoding="utf-8",
    )

    plan = plan_legacy_momcozy.build_plan(tmp_path)

    assert plan["mutation_mode"] == "plan-only"
    assert plan["confirmation_required_before_mutation"] is True
    assert plan["total_legacy_skills"] == 1
    assert plan["markdown_file_count"] == 2
    assert plan["json_file_count"] == 1
    assert plan["frontmatter_addition_count"] == 2
    assert plan["archive_file_count"] == 3
    assert plan["path_b"]["status"] == "planned_not_executed"
    assert plan["path_c"]["status"] == "planned_not_executed"
    assert plan["path_b"]["entries"][0]["frontmatter"]["status"] == "deprecated"
    assert plan["machine_readable_plan_path"].endswith("-data-stable.json")
    assert plan["plan_integrity"]["status"] == "pass"
    assert plan["plan_integrity"]["frontmatter_path_count"] == 2
    assert plan["plan_integrity"]["unique_frontmatter_path_count"] == 2
    assert plan["plan_integrity"]["archive_target_path_count"] == 3
    assert plan["plan_integrity"]["unique_archive_target_path_count"] == 3


def test_plan_legacy_momcozy_remediation_markdown_report_has_frontmatter(
    tmp_path: Path,
) -> None:
    write_skill_catalog(tmp_path, [])

    plan = plan_legacy_momcozy.build_plan(tmp_path)
    markdown = plan_legacy_momcozy.render_markdown(plan, include_frontmatter=True)

    assert markdown.startswith("---\ntitle: 旧 Momcozy 债务清偿预案")
    assert "变更模式：`plan-only`" in markdown
    assert "Path B frontmatter additions: 0" in markdown
    assert "Plan integrity status: pass" in markdown


def test_plan_legacy_momcozy_remediation_detects_archive_target_collision() -> None:
    frontmatter_entries = [
        plan_legacy_momcozy.FrontmatterPlanEntry(
            skill="demo-skill",
            path="skills/demo-skill/tests/momcozy/scenario-output.md",
            action="add_frontmatter",
            frontmatter={},
        )
    ]
    archive_entries = [
        plan_legacy_momcozy.ArchivePlanEntry(
            skill="demo-skill-a",
            source_path="skills/demo-skill-a/tests/momcozy/scenario-output.md",
            archive_path="archive/experiments/legacy-momcozy/shared/scenario-output.md",
            file_kind="markdown",
        ),
        plan_legacy_momcozy.ArchivePlanEntry(
            skill="demo-skill-b",
            source_path="skills/demo-skill-b/tests/momcozy/scenario-output.md",
            archive_path="archive/experiments/legacy-momcozy/shared/scenario-output.md",
            file_kind="markdown",
        ),
    ]

    integrity = plan_legacy_momcozy.build_plan_integrity(
        frontmatter_entries,
        archive_entries,
    )

    assert integrity["status"] == "fail"
    assert "duplicate_archive_targets" in integrity["blocking_issues"]


def test_preflight_legacy_momcozy_remediation_passes_ready_plan(tmp_path: Path) -> None:
    source_dir = tmp_path / "skills/demo-skill/tests/momcozy"
    source_dir.mkdir(parents=True)
    (source_dir / "scenario-output.md").write_text(
        "# Legacy output\n",
        encoding="utf-8",
    )
    (source_dir / "phase-a-validation.json").write_text(
        '{"result": "pass"}\n',
        encoding="utf-8",
    )
    plan_path = tmp_path / "docs/workflows/plan.json"
    plan_path.parent.mkdir(parents=True)
    plan_path.write_text(
        json.dumps(
            {
                "mutation_mode": "plan-only",
                "evidence_grade": "L2-fixture-or-dry-run",
                "confirmation_required_before_mutation": True,
                "total_legacy_skills": 1,
                "frontmatter_addition_count": 1,
                "archive_file_count": 2,
                "plan_integrity": {"status": "pass"},
                "path_b": {
                    "entry_count": 1,
                    "entries": [
                        {
                            "skill": "demo-skill",
                            "path": "skills/demo-skill/tests/momcozy/scenario-output.md",
                            "action": "add_frontmatter",
                            "frontmatter": {},
                        }
                    ],
                },
                "path_c": {
                    "entry_count": 2,
                    "entries": [
                        {
                            "skill": "demo-skill",
                            "source_path": "skills/demo-skill/tests/momcozy/scenario-output.md",
                            "archive_path": "archive/experiments/legacy-momcozy/demo-skill/scenario-output.md",
                            "file_kind": "markdown",
                        },
                        {
                            "skill": "demo-skill",
                            "source_path": "skills/demo-skill/tests/momcozy/phase-a-validation.json",
                            "archive_path": "archive/experiments/legacy-momcozy/demo-skill/phase-a-validation.json",
                            "file_kind": "json",
                        },
                    ],
                },
            },
            ensure_ascii=False,
        )
        + "\n",
        encoding="utf-8",
    )

    preflight = preflight_legacy_momcozy.build_preflight(
        tmp_path,
        Path("docs/workflows/plan.json"),
    )

    assert preflight["preflight_status"] == "pass"
    assert preflight["mutation_authorized"] is False
    assert preflight["blocking_issue_count"] == 0
    assert preflight["path_b_preflight"]["ready_entry_count"] == 1
    assert preflight["path_c_preflight"]["available_target_count"] == 2


def test_preflight_legacy_momcozy_remediation_blocks_existing_archive_target(
    tmp_path: Path,
) -> None:
    source_dir = tmp_path / "skills/demo-skill/tests/momcozy"
    source_dir.mkdir(parents=True)
    (source_dir / "scenario-output.md").write_text(
        "# Legacy output\n",
        encoding="utf-8",
    )
    archive_target = (
        tmp_path
        / "archive/experiments/legacy-momcozy/demo-skill/scenario-output.md"
    )
    archive_target.parent.mkdir(parents=True)
    archive_target.write_text("# Existing archive\n", encoding="utf-8")
    plan_path = tmp_path / "docs/workflows/plan.json"
    plan_path.parent.mkdir(parents=True)
    plan_path.write_text(
        json.dumps(
            {
                "mutation_mode": "plan-only",
                "evidence_grade": "L2-fixture-or-dry-run",
                "confirmation_required_before_mutation": True,
                "total_legacy_skills": 1,
                "frontmatter_addition_count": 1,
                "archive_file_count": 1,
                "plan_integrity": {"status": "pass"},
                "path_b": {
                    "entry_count": 1,
                    "entries": [
                        {
                            "skill": "demo-skill",
                            "path": "skills/demo-skill/tests/momcozy/scenario-output.md",
                            "action": "add_frontmatter",
                            "frontmatter": {},
                        }
                    ],
                },
                "path_c": {
                    "entry_count": 1,
                    "entries": [
                        {
                            "skill": "demo-skill",
                            "source_path": "skills/demo-skill/tests/momcozy/scenario-output.md",
                            "archive_path": "archive/experiments/legacy-momcozy/demo-skill/scenario-output.md",
                            "file_kind": "markdown",
                        }
                    ],
                },
            },
            ensure_ascii=False,
        )
        + "\n",
        encoding="utf-8",
    )

    preflight = preflight_legacy_momcozy.build_preflight(
        tmp_path,
        Path("docs/workflows/plan.json"),
    )
    codes = {issue["code"] for issue in preflight["issues"]}

    assert preflight["preflight_status"] == "fail"
    assert preflight["blocking_issue_count"] == 1
    assert "PRE015" in codes


def test_preflight_legacy_momcozy_remediation_markdown_report_has_frontmatter(
    tmp_path: Path,
) -> None:
    preflight = {
        "evidence_grade": "L2-fixture-or-dry-run",
        "preflight_status": "pass",
        "mutation_authorized": False,
        "plan_data_path": "docs/workflows/plan.json",
        "decision": "ready_for_explicit_confirmation",
        "blocking_issue_count": 0,
        "warning_count": 0,
        "confirmation_required_before_mutation": True,
        "plan_summary": {
            "mutation_mode": "plan-only",
            "total_legacy_skills": 0,
            "frontmatter_addition_count": 0,
            "archive_file_count": 0,
            "plan_integrity_status": "pass",
        },
        "path_b_preflight": {},
        "path_c_preflight": {},
        "issues": [],
    }

    markdown = preflight_legacy_momcozy.render_markdown(
        preflight,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: 旧 Momcozy 债务清偿执行前门禁报告")
    assert "Mutation authorized: `False`" in markdown


def write_json(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False) + "\n", encoding="utf-8")


def test_plan_legacy_momcozy_execution_reports_backup_name_collisions(
    tmp_path: Path,
) -> None:
    plan_path = tmp_path / "docs/workflows/plan.json"
    preflight_path = tmp_path / "docs/workflows/preflight.json"
    write_json(
        plan_path,
        {
            "mutation_mode": "plan-only",
            "confirmation_required_before_mutation": True,
            "path_b": {
                "entry_count": 2,
                "entries": [
                    {
                        "path": "skills/a/tests/momcozy/README.md",
                        "frontmatter": {},
                    },
                    {
                        "path": "skills/b/tests/momcozy/README.md",
                        "frontmatter": {},
                    },
                ],
            },
            "path_c": {
                "entry_count": 2,
                "entries": [
                    {
                        "source_path": "skills/a/tests/momcozy/README.md",
                        "archive_path": "archive/experiments/legacy-momcozy/a/README.md",
                        "file_kind": "markdown",
                    },
                    {
                        "source_path": "skills/b/tests/momcozy/README.md",
                        "archive_path": "archive/experiments/legacy-momcozy/b/README.md",
                        "file_kind": "markdown",
                    },
                ],
            },
        },
    )
    write_json(
        preflight_path,
        {
            "preflight_status": "pass",
            "mutation_authorized": False,
            "blocking_issue_count": 0,
            "path_b_preflight": {"entry_count": 2},
            "path_c_preflight": {"entry_count": 2},
        },
    )

    execution_plan = plan_legacy_execution.build_execution_plan(
        tmp_path,
        Path("docs/workflows/plan.json"),
        Path("docs/workflows/preflight.json"),
    )

    assert execution_plan["execution_readiness_status"] == "ready_for_explicit_confirmation"
    assert execution_plan["mutation_authorized"] is False
    assert execution_plan["blocking_issue_count"] == 0
    assert execution_plan["warning_count"] == 1
    assert execution_plan["backup_strategy"]["flat_backup_collision_group_count"] == 1
    assert execution_plan["backup_strategy"]["flat_backup_collision_groups"] == {
        "README.md": 2
    }
    assert execution_plan["path_b_execution"]["operation_count"] == 2
    assert execution_plan["path_c_execution"]["operation_count"] == 2


def test_plan_legacy_momcozy_execution_blocks_failed_preflight(tmp_path: Path) -> None:
    plan_path = tmp_path / "docs/workflows/plan.json"
    preflight_path = tmp_path / "docs/workflows/preflight.json"
    write_json(
        plan_path,
        {
            "mutation_mode": "plan-only",
            "confirmation_required_before_mutation": True,
            "path_b": {"entry_count": 0, "entries": []},
            "path_c": {"entry_count": 0, "entries": []},
        },
    )
    write_json(
        preflight_path,
        {
            "preflight_status": "fail",
            "mutation_authorized": False,
            "blocking_issue_count": 1,
            "path_b_preflight": {"entry_count": 0},
            "path_c_preflight": {"entry_count": 0},
        },
    )

    execution_plan = plan_legacy_execution.build_execution_plan(
        tmp_path,
        Path("docs/workflows/plan.json"),
        Path("docs/workflows/preflight.json"),
    )
    codes = {issue["code"] for issue in execution_plan["issues"]}

    assert execution_plan["execution_readiness_status"] == (
        "blocked_until_execution_plan_issues_fixed"
    )
    assert execution_plan["blocking_issue_count"] == 2
    assert {"EXE003", "EXE005"}.issubset(codes)


def test_plan_legacy_momcozy_execution_markdown_report_has_frontmatter() -> None:
    execution_plan = {
        "evidence_grade": "L2-fixture-or-dry-run",
        "mutation_authorized": False,
        "execution_readiness_status": "ready_for_explicit_confirmation",
        "blocking_issue_count": 0,
        "warning_count": 0,
        "machine_readable_execution_plan_path": "docs/workflows/execution.json",
        "backup_strategy": {
            "backup_required_before_mutation": True,
            "safe_backup_root_template": "~/.Codex/file-history/{run_id}",
            "safe_backup_path_strategy": "preserve_repo_relative_path_under_run_id",
            "flat_backup_name_template_status": "unsafe_for_bulk_duplicate_basenames",
            "flat_backup_collision_group_count": 0,
            "flat_backup_colliding_entry_count": 0,
            "unique_source_file_count": 0,
        },
        "path_b_execution": {"operation_count": 0, "operations": []},
        "path_c_execution": {"operation_count": 0, "operations": []},
        "issues": [],
    }

    markdown = plan_legacy_execution.render_markdown(
        execution_plan,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: 旧 Momcozy 债务清偿备份与执行清单")
    assert "Mutation authorized: `False`" in markdown


def write_execution_plan(path: Path, *, ready: bool = True) -> None:
    write_json(
        path,
        {
            "execution_readiness_status": "ready_for_explicit_confirmation"
            if ready
            else "blocked_until_execution_plan_issues_fixed",
            "blocking_issue_count": 0 if ready else 1,
            "evidence_grade": "L2-fixture-or-dry-run",
            "required_confirmation_scope": [
                "path_b_bulk_frontmatter_addition",
                "path_c_archive_migration",
            ],
            "path_b_execution": {
                "operation_count": 1,
                "operations": [
                    {
                        "operation_id": "path-b-0001",
                        "operation_type": "add_frontmatter",
                        "source_path": "skills/demo-skill/tests/momcozy/scenario-output.md",
                        "frontmatter": {
                            "title": "demo-skill 旧 Momcozy 场景输出",
                            "doc_type": "other",
                            "module": "demo-skill",
                            "topic": "legacy-momcozy-scenario-output",
                            "status": "deprecated",
                            "created": "2026-06-11",
                            "updated": "2026-06-11",
                            "owner": "self",
                            "source": "human+ai",
                        },
                    }
                ],
            },
            "path_c_execution": {
                "operation_count": 2,
                "operations": [
                    {
                        "operation_id": "path-c-0001",
                        "operation_type": "archive_move",
                        "source_path": "skills/demo-skill/tests/momcozy/scenario-output.md",
                        "archive_path": "archive/experiments/legacy-momcozy/demo-skill/scenario-output.md",
                        "file_kind": "markdown",
                    },
                    {
                        "operation_id": "path-c-0002",
                        "operation_type": "archive_move",
                        "source_path": "skills/demo-skill/tests/momcozy/phase-a-validation.json",
                        "archive_path": "archive/experiments/legacy-momcozy/demo-skill/phase-a-validation.json",
                        "file_kind": "json",
                    },
                ],
            },
        },
    )


def test_execute_legacy_momcozy_remediation_blocks_without_authorization(
    tmp_path: Path,
) -> None:
    source_dir = tmp_path / "skills/demo-skill/tests/momcozy"
    source_dir.mkdir(parents=True)
    source_file = source_dir / "scenario-output.md"
    source_file.write_text("# Legacy output\n", encoding="utf-8")
    (source_dir / "phase-a-validation.json").write_text(
        '{"result": "pass"}\n',
        encoding="utf-8",
    )
    plan_path = tmp_path / "docs/workflows/execution.json"
    write_execution_plan(plan_path)

    result = execute_legacy_momcozy.execute_remediation(
        tmp_path,
        Path("docs/workflows/execution.json"),
        authorized=False,
        backup_base=tmp_path / "backup",
        run_id="run-001",
    )

    assert result["decision"] == "blocked_before_mutation"
    assert result["blocking_issue_count"] == 1
    assert source_file.exists()
    assert not (
        tmp_path
        / "archive/experiments/legacy-momcozy/demo-skill/scenario-output.md"
    ).exists()


def test_execute_legacy_momcozy_remediation_backs_up_and_archives(
    tmp_path: Path,
) -> None:
    source_dir = tmp_path / "skills/demo-skill/tests/momcozy"
    source_dir.mkdir(parents=True)
    markdown_source = source_dir / "scenario-output.md"
    json_source = source_dir / "phase-a-validation.json"
    markdown_source.write_text("# Legacy output\n", encoding="utf-8")
    json_source.write_text('{"result": "pass"}\n', encoding="utf-8")
    plan_path = tmp_path / "docs/workflows/execution.json"
    write_execution_plan(plan_path)

    result = execute_legacy_momcozy.execute_remediation(
        tmp_path,
        Path("docs/workflows/execution.json"),
        authorized=True,
        backup_base=tmp_path / "backup",
        run_id="run-001",
    )

    archive_markdown = (
        tmp_path
        / "archive/experiments/legacy-momcozy/demo-skill/scenario-output.md"
    )
    archive_json = (
        tmp_path
        / "archive/experiments/legacy-momcozy/demo-skill/phase-a-validation.json"
    )
    backup_markdown = (
        tmp_path
        / "backup/run-001/skills/demo-skill/tests/momcozy/scenario-output.md"
    )

    assert result["decision"] == "executed_path_b_then_path_c"
    assert result["backup_count"] == 2
    assert result["path_b_result"]["updated_count"] == 1
    assert result["path_c_result"]["moved_count"] == 2
    assert not markdown_source.exists()
    assert not json_source.exists()
    assert archive_markdown.exists()
    assert archive_json.exists()
    assert archive_markdown.read_text(encoding="utf-8").startswith(
        "---\ntitle: demo-skill 旧 Momcozy 场景输出\n"
    )
    assert backup_markdown.read_text(encoding="utf-8") == "# Legacy output\n"
    assert result["post_execution_state"]["legacy_momcozy_remaining_file_count"] == 0


def test_execute_legacy_momcozy_remediation_markdown_report_has_frontmatter() -> None:
    result = {
        "case_evidence_grade": "L2-fixture-or-dry-run",
        "mutation_authorization_status": "explicit_user_authorized",
        "decision": "executed_path_b_then_path_c",
        "run_id": "run-001",
        "execution_plan_path": "docs/workflows/execution.json",
        "backup_root": "/tmp/backups/run-001",
        "backup_count": 0,
        "path_b_result": {
            "updated_count": 0,
            "skipped_existing_frontmatter_count": 0,
        },
        "path_c_result": {"moved_count": 0},
        "blocking_issue_count": 0,
        "post_execution_state": {
            "legacy_momcozy_dir_count": 0,
            "legacy_momcozy_remaining_file_count": 0,
            "legacy_momcozy_empty_dir_count": 0,
            "archive_file_count": 0,
        },
        "issues": [],
    }

    markdown = execute_legacy_momcozy.render_markdown(
        result,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: 旧 Momcozy 债务清偿执行结果")
    assert "Skill case evidence grade remains `L2-fixture-or-dry-run`" in markdown


def write_execution_result(path: Path, *, remaining_files: int = 0) -> None:
    write_json(
        path,
        {
            "decision": "executed_path_b_then_path_c",
            "case_evidence_grade": "L2-fixture-or-dry-run",
            "backup_count": 2,
            "post_execution_state": {
                "legacy_momcozy_remaining_file_count": remaining_files,
                "archive_file_count": 2,
            },
        },
    )


def test_plan_empty_momcozy_directory_cleanup_reports_ready_scope(
    tmp_path: Path,
) -> None:
    (tmp_path / "skills/demo-a/tests/momcozy").mkdir(parents=True)
    (tmp_path / "skills/demo-b/tests/momcozy").mkdir(parents=True)
    archive_dir = tmp_path / "archive/experiments/legacy-momcozy/demo-a"
    archive_dir.mkdir(parents=True)
    (archive_dir / "scenario-output.md").write_text("# archived\n", encoding="utf-8")
    (archive_dir / "phase-a-validation.json").write_text("{}\n", encoding="utf-8")
    result_path = tmp_path / "docs/workflows/execution-result.json"
    write_execution_result(result_path)

    plan = plan_empty_momcozy_cleanup.build_plan(
        tmp_path,
        Path("docs/workflows/execution-result.json"),
    )

    assert plan["mutation_mode"] == "plan-only"
    assert plan["deletion_authorized"] is False
    assert plan["cleanup_readiness_status"] == "ready_for_explicit_confirmation"
    assert plan["directory_summary"]["momcozy_directory_count"] == 2
    assert plan["directory_summary"]["empty_momcozy_directory_count"] == 2
    assert plan["cleanup_scope"]["operation_count"] == 2
    assert plan["blocking_issue_count"] == 0


def test_plan_empty_momcozy_directory_cleanup_blocks_non_empty_dirs(
    tmp_path: Path,
) -> None:
    momcozy_dir = tmp_path / "skills/demo-skill/tests/momcozy"
    momcozy_dir.mkdir(parents=True)
    (momcozy_dir / "leftover.md").write_text("# leftover\n", encoding="utf-8")
    archive_dir = tmp_path / "archive/experiments/legacy-momcozy/demo-skill"
    archive_dir.mkdir(parents=True)
    (archive_dir / "scenario-output.md").write_text("# archived\n", encoding="utf-8")
    (archive_dir / "phase-a-validation.json").write_text("{}\n", encoding="utf-8")
    result_path = tmp_path / "docs/workflows/execution-result.json"
    write_execution_result(result_path, remaining_files=1)

    plan = plan_empty_momcozy_cleanup.build_plan(
        tmp_path,
        Path("docs/workflows/execution-result.json"),
    )
    codes = {issue["code"] for issue in plan["issues"]}

    assert plan["cleanup_readiness_status"] == (
        "blocked_until_cleanup_plan_issues_fixed"
    )
    assert plan["blocking_issue_count"] == 2
    assert {"EMC005", "EMC007"}.issubset(codes)


def test_plan_empty_momcozy_directory_cleanup_markdown_report_has_frontmatter() -> None:
    plan = {
        "evidence_grade": "L2-fixture-or-dry-run",
        "deletion_authorized": False,
        "cleanup_readiness_status": "ready_for_explicit_confirmation",
        "directory_summary": {
            "momcozy_directory_count": 0,
            "empty_momcozy_directory_count": 0,
            "non_empty_momcozy_directory_count": 0,
            "archive_file_count": 0,
            "recorded_execution_archive_file_count": 0,
            "recorded_backup_count": 0,
        },
        "cleanup_scope": {"operation_count": 0, "operations": []},
        "blocking_issue_count": 0,
        "warning_count": 0,
        "issues": [],
    }

    markdown = plan_empty_momcozy_cleanup.render_markdown(
        plan,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: 空 Momcozy 目录清理预案")
    assert "Deletion authorized: `False`" in markdown


def write_empty_directory_cleanup_plan(path: Path) -> None:
    write_json(
        path,
        {
            "cleanup_readiness_status": "ready_for_explicit_confirmation",
            "blocking_issue_count": 0,
            "evidence_grade": "L2-fixture-or-dry-run",
            "directory_summary": {
                "non_empty_momcozy_directory_count": 0,
                "archive_file_count": 2,
                "recorded_execution_archive_file_count": 2,
                "recorded_backup_count": 2,
            },
            "cleanup_scope": {
                "operation_count": 2,
                "operations": [
                    {
                        "operation_id": "empty-momcozy-dir-0001",
                        "operation_type": "remove_empty_directory",
                        "skill": "demo-a",
                        "directory_path": "skills/demo-a/tests/momcozy",
                        "execution_status": "planned_not_executed",
                    },
                    {
                        "operation_id": "empty-momcozy-dir-0002",
                        "operation_type": "remove_empty_directory",
                        "skill": "demo-b",
                        "directory_path": "skills/demo-b/tests/momcozy",
                        "execution_status": "planned_not_executed",
                    },
                ],
            },
        },
    )


def test_execute_empty_momcozy_directory_cleanup_blocks_without_authorization(
    tmp_path: Path,
) -> None:
    (tmp_path / "skills/demo-a/tests/momcozy").mkdir(parents=True)
    (tmp_path / "skills/demo-b/tests/momcozy").mkdir(parents=True)
    plan_path = tmp_path / "docs/workflows/cleanup-plan.json"
    write_empty_directory_cleanup_plan(plan_path)

    result = execute_empty_momcozy_cleanup.execute_cleanup(
        tmp_path,
        Path("docs/workflows/cleanup-plan.json"),
        authorized=False,
        backup_base=tmp_path / "backup",
        run_id="run-001",
    )

    assert result["decision"] == "blocked_before_deletion"
    assert result["blocking_issue_count"] == 1
    assert (tmp_path / "skills/demo-a/tests/momcozy").exists()
    assert (tmp_path / "skills/demo-b/tests/momcozy").exists()


def test_execute_empty_momcozy_directory_cleanup_deletes_empty_dirs(
    tmp_path: Path,
) -> None:
    (tmp_path / "skills/demo-a/tests/momcozy").mkdir(parents=True)
    (tmp_path / "skills/demo-b/tests/momcozy").mkdir(parents=True)
    archive_dir = tmp_path / "archive/experiments/legacy-momcozy/demo-a"
    archive_dir.mkdir(parents=True)
    (archive_dir / "scenario-output.md").write_text("# archived\n", encoding="utf-8")
    (archive_dir / "phase-a-validation.json").write_text("{}\n", encoding="utf-8")
    plan_path = tmp_path / "docs/workflows/cleanup-plan.json"
    write_empty_directory_cleanup_plan(plan_path)

    result = execute_empty_momcozy_cleanup.execute_cleanup(
        tmp_path,
        Path("docs/workflows/cleanup-plan.json"),
        authorized=True,
        backup_base=tmp_path / "backup",
        run_id="run-001",
    )

    manifest_path = tmp_path / "backup/run-001/empty-momcozy-directory-manifest.json"

    assert result["decision"] == "executed_empty_directory_cleanup"
    assert result["deleted_directory_count"] == 2
    assert result["backup_manifest_count"] == 2
    assert not (tmp_path / "skills/demo-a/tests/momcozy").exists()
    assert not (tmp_path / "skills/demo-b/tests/momcozy").exists()
    assert manifest_path.exists()
    assert result["post_execution_state"]["momcozy_directory_count"] == 0
    assert result["post_execution_state"]["archive_file_count"] == 2


def test_execute_empty_momcozy_directory_cleanup_markdown_report_has_frontmatter() -> None:
    result = {
        "evidence_grade": "L2-fixture-or-dry-run",
        "deletion_authorization_status": "explicit_user_authorized",
        "decision": "executed_empty_directory_cleanup",
        "run_id": "run-001",
        "cleanup_plan_path": "docs/workflows/cleanup-plan.json",
        "backup_root": "/tmp/backup/run-001",
        "planned_delete_count": 0,
        "deleted_directory_count": 0,
        "backup_manifest_count": 0,
        "blocking_issue_count": 0,
        "post_execution_state": {
            "momcozy_directory_count": 0,
            "momcozy_remaining_file_count": 0,
            "archive_file_count": 0,
        },
        "issues": [],
    }

    markdown = execute_empty_momcozy_cleanup.render_markdown(
        result,
        include_frontmatter=True,
    )

    assert markdown.startswith("---\ntitle: 空 Momcozy 目录清理执行结果")
    assert "Evidence grade remains `L2-fixture-or-dry-run`" in markdown
