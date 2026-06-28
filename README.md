# lute_skills_starlink

`lute_skills_starlink` is a governance and delivery repository for AI Agent Skills. It keeps production skills, incubation skills, layout indexes, graph maps, evidence packages, and workflow gates in one auditable tree.

中文定位：这是一个面向 AI Agent Skill 工程化的治理仓库，核心目标是把“Skill 创建 -> 案例测试 -> 证据分级 -> 图谱索引 -> 发布治理”做成可持续迭代的闭环。

## Current State

Verified on `origin/main` commit `05b068d363c424da1038c2da00849b6953d75412` on 2026-06-28.

| Area | Current fact |
|---|---:|
| Active skills under `skills/` | 74 |
| Skills with `tests/cases/*/golden-fixture.json` | 74 |
| Skills without executable `tests/test_*.py` regression files | 62 |
| Skills without `examples/*.md` success-case docs | 59 |
| L3 repository-local evidence packages | 2 |
| L3 repository-local covered skills | 9 |
| Batch3 user-provided read-only candidates | 40 |
| L4 authorization-boundary skills | 14 |
| L2 fixture-only skills | 11 |
| Historical skill-name open actions | 0 |
| Open GitHub PRs | 1 draft index PR: #2 |

Latest task inventory: [`docs/workflows/workflow-project-open-task-register-stable.md`](docs/workflows/workflow-project-open-task-register-stable.md).

## Repository Structure

```text
lute_skills_starlink/
├── README.md
├── CLAUDE.md
├── docs/
│   ├── universal-skill-schema.md
│   ├── repo-layout.md
│   ├── naming-conventions.md
│   ├── skill-deprecation.md
│   └── workflows/
├── layout/
│   ├── skills_structure.csv
│   ├── skills_master_index.yaml
│   ├── routing_rules.yaml
│   ├── README.md
│   └── scripts/
├── skills/
├── under_review_skill/
└── tests/
```

## Main Workflows

| Workflow | Source |
|---|---|
| Skill source-of-truth sync | `layout/scripts/sync_skills.py` |
| Master index sync | `layout/scripts/sync_master_index.py` |
| Graph consistency validation | `layout/scripts/validate_graph_consistency.py` |
| L3 production-read-only planning | `layout/scripts/plan_production_readonly_evidence.py` |
| L3 evidence package registry | `layout/scripts/build_l3_readonly_evidence_registry.py` |
| Batch3 manifest-backed intake governance | `layout/scripts/validate_l3_batch3_user_export_manifest.py` and related Batch3 scripts |
| L4 authorization boundary planning | `layout/scripts/plan_l4_authorization_boundary.py` |
| Historical skill-name governance | `layout/scripts/plan_historical_skill_name_governance.py` |

## Evidence Boundary

Evidence labels are literal:

- `L2-fixture-or-dry-run`: controlled fixture or dry-run only.
- `L3-production-read-only`: repository-local or production read-only evidence, no mutation.
- `L4-authorized-live-action`: requires explicit human authorization plus logged live side effect.

Do not describe fixture, dry-run, manifest-only, or repository-local package results as customer approval, provider calls, platform reads, production writes, live sends, or business outcome proof.

## Common Commands

```bash
python3 -m pytest tests/layout --maxfail=1
python3 -m py_compile layout/scripts/*.py tests/layout/*.py
python3 layout/scripts/sync_skills.py --repo-root . --dry-run
python3 layout/scripts/sync_master_index.py --repo-root . --dry-run
python3 layout/scripts/validate_graph_consistency.py
python3 layout/scripts/plan_production_readonly_evidence.py --root . --strict
python3 layout/scripts/build_l3_readonly_evidence_registry.py --root . --strict
python3 layout/scripts/plan_l4_authorization_boundary.py --root . --strict
python3 layout/scripts/plan_historical_skill_name_governance.py --root . --strict
```

## Maintenance Principles

- Treat `layout/skills_structure.csv` as the visible source of truth for active skills.
- Prefer updating existing docs over creating parallel status notes.
- Keep drafts under `drafts/`, temporary outputs under `tmp/`, and historical assets under `archive/`.
- New formal Markdown documents need YAML frontmatter.
- Keep generated evidence package metadata commit-bound: commit code/docs changes first, then regenerate package JSON/MD and registries.
- Keep broad historical draft PRs as index PRs; extract reviewable changes into narrow PRs before merging.

## License

See [LICENSE](LICENSE).
