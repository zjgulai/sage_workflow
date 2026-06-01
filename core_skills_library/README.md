---
title: Core Skills Library Index
doc_type: knowledge
module: core-skills-library
topic: reference-boundary
status: stable
created: 2026-05-31
updated: 2026-06-01
owner: self
source: human+ai
---

# Core Skills Library

`core_skills_library/` is a reference library for strategy notes, external Skill samples, testing artifacts, and reusable methodology.

It is not a routable Skill release area. Anything here must be reviewed, normalized, and promoted before entering `skills/`.

## Current Areas

| Path | Role | Status |
|---|---|---|
| `agent-skill-designer/` | External Skill design methodology and review templates | Reference; merged into `lute-skills-creator` and `lute-skills-eval` |
| `市场调研与分析库/` | Market research and review-analysis Skill samples | Reference; extraction review completed. `company-research` and `cross-border-product-selection` published; competitive and review-analysis material merged into existing Skills |
| `算法模型库/` | Algorithm and model methodology notes | Reference; ML modeling advisor published as `skills/da-ecommerce-ml-modeling-advisor/` |

## Moved Areas

| Former Path | Current Path | Reason |
|---|---|---|
| `core_skills_library/graph-testing/` | `layout/graph-testing/` | Graph workflow test artifacts are Skills governance outputs, not reference-library content |
| `core_skills_library/MOMCOZY-TEST-FIXTURES.md` | `tests/fixtures/momcozy/momcozy-test-fixtures-stable.md` | Virtual test fixtures are formal test resources, not reference-library content |
| `core_skills_library/skills-momcozy-*` | `archive/snapshots/momcozy-skill-test-baseline-20260410/` | Historical test inventories and dashboards are archived snapshots |

## Boundary Rules

- Do not add entries here to `layout/skills_structure.csv` or routing graphs.
- Do not treat `SKILL.md` files under this directory as active production Skills.
- Promote only through `under_review_skill/` or `skills/` after schema, naming, doctor, and evaluation checks.
- Put dated strategy notes and daily reports in `archive/docs/`, not in this root.
- Keep private business context out of this repository unless explicitly sanitized and classified as a fixture.
