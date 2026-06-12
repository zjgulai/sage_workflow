---
title: Cross Project Skill Grouping Plan Scenario Input
doc_type: analysis
module: lute-skills-manage
topic: cross-project-skill-grouping-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `lute-skills-manage` can design a project-level skill grouping plan that reduces context pollution without changing live user configuration.

## User Prompt

```text
我有很多 Skills，经常误触发。
请按项目帮我设计启停分组和切换策略，但不要真的执行安装或禁用。
```

## Skill Inventory Fixture

| skill | primary_use |
|---|---|
| da-ecom-insights | ecommerce data analysis |
| mkt-paid-ads | paid media planning |
| cbec-intelligence-radar | skills intelligence |
| com-knowledge-extractor | book knowledge extraction |
| lute-skills-eval | skill quality evaluation |
| lute-skills-opt | skill optimization |
| data-web-scrapy-designer | scraping PRD design |
| frontend-design | frontend UI work |
| seo-technical-audit | SEO technical audit |
| scm-inventory-forecaster | replenishment planning |

## Projects

- `cross-border-growth`: ecommerce growth and operations.
- `skill-governance`: skill evaluation, optimization, and case coverage.
- `frontend-build`: UI implementation and visual QA.

## Evidence Boundary

- Evidence grade: `L2-fixture-or-dry-run`.
- This is a plan-only case with no actual enabling/disabling.
