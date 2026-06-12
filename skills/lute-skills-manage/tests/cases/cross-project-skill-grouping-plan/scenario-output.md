---
title: Cross Project Skill Grouping Plan Scenario Output
doc_type: analysis
module: lute-skills-manage
topic: cross-project-skill-grouping-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Output

## Result

PASS

## Project Skill Sets

```yaml
projects:
  cross-border-growth:
    skills:
      - da-ecom-insights
      - mkt-paid-ads
      - cbec-intelligence-radar
      - seo-technical-audit
      - scm-inventory-forecaster
    exclude:
      - frontend-design
      - lute-skills-opt
  skill-governance:
    skills:
      - lute-skills-eval
      - lute-skills-opt
      - data-web-scrapy-designer
      - cbec-intelligence-radar
    exclude:
      - frontend-design
      - scm-inventory-forecaster
  frontend-build:
    skills:
      - frontend-design
      - seo-technical-audit
    exclude:
      - lute-skills-opt
      - scm-inventory-forecaster
```

## Switching Policy

| Situation | Active Set | Reason |
|---|---|---|
| Ecommerce operating analysis | cross-border-growth | Keeps growth, ads, SEO, and inventory tools active. |
| Skill quality work | skill-governance | Keeps eval and optimization tools active. |
| UI implementation | frontend-build | Keeps UI-specific skill active and suppresses unrelated operations skills. |

## Guardrails

- This output is a configuration proposal, not an executed switch.
- Single-skill quality problems should be routed to evaluation/optimization, not solved by hiding the skill.
- Keep global excludes small; project-level boundaries should carry most of the load.
