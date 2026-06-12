---
title: DTC Keyword Gap Brief Scenario Input
doc_type: analysis
module: seo-competitor-analyzer
topic: dtc-keyword-gap-brief
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `seo-competitor-analyzer` can produce a competitor keyword gap brief from simulated page-topic data.

## User Prompt

```text
请基于下面的 DTC 页面与竞品主题 fixture，输出关键词差距、内容机会和优先级。
不要声称这些是真实排名或实时 SERP。
```

## SEO Fixture

| page | current_topics | competitor_topics |
|---|---|---|
| wearable pump landing page | hands-free pump, pumping at work | quiet pump, pump cleaning, battery confidence |
| bottle warmer page | portable bottle warmer, travel feeding | safe temperature, one-hand setup, leakproof travel |
| milk storage page | storage bags, freezer safe | labeling system, pumping schedule, daycare prep |

## Evidence Boundary

- Evidence grade: `L2-fixture-or-dry-run`.
- No live SERP, backlink, or rank data is included.
