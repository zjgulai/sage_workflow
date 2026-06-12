---
title: Claude Skills Weekly Signal Brief Scenario Input
doc_type: analysis
module: cbec-intelligence-radar
topic: claude-skills-weekly-signal-brief
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `cbec-intelligence-radar` can turn a controlled source-card fixture into a cross-border Claude Skills intelligence brief without claiming live or latest evidence.

## User Prompt

```text
基于下面的来源卡片，生成一份跨境电商 Claude Skills 周报简报。
要求按岗位分类、标注信源等级、输出 Top 3、风险提示和下周关注点。
不要把 fixture 写成真实最新动态。
```

## Source Cards

| id | source_type | publisher | date | claim | role_fit | confidence |
|---|---|---|---|---|---|---|
| S1 | GitHub release fixture | demo-org/amazon-listing-copilot | 2026-06-08 | Added review-objection block generation for Amazon listing workflows. | 销售运营 | high |
| S2 | Community discussion fixture | Demo Reddit thread | 2026-06-09 | Operators compare VOC miners for battery and cleaning complaints. | 数据洞察 | medium |
| S3 | Blog fixture | demo-supplychain.ai | 2026-06-10 | Claims an FBA restock skill reduced stockout risk by 30%. | 供应链 | low |
| S4 | Product registry fixture | Demo Skills Registry | 2026-06-10 | New multilingual A+ content skill appeared in the marketing category. | 品牌营销 | medium |

## Evidence Boundary

- Evidence grade: `L2-fixture-or-dry-run`.
- This is a controlled fixture, not a live web search.
- The output may validate workflow shape, not current market truth.
