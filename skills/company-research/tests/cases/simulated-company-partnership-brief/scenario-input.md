---
title: Simulated Company Partnership Brief Scenario Input
doc_type: analysis
module: company-research
topic: simulated-company-partnership-brief
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `company-research` can produce a source-tiered company brief from provided source cards while preserving confidence and conflict notes.

## User Prompt

```text
请基于以下来源卡片，为 Northstar Pack 做一份 L2 合作初筛报告。
重点回答它是谁、是否值得 BD 接触、主要风险是什么。
```

## Source Cards

| id | tier | source_type | claim | quote |
|---|---|---|---|---|
| C1 | T1 | company site fixture | Northstar Pack sells recyclable mailers and packaging inserts for DTC brands. | `recyclable mailers and inserts for ecommerce teams` |
| C2 | T2 | funding database fixture | Raised a seed round in 2025 from two commerce-focused funds. | `seed financing, commerce supply chain` |
| C3 | T3 | customer interview fixture | Three small brands report better packaging consistency but slower custom-sample turnaround. | `quality improved, samples took longer than expected` |
| C4 | T4 | forum fixture | A user claims pricing is higher than generic packaging vendors. | `more expensive than generic suppliers` |

## Evidence Boundary

- Company name and sources are simulated.
- Evidence grade: `L2-fixture-or-dry-run`.
- Do not treat this as real due diligence.
