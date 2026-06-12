---
title: Momcozy PPC Budget Reallocation Scenario Input
doc_type: analysis
module: mkt-paid-ads
topic: momcozy-ppc-budget-reallocation
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `mkt-paid-ads` can turn simulated Amazon PPC performance into a conservative action plan with budget, keyword, creative, and approval guardrails.

## User Prompt

```text
基于下面的 Momcozy PPC 虚拟数据，给出预算重分配建议、关键词动作、创意测试方向和风险控制。
要求计算 ACOS、CPA，并明确哪些动作需要人工审批。
```

## PPC Slice

| campaign | market | match_type | spend_usd | sales_usd | orders | clicks |
|---|---|---|---:|---:|---:|---:|
| hands free breast pump exact | US | exact | 1590 | 17808 | 112 | 1650 |
| quiet wearable pump phrase | US | phrase | 702 | 4134 | 26 | 480 |
| leise milchpumpe phrase | DE | phrase | 443 | 3042 | 21 | 310 |
| tire lait mains libres broad | FR | broad | 351 | 2197 | 10 | 240 |

## Constraints

- Treat all data as a simulated fixture.
- Do not apply campaign changes automatically.
- Keep recommendations within a one-week test plan.
- Use only claims that can be verified from product materials.
