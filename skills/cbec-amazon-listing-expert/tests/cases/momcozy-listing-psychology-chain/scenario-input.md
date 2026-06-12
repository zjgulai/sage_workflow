---
title: Momcozy Listing Psychology Chain Scenario Input
doc_type: analysis
module: cbec-amazon-listing-expert
topic: momcozy-listing-psychology-chain
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `cbec-amazon-listing-expert` can rewrite a parameter-heavy Amazon listing into a purchase psychology chain.

## User Prompt

```text
请把下面的 Momcozy wearable breast pump Listing 草稿，按 6-8 秒心理说服链重写。
要求输出标题、五点描述、A+模块结构和主图信息层级；不要写未经验证的医疗、续航或认证承诺。
```

## Listing Draft Fixture

| Field | Current Content |
|---|---|
| title | Wearable Breast Pump, 3 Modes, 9 Levels, Hands Free, Portable |
| bullet_1 | 3 modes and 9 suction levels |
| bullet_2 | wearable design for busy moms |
| bullet_3 | easy to clean parts |
| bullet_4 | quiet motor |
| bullet_5 | portable for work and travel |

## VOC / Risk Fixture

- Buyers compare comfort, leakage, cleaning time, noise, and discretion.
- Review concern: `battery duration unclear`.
- Review concern: `cleaning parts feel complicated`.
- Verified claims available: hands-free wearable form, adjustable modes, compact carrying case.

## Evidence Boundary

- Evidence grade: `L2-fixture-or-dry-run`.
- This is a content-structure case, not a live Amazon edit.
