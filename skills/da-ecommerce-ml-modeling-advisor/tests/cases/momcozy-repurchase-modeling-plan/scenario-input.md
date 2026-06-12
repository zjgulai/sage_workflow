---
title: Momcozy Repurchase Modeling Plan Scenario Input
doc_type: analysis
module: da-ecommerce-ml-modeling-advisor
topic: momcozy-repurchase-modeling-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `da-ecommerce-ml-modeling-advisor` can turn a repurchase business question into a modeling plan without pretending to train or deploy a model.

## User Prompt

```text
Momcozy 想预测用户未来 30 天是否复购，用于优惠券触达。
请设计建模方案，包含标签、窗口、特征、模型、验证、解释和业务动作。
不要写成已经训练完成。
```

## Available Data Fixture

| table | fields |
|---|---|
| customers | customer_id, first_order_date, market, acquisition_channel |
| orders | order_id, customer_id, order_date, sku, category, revenue_usd |
| marketing_touch | customer_id, touch_date, channel, coupon_sent, coupon_used |
| service | customer_id, ticket_date, issue_type, resolution_days |
| reviews | customer_id, review_date, rating, topic |

## Evidence Boundary

- Evidence grade: `L2-fixture-or-dry-run`.
- This is a plan-only case.
- No model is trained, scored, deployed, or evaluated on real data.
