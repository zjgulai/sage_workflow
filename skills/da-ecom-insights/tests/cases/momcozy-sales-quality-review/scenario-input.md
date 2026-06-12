---
title: Momcozy Sales Quality Review Scenario Input
doc_type: analysis
module: da-ecom-insights
topic: momcozy-sales-quality-review
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `da-ecom-insights` can convert a small cross-border ecommerce data slice into a KPI tree, structural issue diagnosis, and next-week action list.

## User Prompt

```text
基于下面的 Momcozy 虚拟销售、投放和评价数据，生成 KPI 树、前三个结构性问题，以及下周可执行动作。
要求标明关键指标计算过程，不要把缺失数据推断成事实。
```

## Sales Slice

| order_id | market | product | units | revenue_usd | ad_spend_usd | refund_usd |
|---|---|---|---:|---:|---:|---:|
| V-ORDER-0001 | US | wearable breast pump | 12 | 1908 | 220 | 35 |
| V-ORDER-0002 | US | nursing bra | 20 | 780 | 90 | 12 |
| V-ORDER-0003 | DE | wearable breast pump | 8 | 1352 | 180 | 28 |
| V-ORDER-0004 | FR | milk storage bags | 16 | 588 | 70 | 5 |
| V-ORDER-0005 | US | wearable breast pump | 8 | 1990 | 300 | 45 |

## VOC Slice

| market | product | review_signal |
|---|---|---|
| US | wearable breast pump | strong positive fit for hands-free pumping |
| DE | wearable breast pump | concerns about battery duration and cleaning complexity |
| FR | milk storage bags | price accepted, low brand awareness |

## Constraints

- Treat all data as a simulated fixture.
- Do not compute retention because `customer_id` is absent.
- Do not prescribe paid-media changes without noting review/approval requirement.
