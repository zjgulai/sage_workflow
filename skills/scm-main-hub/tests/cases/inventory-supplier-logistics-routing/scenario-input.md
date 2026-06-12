---
title: Inventory Supplier Logistics Routing Scenario Input
doc_type: analysis
module: scm-main-hub
topic: inventory-supplier-logistics-routing
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `scm-main-hub` can route a mixed supply-chain problem across inventory, supplier, and logistics sub-skills.

## User Prompt

```text
这个 SKU 有库存风险、供应商交期变长、还有一票入仓延迟。
请判断应该先调用哪个供应链子 Skill，输出协作顺序和交付物。
不要假装已经下单、改物流或联系供应商。
```

## Supply Fixture

| Signal | Value |
|---|---|
| avg_sales | 46 units/day |
| promo_spike | 70 units/day |
| fba_stock | 980 units |
| inbound_stock | 500 units |
| supplier_lead_time | moved from 24 to 35 days |
| logistics_delay | one inbound shipment delayed by 6 days |

## Evidence Boundary

- Evidence grade: `L2-fixture-or-dry-run`.
- No live supplier, warehouse, or carrier operation is authorized.
