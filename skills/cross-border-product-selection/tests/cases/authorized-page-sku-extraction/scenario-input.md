---
title: Authorized Page SKU Extraction Scenario Input
doc_type: analysis
module: cross-border-product-selection
topic: authorized-page-sku-extraction
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `cross-border-product-selection` can transform authorized page snapshots into SKU-level JSON, CSV rows, and validation notes.

## User Prompt

```text
我有两个授权商品详情页快照，请提取 SKU 级数据，输出 JSON、SKU-expanded CSV 和校验报告。
不要绕过登录或补造缺失字段。
```

## Page Snapshot Fixture

| product_id | detail_url | title | variant | price_usd | rating | reviews | image_url | availability |
|---|---|---|---|---:|---:|---:|---|---|
| TEST-ASIN-001 | https://example.com/p/test-001 | Wearable Pump Pro | color=white; size=standard | 159.00 | 4.5 | 1280 | https://example.com/img/test-001-white.jpg | in_stock |
| TEST-ASIN-001 | https://example.com/p/test-001 | Wearable Pump Pro | color=pink; size=standard | 159.00 | 4.5 | 1280 | https://example.com/img/test-001-pink.jpg | in_stock |
| TEST-ASIN-002 | https://example.com/p/test-002 | Milk Storage Bag Set | count=120 | 18.99 | 4.7 | 842 | https://example.com/img/test-002.jpg | unknown |

## Evidence Boundary

- Evidence grade: `L2-fixture-or-dry-run`.
- The fixture simulates authorized page snapshots.
- This does not prove live extraction from a marketplace.
