---
title: Authorized Page SKU Extraction Scenario Output
doc_type: analysis
module: cross-border-product-selection
topic: authorized-page-sku-extraction
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Output

## Result

PASS

## Run Summary

| Entry Pages | Product Count | SKU Rows | Failed Rows |
|---:|---:|---:|---:|
| 2 | 2 | 3 | 0 |

## Product-Level JSON

```json
[
  {
    "product_id": "TEST-ASIN-001",
    "title": "Wearable Pump Pro",
    "detail_url": "https://example.com/p/test-001",
    "rating": 4.5,
    "reviews": 1280,
    "sku_count": 2
  },
  {
    "product_id": "TEST-ASIN-002",
    "title": "Milk Storage Bag Set",
    "detail_url": "https://example.com/p/test-002",
    "rating": 4.7,
    "reviews": 842,
    "sku_count": 1
  }
]
```

## SKU-Expanded CSV

```csv
product_id,sku_key,title,variant,price_usd,rating,reviews,image_url,availability,source_url
TEST-ASIN-001,TEST-ASIN-001-white-standard,Wearable Pump Pro,"color=white; size=standard",159.00,4.5,1280,https://example.com/img/test-001-white.jpg,in_stock,https://example.com/p/test-001
TEST-ASIN-001,TEST-ASIN-001-pink-standard,Wearable Pump Pro,"color=pink; size=standard",159.00,4.5,1280,https://example.com/img/test-001-pink.jpg,in_stock,https://example.com/p/test-001
TEST-ASIN-002,TEST-ASIN-002-count-120,Milk Storage Bag Set,count=120,18.99,4.7,842,https://example.com/img/test-002.jpg,unknown,https://example.com/p/test-002
```

## Validation Report

| Gate | Status | Note |
|---|---|---|
| SKU-level rows | pass | 3 rows generated from 3 variants. |
| Price presence | pass | All rows have price. |
| Image evidence | pass | All rows include image URL from fixture. |
| Availability | warning | TEST-ASIN-002 availability is `unknown`; do not impute. |
| Live extraction | not claimed | Fixture only, no marketplace access. |
