---
title: Review Page Field Audit PRD Scenario Input
doc_type: analysis
module: data-web-scrapy-designer
topic: review-page-field-audit-prd
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Input

## Test Goal

Validate whether `data-web-scrapy-designer` can design a low-maintenance collection PRD from page samples without inventing fields or writing crawler code.

## User Prompt

```text
我想采集商品评价页，用于产品痛点分析。
下面是三个页面样本，请先审计字段，再输出首版字段表、指标字典和采集 PRD。
```

## Page Sample Fixture

| sample_id | visible_fields | unstable_fields | notes |
|---|---|---|---|
| R1 | review_id, rating, review_text, review_date, variant, helpful_count | reviewer_badge | standard review card |
| R2 | review_id, rating, review_text, review_date, verified_purchase | image_count | media review card |
| R3 | review_id, rating, review_text, review_date, seller_reply_text, seller_reply_date | reviewer_profile_link | reply thread card |

## Evidence Boundary

- Evidence grade: `L2-fixture-or-dry-run`.
- This is a design case, not a live scraper implementation.
