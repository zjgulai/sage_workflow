---
title: Review Page Field Audit PRD Scenario Output
doc_type: analysis
module: data-web-scrapy-designer
topic: review-page-field-audit-prd
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Scenario Output

## Result

PASS

## Sample Audit

| Field | Decision | Reason |
|---|---|---|
| review_id | required | Stable key across all samples. |
| rating | required | Core metric for sentiment and quality monitoring. |
| review_text | required | Primary evidence for pain-point extraction. |
| review_date | required | Enables trend and freshness analysis. |
| variant | optional | Present in R1; useful when stable. |
| verified_purchase | optional | Present in R2; valuable but not universal. |
| seller_reply_text | optional | Present in R3; useful for service-response analysis. |
| reviewer_badge | do_not_collect_v1 | Unstable and low analytical value. |
| reviewer_profile_link | do_not_collect_v1 | Higher privacy and maintenance cost. |

## V1 Collection Fields

| Layer | Field | Required | Notes |
|---|---|---|---|
| page | source_url | yes | Original page evidence. |
| page | captured_at | yes | Audit timestamp. |
| review | review_id | yes | Stable row id. |
| review | rating | yes | Numeric rating. |
| review | review_text | yes | Raw text only. |
| review | review_date | yes | Published date. |
| review | variant | no | Keep null when absent. |
| review | verified_purchase | no | Keep null when absent. |
| review | seller_reply_text | no | Keep null when absent. |
| review | seller_reply_date | no | Keep null when absent. |

## PRD Notes

- The scraper must preserve raw fields and avoid writing sentiment labels into the collection table.
- Sentiment, topic, risk, and complaint type belong to the post-processing layer.
- V1 field count is intentionally small to reduce selector fragility.

## Non-Goals

- No crawler code is generated.
- No bypass of login, CAPTCHA, rate limits, or platform restrictions is proposed.
