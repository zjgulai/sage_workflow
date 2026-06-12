---
title: da-ecom-insights Success Case - Momcozy Sales Quality Review
doc_type: knowledge
module: da-ecom-insights
topic: momcozy-sales-quality-review
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Momcozy Sales Quality Review

## Scenario

A user provides a small simulated ecommerce slice with sales, ad spend, refund, and VOC signals for US, DE, and FR markets. The required output is not a generic report; it must produce a KPI tree, structural diagnosis, and next-week actions.

## Success Criteria

The skill succeeds when it:

- Computes metrics directly from the fixture.
- Marks unavailable metrics as unavailable instead of inventing them.
- Converts data into structural issues and guarded actions.
- Preserves ecommerce decision context across market, product, paid media, and VOC signals.

## Verified Output Pattern

The passing output computes gross revenue at `6618 USD`, net revenue after refund at `6493 USD`, ad spend ratio at `13.00%`, and identifies US pump concentration plus DE objection handling as the two highest-priority decision points.

## Reuse Note

Use this case as the baseline L2 evidence case for `da-ecom-insights` before adding larger CSV or malformed-data regression cases.
