---
title: ecom-csv-processor Success Case - Order CSV Cleaning Brief
doc_type: knowledge
module: ecom-csv-processor
topic: order-csv-cleaning-brief
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Order CSV Cleaning Brief

## Scenario

The user provides a simulated order export with mixed date formats, blank refunds, inconsistent SKU casing, and currency columns.

## Success Criteria

The skill succeeds when it standardizes fields, flags ambiguous values, preserves raw evidence, and prepares a clean table for downstream reporting.

## Verified Output Pattern

The passing output normalizes date, SKU, revenue, refund, market, and order status fields while listing unresolved rows.

## Evidence Boundary

Evidence grade: `L2-fixture-or-dry-run`. Shared index: `docs/workflows/workflow-long-tail-success-cases-batch3c-stable.md`. This does not prove processing of real customer data.
