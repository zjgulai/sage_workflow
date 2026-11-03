---
title: cbec-product-data-analyzer Success Case - Product Data Quality Brief
doc_type: knowledge
module: cbec-product-data-analyzer
topic: product-data-quality-brief
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Product Data Quality Brief

## Scenario

The user provides a simulated SKU table with title, price, rating, image, variant, and missing-spec fields.

## Success Criteria

The skill succeeds when it detects completeness gaps, duplicate or inconsistent fields, decision-impacting missing data, and cleanup priorities.

## Verified Output Pattern

The passing output flags missing variant dimensions, unverified image URLs, and inconsistent price fields before downstream selection analysis.

## Evidence Boundary

Evidence grade: `L2-fixture-or-dry-run`. Shared index: `docs/workflows/workflow-long-tail-success-cases-batch3c-stable.md`. This does not prove live product data quality.
