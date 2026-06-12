---
title: cross-border-product-selection Success Case - Product Selection SKU Evidence
doc_type: knowledge
module: cross-border-product-selection
topic: product-selection-sku-evidence
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Product Selection SKU Evidence

## Chain Context

- Workflow: `product_selection`
- Evidence source: `docs/workflows/workflow-core-chain-end-to-end-cases-stable.md`
- Evidence grade: `L2-fixture-or-dry-run`

## Node Role

Turn authorized SKU/page fixture data into a structured evidence table for product-selection scoring.

## Upstream Input

Competitor ASIN fixture and category baseline from `da-amazon-sorftime-research`.

## Verified Output

The node produces SKU-expanded evidence with variant, image, price, rating, and missing-field notes.

## Downstream Handoff

Send structured SKU facts to `pp-product-research-matrix`.

## Evidence Boundary

This proves fixture-based SKU evidence handoff. It does not prove live marketplace extraction.
