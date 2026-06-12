---
title: cross-border-product-selection Success Case - Authorized Page SKU Extraction
doc_type: knowledge
module: cross-border-product-selection
topic: authorized-page-sku-extraction
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Authorized Page SKU Extraction

## Scenario

The user provides authorized page snapshot rows for two products and asks for SKU-level JSON, CSV, and validation notes.

## Success Criteria

The skill succeeds when it expands three SKU rows, preserves source evidence, flags unknown availability, and avoids live extraction claims.

## Verified Output Pattern

The passing output produces two product-level JSON objects and three SKU-expanded CSV rows, with `TEST-ASIN-002` availability preserved as `unknown`.

## Evidence Boundary

This is `L2-fixture-or-dry-run` evidence. It does not prove live marketplace scraping.
