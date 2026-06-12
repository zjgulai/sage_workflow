---
title: scm-inventory-forecaster Success Case - Supply Reorder Band
doc_type: knowledge
module: scm-inventory-forecaster
topic: supply-reorder-band
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Supply Reorder Band

## Chain Context

- Workflow: `supply_chain_control`
- Evidence source: `docs/workflows/workflow-core-chain-end-to-end-cases-stable.md`
- Evidence grade: `L2-fixture-or-dry-run`

## Node Role

Translate demand baseline, stock, inbound quantity, and lead-time drift into reorder and safety-stock guidance.

## Upstream Input

Demand signal from `da-ecom-insights`, 46 units/day average sales, 70 units/day promo spike, 980 FBA units, and 500 inbound units.

## Verified Output

The node produces reorder point and safety-stock band assumptions for supplier and logistics checks.

## Downstream Handoff

Send replenishment risk to `scm-supplier-evaluator`.

## Evidence Boundary

This proves planning structure on a fixture. It does not prove actual inventory forecasting accuracy.
