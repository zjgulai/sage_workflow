---
title: scm-logistics-optimizer Success Case - Supply Routing Plan
doc_type: knowledge
module: scm-logistics-optimizer
topic: supply-routing-plan
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Supply Routing Plan

## Chain Context

- Workflow: `supply_chain_control`
- Evidence source: `docs/workflows/workflow-core-chain-end-to-end-cases-stable.md`
- Evidence grade: `L2-fixture-or-dry-run`

## Node Role

Compare routing and expedite options under stockout and margin risk.

## Upstream Input

Supplier risk rating from `scm-supplier-evaluator` and delayed inbound shipment fixture.

## Verified Output

The node produces a cost-risk option set for expedite, split shipment, or wait-and-monitor paths.

## Downstream Handoff

Send selected reviewable path and exceptions to `scm-logistics-tracker`.

## Evidence Boundary

This proves logistics option design on a fixture. It does not prove carrier booking or shipment changes.
