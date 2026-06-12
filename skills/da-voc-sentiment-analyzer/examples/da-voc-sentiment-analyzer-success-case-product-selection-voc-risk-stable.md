---
title: da-voc-sentiment-analyzer Success Case - Product Selection VOC Risk
doc_type: knowledge
module: da-voc-sentiment-analyzer
topic: product-selection-voc-risk
status: stable
created: 2026-06-11
updated: 2026-06-11
owner: self
source: human+ai
---

# Success Case: Product Selection VOC Risk

## Chain Context

- Workflow: `product_selection`
- Evidence source: `docs/workflows/workflow-core-chain-end-to-end-cases-stable.md`
- Evidence grade: `L2-fixture-or-dry-run`

## Node Role

Attach VOC risk tags to the product-selection decision.

## Upstream Input

Review pain-point fixture and JTBD validation criteria from `pp-jtbd-analyzer`.

## Verified Output

The node tags heating speed, leakage, and cleaning as decision risks that support a `Hold` verdict.

## Downstream Handoff

Send risk ledger to the final product-selection verdict.

## Evidence Boundary

This proves fixture-based VOC risk tagging. It does not prove live review mining or sentiment accuracy on real data.
